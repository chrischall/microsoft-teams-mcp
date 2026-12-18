/**
 * Where an export (or a saved attachment) may be written when the caller names
 * a `dest`.
 *
 * mcp-utils confines `dest` to `TEAMS_OUTPUT_DIR` when set, else `~/Downloads`,
 * `~/Documents` and `~/Desktop`. A coding agent works in a git worktree
 * somewhere else (a repo checkout, opencode's worktree folder), so this adds:
 *
 * - every folder listed in `TEAMS_EXPORT_DIRS` (separated by the platform path
 *   delimiter, `:` on macOS/Linux);
 * - the OS temp folder, and on macOS the user's own one under `/var/folders`,
 *   which `os.tmpdir()` misses when an MCP client starts the server without
 *   `TMPDIR` (the SDK's default environment leaves it out);
 * - when `TEAMS_OUTPUT_DIR` is NOT set, any folder inside a git checkout or
 *   worktree (an ancestor holding a `.git` file or folder) under the home
 *   folder. An operator who pins `TEAMS_OUTPUT_DIR` keeps that pin, apart from
 *   `TEAMS_EXPORT_DIRS`.
 *
 * mcp-utils still does the real confinement; this only works out which root
 * the destination is inside, and hands it a view of the environment whose
 * `TEAMS_OUTPUT_DIR` is that root.
 */
import { existsSync, mkdirSync, realpathSync, statSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { delimiter, dirname, isAbsolute, join, relative, resolve } from 'node:path';
import { expandPath, McpToolError, readEnvVar } from '@chrischall/mcp-utils';
import { exportAllowedRoots } from '@chrischall/mcp-utils/export';

export const EXPORT_DIRS_ENV = 'TEAMS_EXPORT_DIRS';
const OUTPUT_ENV = 'TEAMS_OUTPUT_DIR';

/** `p` with symlinks resolved as far as it exists (the rest appended as written). */
function realish(p: string): string {
  const abs = resolve(p);
  let existing = abs;
  const tail: string[] = [];
  while (!existsSync(existing)) {
    const parent = dirname(existing);
    if (parent === existing) return abs;
    tail.unshift(existing.slice(parent.length + 1));
    existing = parent;
  }
  try {
    return join(realpathSync(existing), ...tail);
  } catch {
    return abs;
  }
}

/**
 * The macOS per-user temp folder `path` is in (`/private/var/folders/xx/yyyy/T`),
 * when it belongs to the user running this server.
 */
function macUserTemp(path: string): string | undefined {
  if (process.platform !== 'darwin') return undefined;
  const root = /^\/private\/var\/folders\/[^/]+\/[^/]+\/T(?=\/|$)/.exec(path)?.[0];
  if (root === undefined) return undefined;
  try {
    return statSync(root).uid === process.getuid?.() ? root : undefined;
  } catch {
    return undefined;
  }
}

function inside(path: string, root: string): boolean {
  const rel = relative(root, path);
  return rel === '' || (!rel.startsWith('..') && !isAbsolute(rel));
}

/** Whether a relative path has a hidden (dot) segment. */
function hasHiddenSegment(rel: string): boolean {
  return rel.split(/[\\/]/).some((seg) => seg.startsWith('.') && seg !== '.' && seg !== '..');
}

/**
 * The checkout (the folder holding `.git`) a path is in, under the home folder,
 * if any. A saved file is named by its sender, so hidden folders are refused:
 * none below the checkout root (`.git/hooks`, `.claude`, `.github/workflows`),
 * and a checkout inside a hidden folder only when it is a linked worktree
 * (`.git` is a file) — agent worktrees live there, dotfile clones
 * (`~/.oh-my-zsh`, `~/.config/nvim`) do too and are not a place to drop files.
 */
function gitCheckoutRoot(path: string): string | undefined {
  const home = realish(homedir());
  if (!inside(path, home) || path === home) return undefined;
  for (let dir = path; dir !== home && dir !== dirname(dir); dir = dirname(dir)) {
    const git = join(dir, '.git');
    if (!existsSync(git)) continue;
    if (hasHiddenSegment(relative(dir, path))) return undefined;
    if (hasHiddenSegment(relative(home, dir)) && !statSync(git).isFile()) return undefined;
    return dir;
  }
  return undefined;
}

/** The allowed root `dest` lies inside, or undefined. */
export function containingExportRoot(dest: string, env: NodeJS.ProcessEnv = process.env): string | undefined {
  const target = realish(expandPath(dest));
  const extra = (readEnvVar(EXPORT_DIRS_ENV, { env }) ?? '')
    .split(delimiter)
    .map((s) => s.trim())
    .filter((s) => s !== '')
    .map((s) => realish(expandPath(s)));
  const pinned = readEnvVar(OUTPUT_ENV, { env }) !== undefined;
  const roots = [
    ...exportAllowedRoots(OUTPUT_ENV, env).map((r) => realish(r)),
    ...extra,
    ...(pinned ? [] : [realish(tmpdir())]),
  ];
  if (!pinned) {
    const temp = macUserTemp(target);
    if (temp !== undefined) roots.push(temp);
    const checkout = gitCheckoutRoot(target);
    if (checkout !== undefined) roots.push(checkout);
  }
  // The most specific root wins.
  return roots.filter((r) => inside(target, r)).sort((a, b) => b.length - a.length)[0];
}

/**
 * The environment to hand mcp-utils for `dest`: unchanged when its own rules
 * already allow it, else with `TEAMS_OUTPUT_DIR` set to the allowed root that
 * contains it. A destination inside no allowed root is returned as is (and
 * refused by mcp-utils with its usual message).
 */
export function exportEnvFor(dest: string | undefined, env: NodeJS.ProcessEnv = process.env): NodeJS.ProcessEnv {
  if (dest === undefined || !isAbsolute(expandPath(dest))) return env;
  const root = containingExportRoot(dest, env);
  if (root === undefined) return env;
  const defaults = exportAllowedRoots(OUTPUT_ENV, env).map((r) => realish(r));
  // Already inside the one root mcp-utils would use? Then nothing to change.
  if (defaults.length === 1 && inside(realish(expandPath(dest)), defaults[0])) return env;
  return { ...env, [OUTPUT_ENV]: root };
}

/**
 * Validate a caller's `dest` folder (an absolute path, or `~/...`) by the same
 * rules as an export's, create it if missing and return its real path.
 *
 * @throws {McpToolError} when it is relative or outside every allowed root.
 */
export function resolveDestDir(dest: string, env: NodeJS.ProcessEnv = process.env): string {
  const abs = expandPath(dest);
  if (!isAbsolute(abs)) {
    throw new McpToolError('dest must be an absolute path (or start with ~/).', { hint: 'Pass the full path of the folder to save into.' });
  }
  if (containingExportRoot(abs, env) === undefined) {
    throw new McpToolError('The destination is outside the directories files may be saved to.', {
      hint: readEnvVar(OUTPUT_ENV, { env }) !== undefined
        ? `${OUTPUT_ENV} is set to ${readEnvVar(OUTPUT_ENV, { env })}, so only folders under it are allowed. Use one of those, add this one ` +
          `to ${EXPORT_DIRS_ENV}, or unset ${OUTPUT_ENV} to allow ~/Downloads, the OS temp folder and git worktrees again.`
        : `Use a folder under ~/Downloads, ~/Documents, ~/Desktop, the OS temp folder ` +
        `or a git checkout / worktree under your home folder (not a hidden folder such as .git or .claude inside it); ${EXPORT_DIRS_ENV} adds more folders.`,
    });
  }
  mkdirSync(abs, { recursive: true });
  return realpathSync(abs);
}
