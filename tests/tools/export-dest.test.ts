import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { join } from 'node:path';
import { containingExportRoot, exportEnvFor } from '../../src/tools/export-dest.js';

let scratch: string;
beforeEach(() => {
  scratch = realpathSync(mkdtempSync(join(tmpdir(), 'teams-dest-')));
  vi.stubEnv('TEAMS_OUTPUT_DIR', '');
  vi.stubEnv('TEAMS_EXPORT_DIRS', '');
});
afterEach(() => {
  vi.unstubAllEnvs();
  rmSync(scratch, { recursive: true, force: true });
});

describe('containingExportRoot', () => {
  it('allows the default download folders', () => {
    expect(containingExportRoot(join(homedir(), 'Downloads', 'x'))).toBeDefined();
  });

  it('allows a folder inside a git worktree under the home folder (.git is a file there)', () => {
    const wt = join(homedir(), '.local', 'share', 'opencode', 'worktree', 'abc', 'feature');
    mkdirSync(join(wt, 'inbox', 'teams'), { recursive: true });
    writeFileSync(join(wt, '.git'), 'gitdir: /elsewhere\n');
    expect(containingExportRoot(join(wt, 'inbox', 'teams'))).toBe(realpathSync(wt));
  });

  it('refuses hidden folders below a checkout root (.git/hooks, .claude, .github/workflows)', () => {
    vi.stubEnv('TMPDIR', '/nonexistent-tmp');
    const repo = join(homedir(), 'proj');
    mkdirSync(join(repo, '.git', 'hooks'), { recursive: true });
    for (const d of ['.claude', join('.github', 'workflows'), join('src', '.hidden')]) mkdirSync(join(repo, d), { recursive: true });
    expect(containingExportRoot(join(repo, 'inbox'))).toBe(realpathSync(repo));
    for (const d of [join('.git', 'hooks'), '.claude', join('.github', 'workflows'), join('src', '.hidden')]) {
      expect(containingExportRoot(join(repo, d))).toBeUndefined();
    }
  });

  it('refuses a plain clone inside a hidden folder (a dotfile checkout), but keeps worktrees there', () => {
    vi.stubEnv('TMPDIR', '/nonexistent-tmp');
    const dot = join(homedir(), '.oh-my-zsh');
    mkdirSync(join(dot, '.git'), { recursive: true });
    mkdirSync(join(dot, 'custom'), { recursive: true });
    expect(containingExportRoot(join(dot, 'custom'))).toBeUndefined();
    const wt = join(homedir(), 'proj2', '.claude', 'worktrees', 'agent-1');
    mkdirSync(join(wt, 'inbox'), { recursive: true });
    writeFileSync(join(wt, '.git'), 'gitdir: /elsewhere\n');
    expect(containingExportRoot(join(wt, 'inbox'))).toBe(realpathSync(wt));
  });

  it('refuses a home folder that is not in a checkout, and the home folder itself', () => {
    vi.stubEnv('TMPDIR', '/nonexistent-tmp');
    mkdirSync(join(homedir(), 'plain', 'dir'), { recursive: true });
    expect(containingExportRoot(join(homedir(), 'plain', 'dir'))).toBeUndefined();
    expect(containingExportRoot(homedir())).toBeUndefined();
    expect(containingExportRoot('/etc')).toBeUndefined();
  });

  it('allows the OS temp folder', () => {
    expect(containingExportRoot(join(scratch, 'out'))).toBeDefined();
  });

  it('allows each TEAMS_EXPORT_DIRS folder, also when TEAMS_OUTPUT_DIR pins the default', () => {
    const other = join(homedir(), 'elsewhere');
    mkdirSync(other, { recursive: true });
    vi.stubEnv('TEAMS_EXPORT_DIRS', `/nonexistent-a:${other}`);
    vi.stubEnv('TEAMS_OUTPUT_DIR', scratch);
    expect(containingExportRoot(join(other, 'x'))).toBe(realpathSync(other));
    expect(containingExportRoot(join(scratch, 'x'))).toBe(scratch);
  });

  it('keeps an operator pin: no worktree or temp-folder default once TEAMS_OUTPUT_DIR is set', () => {
    const wt = join(homedir(), 'repo');
    mkdirSync(join(wt, '.git'), { recursive: true });
    vi.stubEnv('TEAMS_OUTPUT_DIR', scratch);
    expect(containingExportRoot(join(wt, 'out'))).toBeUndefined();
    expect(containingExportRoot(join(tmpdir(), 'other-place'))).toBeUndefined();
  });
});

describe('exportEnvFor', () => {
  it('re-points TEAMS_OUTPUT_DIR at the allowed root for a worktree destination', () => {
    const wt = join(homedir(), 'repo2');
    mkdirSync(join(wt, '.git'), { recursive: true });
    const env = exportEnvFor(join(wt, 'inbox'), process.env);
    expect(env.TEAMS_OUTPUT_DIR).toBe(realpathSync(wt));
  });

  it('leaves the environment alone when there is no dest or the dest is refused', () => {
    expect(exportEnvFor(undefined)).toBe(process.env);
    expect(exportEnvFor('/etc')).toBe(process.env);
  });
});
