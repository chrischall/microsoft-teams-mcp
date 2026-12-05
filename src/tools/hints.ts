/**
 * Context-group hints, published on each tool as `_meta.mint` (mcp-host's
 * context-groups contract). The types and the builder are mcp-utils'
 * `/mint`; this file only binds the domain.
 *
 * Every tool here is in the `work` group. `subject` and `when` name THIS
 * tool's own argument names, never values; none is declared, because Teams
 * serves one signed-in account (no listable subjects) and the one canonical
 * read takes a cursor, not a start and end. `aliases` are the words a person
 * says — lowercase, at most 8, each at most 40 chars.
 */
import { mintMeta } from '@chrischall/mcp-utils/mint';

/** `_meta` for a Teams tool. */
export const workMeta = mintMeta('work');
