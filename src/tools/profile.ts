/**
 * `teams_get_profile` — a colleague's profile card (`profile.ts`): name, MRI,
 * email, chat address, job title, department, office, city, company and
 * manager, for one person or up to 50, by email, chat address (UPN), MRI or
 * name. A name that matches several people returns them as candidates.
 *
 * Last seen and local time come only with `include_presence`, from the
 * presence service (`presence.ts`), returned beside the cards rather than in
 * them, and never cached. A presence failure is reported, not raised.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { toolAnnotations } from '@chrischall/mcp-utils';
import { z } from 'zod';
import type { TeamsDeps } from '../deps.js';
import { lookupProfiles, MAX_PROFILES, type ProfileResult } from '../profile.js';
import { knownName, knownPeople, type KnownPerson } from './people.js';
import { untrustedResult, UNTRUSTED_DESCRIPTION_SUFFIX } from './untrusted.js';
import { workMeta } from './hints.js';

export function registerProfileTools(
  server: McpServer,
  { chatsvc, substrate }: Pick<TeamsDeps, 'chatsvc' | 'substrate'>,
): void {
  server.registerTool(
    'teams_get_profile',
    {
      title: "Look up a colleague's Teams profile card",
      description:
        "Look up a colleague's profile card, as Teams shows it: displayName, mri (8:orgid:…), email, " +
        'chatAddress, jobTitle, department, officeLocation, city, company and manager — each absent when the ' +
        "directory does not say. person is an email address, a chat address (UPN), an MRI or a name (\"Last, " +
        `First\" or \"First Last\"), or an array of up to ${MAX_PROFILES}. The result is { profiles: [...] }, one ` +
        'per person in order, each with status "found" (and profile), "ambiguous" (candidates, up to 10, each a ' +
        'card — a name several people share is never guessed: pass one candidate\'s email or MRI), "not_found" ' +
        'or "error" (with hint). include_presence: true also returns presence: [{ mri, availability, activity, ' +
        'lastSeen, timeZone, localTime }] for the people found — separately from the cards, fetched only when ' +
        'asked, never stored; if presence cannot be read, presence_error says why and the cards still come back. ' +
        'Read-only. Uses the same directory token as the group-chat member lookup: if none has been captured yet, ' +
        'run any search in the Teams search box of a signed-in Teams tab and retry. Pass an mri to ' +
        'teams_create_group_chat or teams_send_message mentions.' +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: true, openWorld: true }),
      _meta: workMeta('lookup', {
        aliases: ['profile', 'profile card', 'who is', 'job title', 'colleague', 'org chart', 'where is'],
      }),
      inputSchema: {
        person: z
          .union([z.string().min(1), z.array(z.string().min(1)).min(1).max(MAX_PROFILES)])
          .describe(
            `An email address, chat address (UPN), MRI (8:orgid:…) or name, or an array of up to ${MAX_PROFILES} of them.`,
          ),
        include_presence: z
          .boolean()
          .optional()
          .describe(
            'Also return each found person\'s availability, last seen and local time, separately (default false; ' +
              'not fetched otherwise, never stored).',
          ),
      },
    },
    async ({ person, include_presence }) => {
      const queries = Array.isArray(person) ? person : [person];

      // An MRI the directory cannot be searched by is looked up by the name the user's chats know it by.
      let known: Promise<KnownPerson[]> | undefined;
      const nameForMri = async (mri: string): Promise<string | undefined> => {
        known ??= chatsvc
          .meMri()
          .then((me) => knownPeople(chatsvc, me))
          .catch(() => []);
        return knownName(mri, await known);
      };

      const profiles: ProfileResult[] = await lookupProfiles(queries, substrate, { nameForMri });
      const fetched_at = new Date().toISOString();
      if (!include_presence) return untrustedResult({ profiles, fetched_at });

      const mris = [...new Set(profiles.flatMap((r) => (r.status === 'found' ? [r.profile.mri] : [])))];
      try {
        const presence = await chatsvc.getPresence(mris);
        return untrustedResult({ profiles, presence, fetched_at });
      } catch (err) {
        const error = err instanceof Error ? err.message : String(err);
        const hint = (err as { hint?: unknown }).hint;
        return untrustedResult({
          profiles,
          presence_error: { error, ...(typeof hint === 'string' ? { hint } : {}) },
          fetched_at,
        });
      }
    },
  );
}
