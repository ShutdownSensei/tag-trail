# Where the page can live

`build` makes one self-contained `index.html`. The same file works in two ways and says at the top which one it is in.

| | On a claude.ai page with a database | Any other web server, or your intranet |
|---|---|---|
| Everyone sees everyone's entries | Yes | No, entries stay on each phone |
| Getting entries into Excel | Claude reads them from the page | Each person taps "Take entries out" and sends the file |
| Who can read | People you share the page with | Whoever can reach the server |
| Who can write | You, plus people with edit access | Everyone, on their own phone |
| Good for | A team board | A single supervisor, a trial, or a site that keeps data in-house |

## claude.ai page

1. Publish `index.html` as an artifact. It is private until the owner shares it.
2. Declare these page capabilities: `db` (shared entries), `user` (tells the page whether this person may write) and
   `downloads` (the "Take entries out" file). Without `db` the page falls back to one-phone mode.
3. Share it from the page's Share menu. **Reading needs a signed-in Claude account. Writing needs more:** on a personal
   plan, only people invited by email as Editor; on a Team or Enterprise plan, members of the organization with
   Contributor access or higher. An Editor can also change the page itself, so choose who gets it.
   Check Claude's current sharing options, since they can change.
4. Entries are in the collection `log`: one document per visit, each `{board, by, events: [...]}`. Read them all, save
   them as JSON or JSON lines, and give the file to `merge`.
5. Republish to the same address after each merge, or the printed labels stop working.

## Your own server

Put `index.html` anywhere that serves it over https. A file opened straight from a phone's storage often can't keep
data, and a QR label needs an address anyway. The page needs no internet beyond that server: it loads nothing else.

## No connection on site

If the page is already open, entries are kept on the phone and sent when the connection returns. A page that is not
open yet needs a connection to load. The line at the top of the board says how many entries are still waiting.

## Entry format

Every entry has `id`, `t` (local time), `by` and `k`:

| `k` | Other fields |
|---|---|
| `progress` | `tag`, `step`, `pct` |
| `hold` | `tag`, `step`, `res` (`ok` or `no`), `note` |
| `material` | `tag`, `step` |
| `note` | `tag`, `text` |
| `check` | `tag`, `text` (sets the last check date to the day of the entry) |
| `reading` | `tag`, `m` (what), `v`, `u` (unit of measure), `text` |
| `issue` | `tag`, `kind` (`defect` or `extra`), `title`, `pr`, `h`, `owner`, `due` |
| `state` | `ref` (issue), `state`, `note` |
| `handover` | `date`, `shift`, `unit`, `people`, `safety`, `next`, `sum` |
| `accept` | `ref` (handover), `note` |
| `void` | `ref` (the entry that was undone) |

Entries are never edited, only added, so two phones can't overwrite each other and the history shows who wrote what.
