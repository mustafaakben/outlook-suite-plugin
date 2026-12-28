# Changelog

All notable changes to the Outlook Suite plugin. Versions follow [Semantic Versioning](https://semver.org/). The format is based on [Keep a Changelog](https://keepachangelog.com/).

## [Unreleased]

### Fixed
- Mail host: `outlook-call.ps1` did not quote the path of `outlook-host.ps1`, so from a folder with a space in its name every call waited about 15 seconds and then ran without the host. A request already handed to the host is never run a second time.
- Safety: `outlook-reply.ps1` and `outlook-forward.ps1` send only with `-Send` and `-Confirm` together. `-Confirm` alone used to send.
- Safety: `outlook-tasks-update.ps1` and `outlook-tasks-complete.ps1` preview a task shared with other people unless `-Confirm` (new switch), because Outlook can email them.
- Safety: `outlook-attachment-read.ps1` never closes a Word, Excel or PowerPoint window that may be the user's, also when a read takes too long or two reads start together. With `-FilePath`, a file it cannot read exits 1 and keeps the JSON record.
- All scripts: an unknown option is an error instead of being ignored.
- Mail: `outlook-search-advanced.ps1 -Mailbox` with an unknown name is an error instead of a search in the default mailbox. Its `-Folders` takes full paths together with `-Mailbox`. `-Category`, `-ExcludeCategory`, `-Priority`, `-Kind` and `-Ref` take lists. A partial body search says "Not complete" (`notComplete` in JSON).
- Mail: `outlook-bulk.ps1` says how many emails match when `-Limit` leaves some out (`TotalMatching` in JSON).
- Mail: delete and bulk delete refuse items already in Deleted Items unless the delete is permanent. Smaller fixes in draft updates, HTML replies to plain-text mail, snooze cancel, rules, reminders, recall, headers and attachment reading.
- Calendar: `outlook-calendar-free.ps1` shows its open times in text output again, yearly series work, and clock-change days are right. `X, Y` in an attendee list is looked up, so `Doe, Jane` is one person and `Jane, Bob` two. For all-day events, `-End` in `outlook-calendar-update.ps1` is the last day included, as in create.
- Tests: `Test-FindAndRead.ps1` no longer closes an Office window it did not open.
- Contacts: fixes in dedupe, name search with commas or dots, and the import column order.
- Mail: the result of a sent message showed an empty Subject, To, CC, From and Format, and no preview (`outlook-send.ps1`, `outlook-send-as.ps1`, `outlook-schedule-send.ps1`, `outlook-voting.ps1`, `outlook-request-receipt.ps1`, `outlook-reply.ps1 -Send`, `outlook-forward.ps1 -Send`, `outlook-send-draft.ps1`). Outlook invalidates an item once it is sent, and the summary was read afterwards. The new `Get-ComposeSummary` reads it before `Send()`; `Write-ComposeSummary -Summary` prints that record. A sent result has no EntryID or WebLink, which belonged to the draft.

## [3.3.0] - 2026-12-09

### Added
- Mail: `outlook-snooze.ps1`, snooze for classic Outlook, which has none. Snooze marks the whole thread read, tags it `Snoozed` and forwards the email to your own address only with Delay Delivery, so it comes back to the top of the Inbox, unread, at the chosen time (`-Until`, `-Minutes`, or `-When LaterToday|Tomorrow|NextWeek`). The copy arrives as `Reminder: <subject>` with a first line `Reminder: <date and time>`, never mentions snoozing, and its Reply-To is the original sender, so a reply reaches them and not you. It sends without `-Confirm` because you are the only recipient; the script refuses to send a copy with any other recipient. `-Action List` shows waiting copies and `-Action Cancel` (gated) deletes one and removes the tag. Copies are recognised by an `X-Outlook-Suite-Snooze` header, not by their subject.

### Notes
- Opening a message that waits in the Outbox through the object model withdraws it from sending (found while testing: the first test copies stayed in the Outbox). Snooze reads the Outbox through a Table and tags the thread before it sends.

## [3.2.2] - 2026-11-02

### Added
- Mail: list and search results carry `MessageID` and `WebLink` too, in text and `-Json`: `outlook-read.ps1`, `outlook-find.ps1`, `outlook-search.ps1`, `outlook-search-advanced.ps1`, `outlook-priority.ps1` and the Mail rows of `outlook-everything.ps1`. The Message-ID is one more table column (re-read from the item when it reaches the 255-character column limit); the link is built only for the rows shown.
- Mail: saved drafts return their `WebLink` (`outlook-draft.ps1`, `outlook-draft-update.ps1`, reply and forward drafts), so a draft can be opened in Outlook on the web right away. Move and copy results print the new `WebLink` and `MessageID` in text output too (`-Json` already had them).
- Tasks: `outlook-tasks-from-mail.ps1` returns the email's `Message-ID` and `WebLink` and writes the web link into the task body; task records print the source email's Message-ID.
- Tests: `Test-ListLinks.ps1` checks every list tool's Message-IDs and WebLinks against triage, and the draft, move, copy, forward and task-from-mail results, under PowerShell 7 and Windows PowerShell 5.1.

### Fixed
- Mail: `outlook-copy.ps1` failed with "Cannot move the items" when the target was the email's own folder (the copy already lands there; Outlook refuses the extra move).

## [3.2.1] - 2026-11-02

### Added
- Mail: `outlook-triage.ps1 all`, a fourth view: every email of the last 3 days with no read, tag or reply filter, so one call can ask for "mail not handled yet, whatever other tags it has" (`all -ExcludeCategory "@Done"`). The other views each force a tag or reply filter that no option can clear.
- Docs: the triage description (also the MCP tool description) and SKILL.md say how to process each email exactly once: tag handled mail and query `all -ExcludeCategory`, never unread, because opening an email anywhere marks it read and the scan would skip it.

### Changed
- Tests: `Test-MailTriage.ps1` compares sets of emails instead of counts and reports a warning, not a failure, when every difference is an email whose read state Outlook's table and the item disagree on (cache lag after mail is read elsewhere; checked against Graph, the table was right) or an email that arrived during the test. It also checks the `all` view against the item-by-item read and across the warm host and Windows PowerShell 5.1.

## [3.2.0] - 2026-11-02

Triage feeds a whole inbox pipeline on its own: web links, Message-IDs, tag exclusion and bodies in one call, with no Microsoft Graph lookup. The suite still has 94 scripts.

### Added
- Mail: every triage row, `outlook-read-body.ps1` and every single-item record (including `-Json` action results) carry `WebLink`, a link that opens the email in Outlook on the web, and `MessageID`, the Internet Message-ID. The link is the same URL Graph returns as `webLink`: the EntryID and the mailbox GUID (read from the account's MAPI/HTTP address) are packed into the Exchange item id locally. Checked byte for byte against Graph on 47 emails across the Inbox, Sent Items and a delegated mailbox, and opened in Outlook on the web for a Microsoft 365, a delegated and an Outlook.com mailbox. IMAP, POP and PST mail gets no link.
- Mail: `outlook-triage.ps1 -ExcludeCategory "@A,@B"` drops mail that has any of those tags (exact match, checked per row, so untagged mail is never lost the way a query-side `NOT LIKE` would lose it). Naming the same tag in `-Category` and `-ExcludeCategory` is an error.
- Mail: `outlook-triage.ps1 -IncludeBody` adds each shown email's text (`Body`, `BodyTruncated`), links as `[URL-001]` with the read-body numbering, invisible padding and blank-line runs removed, cut at `-BodyChars` (default 4000, `0` = no cap). Shares one item read per row with `-Copilot`.
- Mail: `outlook-read-body.ps1 -MessageID "<id>"` finds an email in any mail folder of any mailbox and returns its current EntryID and WebLink. Moving an email changes its EntryID and WebLink but not its Message-ID, so a saved Message-ID always leads back to it.
- Tests: `Test-MailTriage.ps1` checks the exclusion against item-by-item counts, every Message-ID against the item, every WebLink with an independent decoder, the body cap, read-body parity and the `-MessageID` lookup, and compares Message-IDs and WebLinks across direct, warm host and Windows PowerShell 5.1 runs. `Test-MailLinks.ps1` moves a sandbox draft and checks that the EntryID and WebLink change while `-MessageID` still finds it.

### Fixed
- Tasks: `SourceMessageID` was cut to 255 characters when read from the table (Teams notices have longer Message-IDs), so `outlook-tasks-from-mail.ps1` missed duplicates of those emails and `-Json` showed a shortened value. Long values are now read from the item. Triage's new `MessageID` does the same.
- Calendar: `outlook-calendar-week.ps1` stopped with "You cannot call a method on a null-valued expression" on any week with a day of exactly one meeting (a single record was indexed as if it were a list).

### Changed
- Mail: list previews drop invisible padding characters (zero-width spaces and joiners, soft hyphens, the combining grapheme joiner) that newsletters use to fill the preview line.

## [3.1.0] - 2026-10-23

Search everything, read attachments, and steer free-time results. The suite now has 94 scripts (mail 56).

### Added
- Mail: `outlook-everything.ps1`, one full-text search across mail, calendar, contacts, tasks, notes and local files through the Windows Search index, usually in 1 to 3 s (under 1 s through the warm host). Each kind is searched separately (`-Top` each); Outlook hits come back with a real EntryID; `-Kind`, `-Days`, `-From` (mail), `-Path` (files), `-NoResolve`, `-Json`.
- Mail: `outlook-attachment-read.ps1` returns the text of an email's attachments or of a local file (`-FilePath`): `.docx`, `.xlsx` and `.pptx` straight from their XML without starting Office; `.pdf`, `.doc` and `.rtf` through Word, `.xls` through Excel and `.ppt` through PowerPoint (hidden, read-only, macros forced off); attached `.msg` emails through Outlook; text and HTML directly. `-MaxChars`, `-MaxRows`, `-AttachmentIndex`, `-TimeoutSec`, `-Json`.
- Calendar: `outlook-calendar-free.ps1` gains `-Tier "1,3"` (only those tiers), `-IncludeBusy` (busy days too), `-Spread` (mix tiers; with `-Propose` the best slot of each tier first), `-Prefer Morning|Afternoon` and `-SkipDays "Fri","2026-11-03"`. Defaults are unchanged; JSON adds `Tiers` and `Prefer`.
- Tests: `Test-FindAndRead.ps1` (fixtures built with Word, Excel and PowerPoint, read from disk and from a sandbox draft that is never addressed; read-only index search); `Test-CalendarFree.ps1` covers the new flags.

### Fixed
- `-Json` output of every script now escapes non-ASCII characters as `\uXXXX`. Under a hidden or OEM-code-page console (an MCP tunnel, a scheduled task), a curly quote in a subject was printed as a plain `"` and broke the JSON.

### Security
- Office files are always read from a private temp copy that is deleted afterwards, so the original is never locked. Word, Excel and PowerPoint run hidden and read-only with macros disabled, and get a dummy password, so a protected file fails instead of prompting. Each Office read has a watchdog (`-TimeoutSec`, default 90) that ends only the Office process the script started. An Office app that was already running is never quit. Word's PDF conversion prompt is switched off for the duration of one open and the user's setting is restored.

## [3.0.0] - 2026-10-22

Calendar, people and contacts, tasks and notes are brought to the mail standard and extended for daily productivity. The suite now has 92 scripts: mail 54, calendar 15, contacts 10, tasks 9, notes 4.

### Added
- Calendar: every event is classified as `meeting` (others invited), `hold` (the user's own placeholder, may be booked over), `firm` (no one else invited but never booked over: classes, office hours, exams, travel, Out of Office, private events) or `allday`.
- Calendar: `outlook-calendar-week.ps1`, a week overview with meetings, holds, firm and all-day events, conflicts and each day's tier.
- Calendar: `outlook-calendar-free.ps1` finds meeting times for the user alone or with attendees, ranked by tier (open day, holds-only day, one-meeting day, busy day) with a daily cap of 2 meetings; `-Propose` prints email-ready options (text or Outlook-native HTML) and `-TimeZone` shows times in another zone.
- Calendar: `outlook-calendar-hold-to-invite.ps1` turns a hold into a meeting with attendees.
- Calendar: `outlook-calendar-prep.ps1`, a read-only brief for the next (`-Next`) or a given meeting: join link and agenda from the invite, each attendee's title and department, the mail exchanged with each (count and last date), and related mail by subject keywords (subjects and dates only, never bodies).
- Calendar: `outlook-calendar-cancel.ps1` cancels a meeting the user organizes and notifies every attendee, with an optional message; one occurrence or the whole series; previews until `-Confirm`.
- People: `outlook-people.ps1` finds anyone by name, partial name or email across Contacts, the directory and recent mail, with contact points (emails, phones, title, department, office, manager); `-Profile` (mail exchanged and meetings together), `-Org` (manager chain, direct reports, peers), `-Department` / `-Title` directory search, `-Members` (distribution lists and contact groups).
- Contacts: `outlook-contacts-dedupe.ps1` (duplicate report, merge of same-email groups) and `outlook-contacts-import.ps1` (vCard and CSV, preview first, `-Update`).
- Tasks: `outlook-agenda.ps1`, a read-only day or week brief: meetings, firm events and holds, tasks and flagged email due and overdue, and unread mail rated High by Copilot, with counts per section.
- Tasks: `outlook-tasks-triage.ps1` groups overdue tasks by age and category and reschedules, completes or clears due dates in bulk.
- Tasks: `outlook-tasks-from-mail.ps1` creates a task linked back to an email (sender, date, an `outlook:` link and the email's Message-ID), without changing the email.
- Tasks: recurring tasks (`-Recurrence Daily|Weekly|Monthly|Yearly`, `-Interval`, `-Until`) and reminders; the list shows how a task repeats.
- Tasks: list views `-Due Today|Overdue|Week|NoDate`, `-Flagged` (flagged email as to-dos), `-Search`, `-Category`.
- Notes: full-text `-Search`, `-Category` filter, `-Json` on every script, links as `[URL-001]` in `outlook-notes-read.ps1`.
- `-Json` and `Error: ...` with exit code 1 on every script of every module.
- Tests: `Test-CalendarCore.ps1`, `Test-CalendarFree.ps1`, `Test-CalendarPrep.ps1`, `Test-PeopleContacts.ps1`, `Test-Tasks.ps1`, `Test-TasksTriage.ps1`, `Test-Agenda.ps1`, `Test-Notes.ps1`, `Test-SuiteHost.ps1` (every module through the warm host) and `Test-SuiteGates.ps1` (static confirmation-gate guard).

### Changed
- All calendar, contacts, tasks and notes scripts share the mail skill's helpers (`_common.ps1`, loaded through a one-line bridge in each module) and read lists with fast table queries.
- `outlook-call.ps1` routes every module through the warm host: name any script without the `outlook-` prefix.
- Delete, send, respond, assign, import, merge and bulk actions in every module use the same confirmation gate as mail; with `-Json` a preview is a JSON object.
- The agenda uses the calendar skill's classification, so both always agree.
- Calendar: `outlook-calendar-respond.ps1 -NoResponse` no longer calls Outlook's `Respond()` (Microsoft's documentation is contradictory about whether it sends by itself). It changes only the user's copy: Accept turns a Free or Tentative show-as into Busy, Tentative turns Free or Busy into Tentative, Out of Office and Working Elsewhere are left alone, and Decline removes the event. The preview shows the old and new show-as, and says ENTIRE SERIES when no `-OccurrenceStart` is given.
- Calendar: create and recurring with attendees, respond, and forward with `-Send` now preview unless `-Confirm` (they acted immediately before).

### Fixed
- A new sticky note's color was never saved.
- `-StripLinks $false` could not be passed to the notes scripts through `pwsh -File`.
- Task subject search treated `[` and `]` as wildcards.
- Due dates saved by Outlook on the web, mobile and To Do (00:00 UTC) showed one day early, so a task due today appeared overdue.
- Calendar: a one-to-one meeting the user organizes was classified as a hold.
- Calendar: attendee free/busy was misaligned by one hour after a daylight-saving change (and the old free/busy grid started at the wrong slot). Exchange's free/busy string runs on elapsed time from midnight of its start date; it is now indexed by UTC difference, and people with no data that far ahead are marked NOT CHECKED.
- Calendar: `outlook-calendar-update.ps1` validated after editing, which could leave unsaved edits behind; it now validates first, and says "saved, update NOT sent" if the send fails after saving.
- Scripts started outside the warm host and inside it now show the same output.

### Security
- A preview path that writes JSON could make a confirmation helper return more than one value, which PowerShell treats as true, so an action could run without `-Confirm`. Found during testing of this release and fixed before release in every module. Confirmation helpers now return a single boolean and the caller prints the preview.
- Every call site is fail-closed: an action runs only when the gate returns exactly `$true`.
- `tests/Test-SuiteGates.ps1` checks every script statically for this (helpers return only a boolean, every call site is fail-closed) under PowerShell 7 and Windows PowerShell 5.1.
- Live tests force the confirmation gate on and use only undeliverable addresses for outward-facing previews. `tests/Run-AllTests.ps1` checks Sent Items and the Outbox around every test and stops the run if either grows.

## [2.2.1] - 2026-10-22

### Added
- `outlook-priority.ps1 -AllFolders` ranks all received mail: the Inbox plus every folder that rules move mail to. It skips Sent Items, Drafts, Deleted Items, Junk Email, Outbox, Sync Issues and system folders, and each row shows its folder.

### Changed
- `outlook-priority.ps1` sorts newest first inside each priority level across folders.

### Notes
- Copilot rarely scores mail that rules file before it reaches the Inbox. That mail is listed last as "not scored".

## [2.2.0] - 2026-10-22

Copilot insights. Copilot stores its analysis on each email in Exchange, and the mail skill now reads it through COM. No AI is called. The fields are undocumented Microsoft properties in `PSETID_Common`, kept in one place (`$script:CopilotProp` in `_common.ps1`).

### Added
- `outlook-priority.ps1`: mail ranked by Copilot's priority (High > Normal > Low > not scored), with the same filters as triage. `-Why` adds Copilot's reason and `-Summary` prints counts only.
- `outlook-smart-reply.ps1`: Copilot's up to 3 suggested replies, for one email or as a list. `-Use N [-ReplyAll]` saves a reply draft in the thread and never sends.
- `outlook-reply.ps1 -SmartReply N`: a reply draft from suggestion N.
- `outlook-triage.ps1` shows Copilot's one-line headline on each row. `-Copilot` adds the reason and suggested replies.
- `outlook-read-body.ps1` prints a Copilot block (priority, headline, reason, suggestions) in text, `-Json` and HTML output.
- `outlook-find.ps1` and `outlook-read.ps1` take `-Priority High,Normal,Low` and add `CopilotPriority` to each row.
- `Get-CopilotInsight` in `_common.ps1`.
- `tests/Test-MailSmartReply.ps1`.

### Fixed
- Under Windows PowerShell 5.1, `-Json` wrote empty arrays as `{}` instead of `[]`.

## [2.1.0] - 2026-10-22

### Added
- `outlook-triage.ps1` with three views: `untagged` (the default: unread and untagged mail from the last 3 days), `tagged` (grouped by tag set) and `reply` (not replied, oldest first, with days waiting). Every filter works with every view.
- Copilot's inbox priority (the High / Low arrow in Outlook), read from `CopilotInboxScore`.
- Replied, replied all and forwarded state, and whether the user is in To or only CC.
- `tests/Test-MailTriage.ps1`.

### Fixed
- After Outlook closed or crashed, the warm host failed or reported "No accounts found". It now detects a dead session and reconnects.
- When Outlook is not running, scripts start it with its window and wait up to 90 s. A hidden Outlook started after a crash froze on its recovery prompt.

## [2.0.0] - 2026-10-22

The mail skill rebuilt to be fast and agent-friendly. It now has 51 scripts, 16 of them new.

### Added
- A warm host (`outlook-host.ps1` and `outlook-call.ps1`) keeps one Outlook session behind a current-user named pipe and exits after 30 idle minutes.
- `-Json` on every script.
- Links shown as numbered citations (`[URL-001]`) with a reference table. Safe Links are decoded. `outlook-links.ps1 -Ref` returns the full address.
- Full threads (`outlook-conversation.ps1`).
- HTML reply and forward inside the thread in Outlook's own format, with an updatable draft block.
- Rules: create them with every condition, exception and action, and enable, disable, rename, reorder, run or delete them.
- Folder management, bulk actions, multi-folder and whole-mailbox search, selection, internet headers (SPF, DKIM, DMARC), and conversation-wide actions.
- Junk lists, signatures, reminders, stores and sizes, copy, `.msg` import, and sending a reviewed draft.
- One confirmation switch for every irreversible action: per call (`-Confirm`), per shell (`OUTLOOK_SUITE_REQUIRE_CONFIRM`) or per user (`%APPDATA%\outlook-suite\config.json`).
- Live tests in `tests/`. They print counts and PASS/FAIL only.

### Changed
- Searches read one table per folder instead of opening every item, so they take about half the time (for example, find over 30 days went from 2.1 s to 0.86 s).
- EntryID first everywhere. Move and copy print the new EntryID. An unknown folder is an error, never a silent fallback to the Inbox.
- Every failure prints `Error:` and exits 1.
- Every script runs under Windows PowerShell 5.1 and PowerShell 7 with identical results. Old parameter names still work.

## [1.0.0] - 2026-02-06

### Added
- The first plugin marketplace release, with mail, calendar, contacts, tasks and notes skills driving classic Outlook through PowerShell COM.
- `-StripLinks` on read-body, to keep long URLs out of agent context (2026-02-18).

[3.1.0]: https://github.com/mustafaakben/outlook-suite-plugin/pull/8
[3.0.0]: https://github.com/mustafaakben/outlook-suite-plugin/pull/6
[2.2.1]: https://github.com/mustafaakben/outlook-suite-plugin/pull/4
[2.2.0]: https://github.com/mustafaakben/outlook-suite-plugin/pull/3
[2.1.0]: https://github.com/mustafaakben/outlook-suite-plugin/pull/2
[2.0.0]: https://github.com/mustafaakben/outlook-suite-plugin/pull/1
[1.0.0]: https://github.com/mustafaakben/outlook-suite-plugin/commit/39ffaef
