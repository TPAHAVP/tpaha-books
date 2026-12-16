# One-time setup guide (administrator)

This is done once, by whoever administers TPAHA's Microsoft 365 and by whoever will own the hosting
account. Board members never do any of this; their guide is `docs/member-guide.md`.

Nothing in this guide asks for anyone's password, and nothing here changes the workbook.

## What the pieces are

| Piece | What it is | Cost |
|---|---|---|
| Hosting | A web address that serves the site's files over HTTPS | Free tier |
| App registration | Microsoft's record that "TPAHA Books" is allowed to ask members to sign in and to use their OneDrive access on their behalf | Free |
| Assignment | The list of accounts allowed to sign in to TPAHA Books | Free |
| The workbook | The Excel file in OneDrive. It stays where it is. The site reads and writes it through Microsoft's Excel service when a signed-in member presses Save. | — |

## A. Hosting (GitHub Pages)

1. Create a GitHub account controlled by the association (use a TPAHA mailbox, not a personal one).
2. Create a repository named `tpaha-books`. Public is fine: the repository contains the site's code only. Real records live in the workbook and are never in the repository (`data/` and the `.xlsx` files are ignored by git).
3. Upload this project to the repository (GitHub's "uploading an existing project" instructions), or ask the developer to push it.
4. In the repository: **Settings → Pages → Source: GitHub Actions**. The workflow in `.github/workflows/pages.yml` publishes the `site/` folder on every push to `main`.
5. After the first run the site address appears, for example `https://tpaha.github.io/tpaha-books/`. Note it exactly, including the trailing slash: it is the **redirect URI** in part B.

Limits (GitHub's published figures): sites up to 1 GB, a soft limit of 100 GB of traffic per month, 10 builds per hour (not applicable with the Actions workflow). The site is a few megabytes and the board is a handful of people, so these are not a concern. HTTPS is provided for github.io addresses. The site itself is public on the internet: that is acceptable because the pages hold no records; records are only shown to a member who has signed in and who already has access to the workbook.

Alternatives with the same properties: Cloudflare Pages or Netlify (both free for this size and both allow a private repository). A purchased domain is unnecessary; `books.tpaha.ca` could be added later if wanted.

## B. Register the app in Microsoft 365 (Entra)

1. Go to <https://entra.microsoft.com> and sign in with a TPAHA administrator account.
2. **Identity → Applications → App registrations → New registration.**
3. Name: `TPAHA Books`. Supported account types: **Accounts in this organizational directory only (TPAHA only – Single tenant)**.
4. Redirect URI: platform **Single-page application (SPA)**, value = the site address from part A (with trailing slash). Add a second one later for a custom domain if you adopt one. Click **Register**.
5. On the Overview page copy two values for part D: **Application (client) ID** and **Directory (tenant) ID**. These are identifiers, not secrets.
6. **API permissions → Add a permission → Microsoft Graph → Delegated permissions**: tick `Files.ReadWrite.All` and `User.Read`, then **Add permissions**. Then click **Grant admin consent for TPAHA** so members are not each asked to consent. (Until 2026-11-05 the registration carried `Files.ReadWrite`; see the next section for why that was not enough. Once `Files.ReadWrite.All` is consented, remove `Files.ReadWrite` so the registration lists exactly what the site requests.)
7. **Never create a client secret or certificate for this app.** The site runs entirely in the member's browser and does not need one; a secret in a web page would be public.

### What `Files.ReadWrite.All` means, honestly

It is a *delegated* permission: the site acts only *while a member is signed in and only as that member*, and can read and change only files that this member can already open in OneDrive or SharePoint. It grants nothing when nobody is signed in and never reaches a file the member could not open in Excel themselves. The site only ever uses it on the one workbook pinned in the configuration (or confirmed on the Diagnostics page).

Why `.All` and not plain `Files.ReadWrite`: Microsoft defines delegated `Files.ReadWrite` as access to "the signed-in user's files", meaning the member's own OneDrive, and `Files.ReadWrite.All` as "all files the signed-in user can access", which is what a file kept in *another* member's OneDrive and shared with them is. The club workbook lives in one member's OneDrive and every other member reaches it by drive id. On 2026-11-05, with `Files.ReadWrite`, Microsoft Graph answered `403 accessDenied` for the secretary, who could open the very same workbook in Excel. The word "All" describes the reach of the *member's* existing access, not a licence to everything in the tenant; the application-only permission of the same name is a different thing and is not used. There is no narrower delegated permission that reaches a shared workbook and still allows writing to an Excel table.

## C. Restrict sign-in to approved board accounts

The tenant setting in step B3 already blocks every account outside TPAHA. To limit it further to named board members:

1. **Identity → Applications → Enterprise applications → TPAHA Books → Properties**: set **Assignment required?** to **Yes**, then **Save**.
2. **Users and groups → Add user/group**: select each board member who should use the site, **Select**, then **Assign**. (Assigning a group instead of individuals needs a Microsoft Entra ID P1 licence; individuals work with any licence.)
3. An account that is not assigned sees a Microsoft error at sign-in ("the signed in user is not assigned to a role for the application", AADSTS50105) and never reaches the site's data.

Remember: sign-in permission and workbook permission are separate. A member also needs edit access to the workbook itself in OneDrive/SharePoint, exactly as if they opened it in Excel. Sharing the workbook is a decision for the association, not something the site does.

## D. Configure the site

**Done on 2026-09-11.** `site/js/config.js` carries the Application (client) ID and the Directory (tenant) ID
from part B. Both are identifiers, not secrets, which is why they sit in a file the site publishes; who may
sign in and what they may open is still decided by Microsoft 365. There is no client secret and there must
never be one.

One thing to understand before changing that file, stated precisely. The configuration blanks the ids for
**local hostnames** (`localhost`, `127.0.0.1`, `::1`, and a page opened as a `file://` URL) and supplies
them for **every other hostname**. It is a denylist of local addresses, not an allowlist of the published one.
A page served from a developer's machine therefore runs in test mode against the in-memory sample workbook,
which is how the automated tests stay offline, while a copy served from a LAN address or a fork published
elsewhere would carry the client id.

That is deliberate, and the client id is not what protects the workbook. Two other things do. The registration
accepts exactly one SPA redirect URI, so a sign-in begun at any other address is rejected by Microsoft before a
token is issued. And "Assignment required" limits sign-in to the accounts you assigned, who can already open
the workbook themselves. A client id is an identifier, not a credential, which is why it may sit in a published
file at all.

For a member the rule is simply not reachable: it depends on the address the page was served from, not on a
flag or a query parameter, so nothing they can click, type or paste changes it. For a developer it means
serving the site from `localhost`, never from a LAN address.

Run `npm run verify:config` after any change here. It checks the id formats, the host rule, the redirect URI
the app actually derives, the scopes requested, and that no secret has crept into the site. It never contacts
Microsoft.

**Financial years (since release 2026.12.13).** The workbooks the Treasurer page may open are listed in one table, `FINANCIAL_YEARS` in `site/js/config.js`: 2026 is enabled and pinned to the club workbook exactly as before; 2027 is enabled since release 2026.12.16 and pinned to `TPAHA_2027.xlsx` by the identifiers Microsoft reports for that file. After signing in, the member chooses a year; the page opens only that year's configured workbook, checks that the workbook's own year cell (`ConfigHidden!A1`) says the same year before showing or writing anything, and never falls back to another year or searches by file name. Switching a new year on is described in `docs/year-activation-checklist.md`. The sentences that follow describe the 2026 pin, which is unchanged.

The 2026 entry is pinned to the club workbook, `TPAHA_2026.xlsx` (drive id and item id as shown on the Diagnostics page; done 2026-11-03). The published ledger page opens that file for every member on every device once they have signed in and chosen 2026 Financials; it has no picker and no "choose a different workbook", a copy a device remembered from the earlier picker is ignored and cleared, and when the file cannot be opened the page shows the access error (status, code, request id) and stops rather than searching for other copies. Locally served pages keep blank ids and the in-memory sample, so the automated tests never touch the club workbook. `npm run verify:config` checks the pinned ids. The Diagnostics page keeps its own search for comparing copies.

Commit and push. Pages redeploys within a couple of minutes. Change `appVersion` whenever you deploy so phones
pick up the new files, and since release 2026.12.13 change the `data-release` value in the four pages
(`index.html`, `ledger.html`, `storage.html`, `diagnostics.html`) to the same value: a small script in each page
compares it with the installed service worker and refreshes an out-of-date phone before anything else runs
(`npm run verify:config` fails if the values disagree, and if `index.html` and `ledger.html` are not identical); it was `2026.09.11` for that change, `2026.11.03` for the pinned workbook and `2026.11.05` for the
`Files.ReadWrite.All` scope (members' browsers cache `auth.js`, so the scope change needs a new version to reach them).

**What publishing this change does.** Until it is pushed, the live site is a harmless test-mode page. Once it
is, the published site asks assigned members to sign in and can read and write the workbook they choose. That
is the intended next stage, but pick the moment deliberately rather than letting it ride along with an
unrelated push.

## E. The pilot workbook and the one-writer rule

The pilot is the copy named "TPAHA_2026 (1)" in its owner's OneDrive. Only that owner can reach it until it is shared. Do not move the copy to a shared area or share it more widely without agreement.

**Writer model for the pilot: one designated writer at a time** (accepted by Cody on 2026-09-08). Microsoft Graph offers no lock or conditional write for Excel tables, so two people changing rows of the transaction table at the same instant can make a delete or correction hit the wrong row. The app reads and evaluates the table right before every such request, detects and names a misdirected one afterwards, pauses, and offers explicit repairs, but it cannot prevent a shift that happens in the instant between its read and its request (`docs/workbook-mapping.md` §3b). The pilot therefore does **not** support simultaneous editing, and the app says so:

- a blue band on every ledger screen states the rule (`config.js` → `pilot.writerModel: 'single'`, `pilot.note`);
- before the first Correct or Delete of a browser session the member confirms that nobody else is writing (another member on the page, another device or tab, Excel, the old script buttons);
- a second tab of the same browser is detected and is read-only (since the 2026-12-15 corrections its forms are switched off and it does not store, change or clear the first tab's recovery records; which tab is the writer is decided by an exclusive Web Lock held while a year is open, never by waiting for another tab to answer, and a browser without Web Locks is read-only); this covers the ledger and the Diagnostics page together (whichever TPAHA Books tab opened first in that browser owns writing; the Diagnostics write test is refused in any other tab, while its read-only checks still run). A browser without BroadcastChannel cannot detect other tabs and says so; use one tab there;
- within one page, operations run one at a time: a second Save, Delete or repair is refused while one is running, and the adapter queues anything that slips through so every operation reads fresh row positions first;
- what a page cannot detect is covered by agreement: while a tester is using the page, nobody opens the workbook for editing in Excel or runs its script buttons. A single-tester pilot on the test copy is the recommended first step; a second tester joins only for turn-taking, never at the same time.

Going beyond one writer is a board decision with three options, none adopted here: keep turn-taking by agreement; remove the old buttons and lock `LOG` so that every change goes through one path (then a serialising backend for the app becomes meaningful); or change the workbook so that no positional operation is needed (a status column for voided rows, with the month and annual formulas excluding them). `IMPLEMENTATION_STATUS.md` presents these with their remaining risks.

## F. First live test (Checkpoint 2)

**Use `docs/checkpoint-2-runbook.md` on the day.** It carries the five prerequisites (including how to read
the three Office Scripts and what to check in them), the run itself, what to send back, and the stop
conditions. The steps below are the same run, in short.

1. Open `<site address>diagnostics.html`, press **Sign in with Microsoft**.
2. **Identify workbook**: press Find, confirm the row whose name is exactly `TPAHA_2026 (1).xlsx` (check the folder, size and last-modified time), press Choose.
3. **Read-only checks** run automatically: workbook opens, transaction table present with the expected columns, sorted helper table present, workbook year, prior-year balance, sorted table consistent with the transaction table. All six must show OK. **While any check shows Problem, the write test cannot be started** (its button stays off and the page says why); nothing is written to a workbook that fails a check.
4. **Prove access**: type the workbook name exactly as shown, press **Run the connection test**. It adds one row described "TPAHA Books connection test", reads it back, deletes it, rebuilds the sorted helper table, and compares **exactly these areas** with their state before the test: the transaction table's values and number formats, the sorted helper table's values and number formats, `ENTRY!B23`, the formulas of `January!A4:O40` and of `Annual <year>!A3:N19`, and both tables' row counts. It does **not** compare other worksheets, formatting outside those ranges, table styles, names, protection, data validation or workbook-level features; the page lists what was and was not compared. Then open the workbook in Excel, use **File → Info → Version history** to look at the versions the test created, and confirm nothing else changed.
5. Press **Copy log** and paste the log into the status report or send it to the developer. The log contains request ids and timings, no records.

If any step fails, stop there; nothing further is attempted, and the log says which step and why.

Before step 4 (the first live write), two things the developer cannot check from here:

- **The old Office Scripts and the Timestamp column: done on 2026-09-10.** None of the three reads, compares or parses that column, so the app's nine-digit timestamps do not affect them. One incompatibility was found and fixed (helper-table sort order). Still to send before the pilot: the source of the fourth script, **RefreshReports**, named in the others' error messages. See `docs/workbook-mapping.md` §7.
- **The workbook is quiet.** Nobody has it open for editing in Excel, and no script is running, while the Diagnostics test runs (one-writer rule, part E).

## G. Going live later (Checkpoint 3)

Only after the pilot: agree which workbook is the live record, share it with the assigned members, pin its ids in `config.js`, remove the test copies, and re-run the Diagnostics read-only checks (not the write test) against the live workbook.
