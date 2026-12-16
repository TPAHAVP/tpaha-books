# Opening the 2027 financial year: checklist

For the treasurer and the administrator. Until every box is ticked and the change has been reviewed and
approved, **2027 Financials** stays greyed out as "Coming soon" on the year screen, and the 2026 workbook keeps
working exactly as it does now.

**The 2027 workbook already exists.** `TPAHA_2027.xlsx` was built, checked and placed in the `Financial Records`
folder in OneDrive in December 2026. **Do not make it again**: do not copy the 2026 workbook, do not rename
sheets, do not change the year cell, do not delete table rows. This checklist only *checks* the finished file
and then connects the Treasurer page to it.

What this checklist does **not** do: nothing is carried over automatically, nothing is archived, and no 2026
record is changed. The 2026 workbook is left alone and stays available on the year screen.

## Leave these exactly as they are

- **The categories.** The eight category names, their types (Deposit or Withdrawal) and their order are fixed
  for a like-for-like rollover: Membership, Grub Box, Arena Storage, Misc Income, MB Hydro, Taxes/Ins,
  Misc Exp, Bank Chgs. The Treasurer page's reports use those exact names and columns
  (`site/js/ledger/model.js`, `site/js/ledger/app.js`), and so do the monthly and annual sheets. **Adding,
  renaming, retiring or reordering a category is not part of opening a year.** It needs its own compatibility
  review of the page, the workbook formulas and the Office Scripts first.
- **The protection.** The `ENTRY` sheet and the twelve month sheets are protected with a password, and
  `Annual 2027` is protected without one. Do not unprotect, re-protect or change the password as part of this
  checklist. The Treasurer page only needs the month sheets to allow *formatting rows* (it shows and hides
  rows), which the finished file already allows.
- **The blank rows.** The transaction table (`LOG_Table`) and the sorted helper table (`LOG_Sorted_Table`) each
  hold their headings and **one blank row**. That is how the finished file was built. Do not clear, fill or
  delete those rows. The page leaves the blank row alone and adds the first entry below it.
- **The formulas.** No accounting formula is changed by this checklist or by the page.
- **The shared Office Scripts, sharing settings and Microsoft Entra settings.**

## The opening balance: blank is not zero

`ENTRY!B23` (the prior-year balance) is **blank** in the finished file, on purpose: the reconciled 2026 closing
figure is not final until year-end.

- **Blank** means "not entered yet". The page says so in Settings, under the monthly reconciliation and under
  the annual summary, and counts the opening balance as $0.00 until then, exactly as the workbook's own
  formulas do. It never fills the cell in.
- **$0.00** is a figure somebody typed and saved. Type `0` only if the approved opening balance really is zero.
- [ ] **When the 2026 closing figure has been reconciled and approved by the board**, the treasurer enters it
      once: in the Treasurer page under **Settings → Prior-year balance → Save to workbook**, or by hand in
      `ENTRY!B23`. The page never copies it from the 2026 workbook. Until then the cell stays blank; do not put
      a provisional figure in it.

## Part 1. Check the finished file (reading only)

Nothing in this part changes the workbook. Do it in Excel for the web without typing in any cell, or on the
Diagnostics page.

- [ ] **It is the right file.** In OneDrive, in the same `Financial Records` folder as `TPAHA_2026.xlsx`, there
      is exactly one file named exactly `TPAHA_2027.xlsx`. Files with other names (`TPAHA_2027_TEST`,
      `TEST_v2`, a backup, a copy with a number such as `(1)`) are **not** it and are never connected.
- [ ] **Sharing matches 2026.** The same board accounts that can edit `TPAHA_2026.xlsx` can edit
      `TPAHA_2027.xlsx`. No "anyone with the link" link. Sharing is changed only by the owner of the file, and
      not as part of this checklist.
- [ ] **Structure, by eye.** The tabs are `ENTRY`, January to December and `Annual 2027`. The headings say
      2027. No cell shows `#REF!` or `#NAME?`. Every month is empty and `Annual 2027` shows no income and no
      expenses.

## Part 2. The administrator identifies the file and prepares the change

Nothing in this part writes to either workbook.

- [ ] **Exact file identifiers, from Microsoft.** On the published site open **Diagnostics**, sign in and press
      **Find**. The list now searches for every file name in `site/js/config.js` (so `TPAHA_2027.xlsx` is
      found while 2027 is still disabled) and has a **Configured name?** column: the one row marked *Exact
      configured name for 2027* is the candidate; rows marked *Similar … not the configured name* are test
      copies, backups or numbered copies. If more than one row has the exact name, stop and resolve that
      first. Press **Choose** on the exact row and copy the **Drive id** and **Item id** it shows. Compare the
      folder and the last-changed time with what OneDrive shows.
      Never take identifiers from a sharing link, an address bar, an email, a local file path or a guess, and
      never from a test copy.
      *Limits, stated plainly:* the Diagnostics search looks in the signed-in member's own OneDrive and in the
      files shared with them. A name match is a hint, not proof: the folder, the owner and the ids decide.
      This search has been exercised with made-up files only; it has **not** been run against Microsoft 365
      for the 2027 file.
- [ ] **Read-only checks.** Still in Diagnostics, look at the read-only checks for that file. The year shown
      must be **2027** and the two tables must be present with the expected columns. The line
      *Prior-year balance (ENTRY!B23)* will say **blank** until the approved figure has been entered; that is
      expected and is not a fault of the file.
      **Do not run the write-capable connection test (self-test) on the real 2027 workbook, or on the 2026
      workbook.** While the balance is blank the page keeps that test switched off by itself.
- [ ] **No artificial test entry.** The real 2027 workbook receives its first write from the treasurer's first
      real 2027 transaction. If a write test is wanted at all, it is done on a disposable copy that is named
      as a test and deleted afterwards, and only with the owner's agreement.
- [ ] **The configuration change** (prepared in advance as a separate diff, see
      `data/review/2026-12-15-activation-2027.diff`): in `site/js/config.js`, in the `FINANCIAL_YEARS` table,
      fill in the 2027 `driveId` and `itemId` and set `enabled: true`. Leave the 2026 entry exactly as it is.
      Change `appVersion` and the `data-release` value in the four pages to the new release date. In
      `tools/verify-config.mjs`, record the two identifiers under `EXPECTED` and replace the three checks that
      today require 2027 to be disabled and empty with the checks for an enabled, pinned 2027.
      *Limit, stated plainly:* until that change, `npm run verify:config` **requires** 2027 to be disabled and
      without ids, so the verifier has to change in the same reviewed commit as the configuration.
- [ ] **Verify before publishing.** Run `npm run verify:config`, `npm test` and `npm run test:e2e`. The
      configuration check refuses a year that is enabled without a name and both identifiers, a year listed
      twice, two years pointing at the same file, and a release number that does not match in all four pages.
- [ ] **Independent review, then Cody's approval, then publish** in the usual way (reviewed commit, push to
      `main`). Nothing is published before that approval.

## Part 3. First opening, after publishing

- [ ] Sign in on the published site and choose **2027 Financials**. The header says 2027 Financials, the list is
      empty, and Settings shows `TPAHA_2027.xlsx`. If the balance has not been entered yet, Settings says so.
      Opening the year writes nothing.
- [ ] Choose **Change year**, open **2026 Financials**, and confirm the 2026 records are all there.
- [ ] The treasurer's first real 2027 entry gets number **1**. Check it in Excel: it is on the January (or its
      own month's) sheet and in `Annual 2027`, and the blank first row of the hidden `LOG` table is still there.

## If something is wrong

- The page says the workbook "says it is for 2026" (or any year other than 2027): the identifiers point at the
  wrong file. The page never repairs a workbook. Switch 2027 off again and check the identifiers; do not edit
  the year cell to make the message go away.
- The page says it cannot find or open the workbook: the identifiers are wrong or the file is not shared with
  that account. The page does not look for another file and does not open 2026 instead.
- To switch 2027 off again: set `enabled: false` for 2027 in `site/js/config.js`, change the release number,
  and publish. 2026 is unaffected, and nothing in either workbook is changed by switching a year on or off.
