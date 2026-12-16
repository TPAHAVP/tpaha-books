# Board member guide: TPAHA Treasurer

TPAHA Treasurer is a web page that lets you add and correct treasurer ledger entries from your phone or
computer. Everything you save goes straight into the association's Excel workbook in OneDrive, the
same file the treasurer opens in Excel. There is no separate copy.

## The pilot rule: one writer at a time

During the pilot, **one person writes at a time**. Do not use the page in two tabs or on two devices at
once, and do not type in the workbook in Excel or press its old script buttons while someone is using the
page. The page says so in a blue band, and asks you to confirm it before your first Correct or Delete. It asks
once each time you sign in and open a year: again after the page has locked, after another account signs in,
and after you change to another year, but not for every action. It runs your own changes one at a time.

**A second tab is read-only.** If the page is already open in another tab of the same browser (the Diagnostics
page counts as a tab too), the second tab shows the records but its forms and buttons are switched off: it saves
nothing, and it does not keep what is typed in it. Use the first tab. To write from the second tab instead,
close the first one, then press **Change year** and open the year again. The browser itself decides which tab
is the writer, at once; it does not depend on the other tab answering, so a slow or sleeping tab cannot let two
tabs write. While a save from the first tab is still on its way, no other tab can take over.

**An out-of-date browser is read-only too.** The page needs a browser feature (Web Locks: Chrome and Edge since
2018, Firefox since early 2022, Safari and iPhone/iPad since iOS 15.4 in March 2022) to be sure that only one tab
writes. Where it is missing, the page shows the records, says so in the blue band, and does not save. Update the
browser, or use another device, to add or correct entries. The reason: Excel Online cannot lock a row for one
person, so two people changing rows at the same moment can affect the wrong row. The page detects that
and pauses (see below), but it cannot always undo it.

## Open it

1. Open the link or shortcut you were given. Every way in (the link, the shortcut in the PDF, the icon on your phone's home screen) opens the same page, titled **TPAHA Treasurer**.
2. Press **Sign in with Microsoft** and sign in with your TPAHA account, the same one you use for email. You will never be asked for your password by the site itself; the sign-in page is Microsoft's. Microsoft asks for your sign-in **every time** the page is opened; that is deliberate.
3. On **Choose a financial year**, press the year you are working in: **2026 Financials** or **2027 Financials**. Each year is its own workbook; check the year shown at the top before you enter anything. In 2027 the page says the prior-year balance has not been entered until the treasurer enters the approved 2026 closing figure. A year marked **Coming soon** cannot be opened yet. The page never opens a year by itself.
4. The year you chose is shown at the top of every screen. **Change year** takes you back to the year list without signing in again.

If you see "not assigned" from Microsoft, your account has not been added yet; ask the administrator.

## Add a transaction

Fill in the date, Deposit or Withdrawal, the category, the amount, a description, and the cheque number if any. Press **Save to workbook**.

Watch the line under the button:

| It says | It means |
|---|---|
| **Unsaved changes** | You have typed something that is not in the workbook yet. |
| **Saving to the workbook…** | Your entry is being written and then read back. Leave the page open. |
| **Checking the workbook (reading only)…** | The site is looking whether an earlier attempt reached the workbook. It writes nothing while checking. |
| **Saved to workbook · #31** | Done. Microsoft confirmed the write and the site read the row back. #31 is its transaction number. |
| **Could not save** | The workbook was not changed, or the answer was lost on the way. Press **Check workbook** (reads only) or **Save**: the site first looks in the workbook for that same attempt before it writes anything, so nothing is written twice. |
| **Not finished: your entry is in the workbook as #31, but…** | The row is there; its finishing steps (number formats, number check, the sorted helper table) are not confirmed. The button now says **Finish saving**; press it. The entry itself is not written again. |
| **Someone else changed this record** | Another member (or someone in Excel) changed the same row since you opened it, so nothing was written. Press **Reload record** to read it again: if what you typed differs from the version now in the workbook, the site shows both and asks whether to **keep what you typed** (it will then be saved onto the row as it now stands) or to **use the workbook version**. Nothing you typed is replaced without that question. |
| **Another change is still being saved…** (short message) | One change at a time: the previous save, delete or repair has not finished. Wait a moment and press again. You can keep typing meanwhile. |
| **Transaction saved. Excel report formatting still needs updating.** (green band) | Your transaction is in the workbook and is safe. What did not finish is only which rows the monthly sheet shows in Excel, so the new row could sit hidden if someone opens or prints that sheet. Press **Finish report formatting**. It sets the rows, and first rebuilds the helper table those sheets read if that is what is blocking. It never touches your transactions, so it cannot add one a second time however often you press it. The band waits for you and comes back if you reload. |
| **Changes are paused** (red band at the top) | A change could not be verified; see "If something needs checking" below. |

You need an internet connection to save. If you lose signal, what you typed stays on the screen until you can save; it is not saved anywhere until the line says **Saved to workbook**. If you close the page or your phone reloads it, what you typed in the entry form or in a correction, and any unconfirmed attempt, come back (when the browser was able to store them); the site checks the workbook (reading only) and tells you what it found before you save again.

If you keep typing while a save is running, or after an attempt that was not confirmed, the newer text stays on screen and stays **Unsaved**. It is never reported as saved because an older attempt landed: the older attempt is finished first, then you press Save again for the newer text.

## Find, correct, delete

- The list shows the workbook's transactions. Use the date range or the search box to narrow it. **Refresh** re-reads the workbook, so changes made by others or directly in Excel appear.
- **Correct** opens the row so you can fix a typo or amount. Save works the same way as above. If you keep typing while a correction is saving, the saved version goes into the workbook and your newer text stays on screen as unsaved, aimed at that saved version; it survives a reload and saves normally when you press Save again. The corrected row keeps its number, but in the workbook it moves to the end of the transaction table (the site writes the corrected copy, checks it, then removes the old copy); the monthly sheets are unaffected because they sort by date. If the page is reloaded halfway, the correction reopens and is checked before anything more is written.
- **Delete** asks you to confirm, then removes the row from the workbook. Right before removing it the site reads the table once more and removes the row only if it is still exactly where it expects; otherwise it looks again or stops. If the row changed since you loaded it, you get the "someone else changed this record" message instead.

Transaction numbers: a new entry gets the highest existing number plus one. Two members adding at the same moment both land; if they drew the same number, one of them is renumbered to the next free number and told. If the highest-numbered transaction is deleted, its number can be given to a later entry. Existing entries are never renumbered when corrected.

## If something needs checking

If, despite the one-writer rule, two changes hit the same part of the table at the same instant, a delete or correction can affect the wrong row. The site compares the table before and after every such change and then:

- shows a red band **Changes are paused** with exactly what it knows: which row was affected (with the values this device last saw), whether two copies of a record now exist, and a list of checks that must pass before saving resumes;
- refuses every save until those checks pass. **Refresh and reloading the page keep the pause**; the record of the problem is kept in your browser;
- never repairs anything on its own. Where a repair is possible, the band offers a button (**Restore #N as last seen**, **Remove this copy**) that acts only after you confirm. Values restored this way are what *this device* last saw; a change made by someone else in between would not be included, so when in doubt open the workbook in Excel and use **File → Info → Version history** first;
- **Check whether this is resolved** re-reads the workbook and shows each check as OK, Not yet, or Cannot tell. When all are OK the band turns green ("Resolved, verified") and saving resumes. If something cannot be told from the table (the removed row could not be identified), a second button lets you mark it resolved after you compared the workbook with version history; the site refuses that shortcut while any check still fails.

Tell the treasurer whenever this band appears.

## Why the monthly sheets look right in Excel

Each monthly sheet has room for thirty transactions and hides the rows it is not using. When you save, correct
or delete something, the site updates which rows that month shows, so the sheet is right when the treasurer
opens or prints it in Excel. You do not need to press any button in the workbook afterwards. If that last step
does not finish, the green band above tells you and offers to finish it.

## Months and Annual

These tabs show what the workbook's own monthly sheets and annual summary calculate, read straight from the workbook. A small note tells you whether the site's own arithmetic agrees; if it ever says they differ, tell the treasurer.

## The prior-year balance: blank is not zero

The opening balance of a year is the **prior-year balance**, one cell in the workbook, shown under **Settings**.

- If that cell is **blank**, the page says that the balance *has not been entered yet*. The reports then count
  the opening balance as $0.00 for the time being, as the workbook itself does, and say so under the figures.
  A blank cell is **not** a confirmed $0.00. A new year's workbook starts this way until the closing figure of
  the year before has been reconciled and approved.
- The page never fills the balance in, and never copies it from another year. The treasurer types the approved
  figure in Settings and presses **Save to workbook**. An empty field is never saved as zero; type `0` only if
  the approved balance really is zero.
- **A balance you have typed but not saved is not kept.** If the page locks, is closed or is left before you
  press **Save to workbook**, enter it again.

## When you are finished: the page locks itself

There is no Sign out button. The page locks, and asks for your Microsoft sign-in again, when:

- you close the tab or the browser, reload the page, or go to another page in the same tab;
- you come back to it with the browser's Back button;
- **15 minutes** pass without you touching it (also when your phone was asleep in between).

Switching briefly to another app and back does not lock it and does not lose what you were typing; the page
only hides the records while it is in the background. On a shared computer, close the tab when you are done.

What the lock does and does not do, plainly:

- It closes **this page's** access to the workbook and removes the records from the screen. It does **not** sign
  you out of Microsoft 365: Outlook, OneDrive and Excel in the same browser stay signed in, and it cannot
  close other tabs. On a shared computer, also sign out of Microsoft 365 itself or close the whole browser.
- What you had typed in the **entry form** or in a **correction** and not saved is **kept on this device** (in
  this browser), when the browser accepts it. It comes back only when the same account signs in and opens the
  same year. The lock screen tells you whether it was kept; if the browser refused to store it, it says so, and
  the text has to be entered again (if you had already pressed Save, look for the transaction in the list first).
- A **prior-year balance** typed in Settings and not saved is **not** kept; enter it again.
- The Settings tab says the same under "Kept on this device".

If Microsoft refuses the sign-in or the workbook cannot be opened, the page says why and offers **Try again**,
**Choose a year** and **Use another account**.

## What the site never does

It never keeps a separate database, never emails or copies the records anywhere, never stores your password, and never changes the workbook's formulas or layout. Everything it writes is a row in the transaction table, the sorted helper table the monthly sheets read, or the prior-year balance cell, and it checks each write by reading it back.
