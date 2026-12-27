# document-preflight

Checks résumés and cover letters against your own rules before you send them, and opens a
pass/fail report.

Select one or more Word files in Windows, right-click, and choose **Send to > Preflight
Check**. The report lists each problem with its page and the exact line. It never changes a
document.

**Credit.** Designed and directed by Jason Miller. Built with Claude Code.

## What it checks

You set the rules in one text file. The example rules are made up, so change them to fit
your documents.

| Result | Documents | Checks |
|---|---|---|
| **Fail** | Résumés | Too many pages; an employer or section split across two pages; a heading left behind on the page before; bullet spacing; doubled rule lines, or one on a bullet |
| **Fail** | Résumés and cover letters | A header line that differs between the two |
| **Fail** | All | Fonts; bold, if you turn it off; file name; banned words and characters; leftover placeholders such as `[Company]` or `TODO` |
| **Warning** | Résumés | Months in job dates |
| **Warning** | Cover letters | The company in the file name is never mentioned |
| **Warning** | All | Bullets that start with the same verb; words you want to double-check; numbers written as words; British spellings; comments, tracked changes, and highlighting |

Page numbers come from Word itself, so they should match what you see when you open the file.

## What you need

- Windows 11. It hasn't been tested on Windows 10.
- The desktop version of Microsoft Word. Without it, the page checks can't run, and the
  report says so.

## Set up

**1. Put this folder where it will stay.** The menu entry points to it. If you move the
folder later, do step 3 again.

**2. Make your own rules.** Open PowerShell in this folder and run the lines below. They
copy the example and open your copy. They would replace rules you already have, so run them
only the first time.

```powershell
copy rules.example.psd1 rules.psd1
notepad rules.psd1
```

Change the names, section headings, employers, fonts, and word lists. Notes in the file
explain each one.

**3. Add the menu entry.**

```powershell
powershell -ExecutionPolicy Bypass -File install.ps1
```

This makes one shortcut in your Send To folder. It doesn't change the registry. Use this
command and not **Run with PowerShell**, because Windows blocks downloaded scripts by
default.

## Use it

1. Select one or more `.docx` files in File Explorer.
2. Right-click, then choose **Show more options > Send to > Preflight Check**.
3. Wait for the report to open in your browser. Allow 10 to 20 seconds for a few files.
   Nothing shows on screen until then.

| Label | Meaning |
|---|---|
| Fail | Breaks a rule |
| Warning | Worth a look. Never fails a document |
| Not checked | The check couldn't run, and the report says why |
| Incomplete | No failures, but a page check on the résumé couldn't run |

- If a document is open, the **saved** version is checked. Save first.
- A résumé and its cover letter are compared even if you select only one, as long as both
  are in the same folder and their names match your naming rule.

**Copy for Claude**, at the top of the report, copies every failure and warning with
instructions to fix only the failures. Paste it into a chat with an assistant that can edit
your documents. The button appears only when there is something to fix.

## How your résumé needs to be laid out

The page and date checks depend on these:

- Each section heading is on its own line and matches a heading in your rules.
- Each employer line has a tab, then the dates, with at least one four-digit year.
- Bullets are real Word bullets, not typed symbols.

If a heading in your rules isn't in the résumé, the report names it and the résumé can't get
a pass.

## Safety and privacy

- **Your documents:** the scripts only read them. Word opens temporary copies, which are
  deleted afterward.
- **Word:** the tool starts its own hidden Word with macros off. It stops if it can't
  confirm that this Word is separate from any window you have open.
- **Saved reports hold text from your documents.** The newest 20 are kept in
  `%LOCALAPPDATA%\document-preflight`.
- **Network:** the scripts make no network calls. Word is a separate program and might make
  its own.
- **Your rules:** `rules.psd1` can name you and your employers. The `.gitignore` file keeps
  Git from adding it to a public copy.

## Limits

- It checks format and wording. It can't tell whether a claim is true or well written.
- It finds doubled rule lines, but not a missing one.
- It shows where pages break today, not whether a later edit would move them.
- The word lists and patterns are in English.
- If a rule has a typo, the report gives a line to look at. The mistake can be a few lines
  above it.

## What was tested

On December 26, 2026, on Windows 11 with Word 16.0.20625 and Windows PowerShell 5.1:

- **This folder's 106 tests**, which build made-up documents and plant one fault in each.
  They cover every check above, a missing or broken rules file, rules left blank or mistyped,
  a document that is open elsewhere, a Word that can't start or stops responding, and
  installing and uninstalling in a temporary folder.
- **A fresh Git copy** with Windows line endings and every file marked as downloaded.

**Not tested with this public copy:** a real résumé, the real Send To menu, the copy button,
other versions of Word, and a PC without Word. A missing Word was only simulated.

Run the tests with:

```powershell
powershell -ExecutionPolicy Bypass -File tests\Test-Preflight.ps1
```

They take one to two minutes and work in a temporary folder. They start several hidden copies
of Word and freeze one on purpose, but leave any Word window you have open alone.

## Remove it

```powershell
powershell -ExecutionPolicy Bypass -File uninstall.ps1
```

This removes the menu entry and the saved reports. Then delete this folder. Your documents
stay.

## License

MIT. See [LICENSE](LICENSE).
