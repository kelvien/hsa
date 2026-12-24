# HSA receipt importer

Email one receipt as a file attachment to your Gmail account with the subject **hsa**. The subject must be exactly `hsa` in any letter case, such as `HSA` or `Hsa`; anything else, including `Re: hsa`, `Fwd: hsa`, or `HSA receipt`, is ignored. In the email body, write:

```text
date: 2026-12-24
who: sam
provider: Bright Smiles Dental
for: Dental exam
cost: $45.00
notes: optional
```

Use the date printed on the receipt after `date` (`2026-12-24` or `12/24/2026`), `alex` or `sam` for `who`, the provider's name after `provider`, a single-line description after `for`, and a positive USD amount such as `$45`, `$45.00`, or `$1,250.00` after `cost`. These five lines are required; `notes` is optional. The receipt date can't be later than the day you send the email. The importer uses these fields as entered; it never reads the contents of the attachment.

**Forwarded receipts without an attachment:** forward the receipt email to yourself, change the subject to exactly `hsa`, and type the fields above the forwarded part. Only your lines above `---------- Forwarded message ---------` (or Apple Mail's `Begin forwarded message:`) are read. If the forwarded email has no attachment, the whole email is saved to Drive as a PDF named `date_provider_for.pdf`. Pictures sent inside the email are included; pictures loaded from the web may not appear. If it has exactly one attachment, that file is saved instead.

To avoid retyping the format, bookmark this link or add it to your phone's home screen. Replace `YOUR_GMAIL@gmail.com` with your address first. It opens a new email with the subject and fields filled in; add the details and attach the receipt.

```text
mailto:YOUR_GMAIL@gmail.com?subject=hsa&body=date%3A%20%0Awho%3A%20alex%0Aprovider%3A%20%0Afor%3A%20%0Acost%3A%20%24%0Anotes%3A%20
```

The receipt date decides where everything goes: the original file is saved under `YYYY/MM` in your configured Drive folder, and the `YYYY` tab in your spreadsheet gets one row filling these columns:

| date | who | description | provider | cost | notes | receipt link |
|---|---|---|---|---|---|---|
| receipt date | `Alex` or `Sam` | `for` | `provider` | `cost` as a number | `notes` | link to the saved file in Drive |

Column names are matched case-insensitively, so your existing headers work in any order. If a tab is missing one of these columns, it is added on the right. The `who` line must name someone in `RECEIPT_PEOPLE` at the top of `ReceiptParser.gs` (currently `Alex` and `Sam`), in any case, and is written as plain text spelled as in that list, so `who: SAM` becomes `Sam`. To add a dependent, add their name to that list and push to `main`. The saved file is renamed `date_provider_for` with its original extension, for example `2026-12-24_Bright Smiles Dental_Dental exam.pdf`.

## Set up in your Google account

1. Create a standalone project at [script.google.com](https://script.google.com). Copy `Code.gs`, `ReceiptParser.gs`, and `ReceiptLedger.gs` into three script files. In **Project Settings**, enable **Show "appsscript.json" manifest file in editor**, then replace the manifest with `appsscript.json` from this repository. Change `timeZone` if needed. If you linked a standard Google Cloud project, enable the Gmail API and Drive API there as well.
2. Under **Project Settings → Script properties**, set `RECEIPT_FOLDER_ID` to the ID after `/folders/` in your Drive URL and `RECEIPT_SHEET_ID` to the ID between `/d/` and `/edit` in your spreadsheet URL. The account running the script needs edit access to both. The script does not create a replacement spreadsheet or root folder if a destination is missing.
3. Run `setupReceipts` and authorize the requested Google permissions. It checks access to the configured resources and the current year's layout. If that tab exists, it adds any missing columns and removes dropdowns from its `who` column. To choose who can send receipts, add a `RECEIPT_SENDERS` script property listing the allowed From addresses, separated by commas (for example `alex@example.com, sam@example.com`). Emails from any other address are ignored. If the property isn't set, only emails from the Gmail account running the script are accepted. `setupReceipts` logs the addresses currently allowed. It also creates the Gmail label `Receipts/HSA` if it's missing, adds a Gmail filter that applies that label to emails from the allowed senders with subject `hsa`, and labels matching emails you already have. The importer reads only emails with that label, whether or not they're in the Inbox. Gmail filters can't require an exact subject, so the filter may also label emails like `HSA statement`; the importer skips those. Run `setupReceipts` again after changing `RECEIPT_SENDERS` to update the filter.
4. Send yourself a **synthetic** receipt first, with the fields above in the email body and a sample file attached. Run `processReceipts` and check the Drive file and dated tab. Then run `installReceiptTrigger` to enable processing approximately every 15 minutes. To disable it, remove the `processReceipts` trigger from the project's **Triggers** page.

## Yearly tabs

- Existing tabs must be named with the four-digit year, such as `2026`. The importer looks for one recognizable description and amount header row in the first 20 rows. It reuses matching columns in their existing order, appends rows below existing content, and adds any missing columns on the right. If it can't identify the layout unambiguously, it leaves the tab and email unmodified and reports the year in the execution log.
- For a missing year, the importer creates the tab on the first receipt as the second tab. If the sheet has a tab named `Template`, the new tab is a full copy of it, including formatting and formulas, so keep the `Template` tab free of receipt rows. Any dropdown in the copy's `who` column is removed, because `who` is plain text. Its header row must have recognizable description and cost columns. Without a `Template` tab, the importer copies only the column headings from the most recent prior populated year tab (or another populated year tab for older backfills), or uses `Date, Who, Description, Provider, Cost, Notes, Receipt link` if there are none. Existing summary formulas are not changed; check whether fixed-range formulas include newly appended rows.

## Deploy with GitHub Actions

[`.github/workflows/deploy-apps-script.yml`](.github/workflows/deploy-apps-script.yml) runs the tests and uploads `appsscript.json` and the `.gs` files with [clasp](https://github.com/google/clasp) whenever they change on `main`. You can also run it from the **Actions** tab. `.claspignore` keeps everything else out of Apps Script.

One-time setup:

1. Turn on **Google Apps Script API** at [script.google.com/home/usersettings](https://script.google.com/home/usersettings).
2. With Node.js 20 or later, run `npm install -g @google/clasp`, `clasp login`, then `clasp create --type standalone --title "HSA Receipts" --rootDir .` in this repository. Commit the generated `.clasp.json`; it contains only the script ID.
3. Store your clasp sign-in as a repository secret: `gh secret set CLASPRC_JSON --repo alex/hsa < ~/.clasprc.json`. It can edit your Apps Script projects, so never commit it or print it. To revoke it, remove **clasp** from [Google Account → Third-party connections](https://myaccount.google.com/connections).
4. After the first deploy, open the project (`clasp open`) and complete steps 2–4 under **Set up in your Google account**. Set the IDs under **Script properties** rather than adding a script file in the editor; each deploy replaces the project's files with the ones in this repository, while script properties and triggers are kept.

The workflow only uploads code. If a change to `appsscript.json` adds permissions, run any function once in the editor to approve them, or scheduled runs will fail.

## Errors and privacy

- Emails with missing or invalid fields, more than one file attachment, or no attachment (unless forwarded) are not imported. The execution log reports the problem; archive the rejected email and resend it with corrected fields and one attachment. Inline images are used only when the email has no regular attachment and isn't forwarded, so attach receipt photos as files.
- The Gmail message is labeled `hsa-processed` only after its ledger row is saved. Reruns reuse the Drive file and skip receipts whose Drive link is already in the **receipt link** column, so keep those links intact. Resending an already imported receipt in a new email can produce another row.
- No AI, OCR, or Google Docs conversion is used. Keep the project, receipts folder, and ledger private. Do not commit receipts or ledger exports to this repository.

Run the local tests with `node --test test/receipts.test.cjs` (Node.js 18+). They use synthetic inputs and do not connect to Google.
