# HSA receipt importer

Send receipts to your Gmail address with `+hsa` added before the `@`, such as `you+hsa@gmail.com`. Gmail delivers these to your normal inbox, and only emails sent to this address (in To, Cc, or Bcc) from an allowed sender are processed. The subject can be anything. The **first line of the body** is who it's for, such as `alex` or any other name, up to 100 characters.

- **Email it yourself** with the receipt attached as a file.
- **Forward a receipt email** to that address. Type the name above the forwarded part.

```text
sam

---------- Forwarded message ---------
From: CVS <receipts@cvs.com>
...
```

Google's Gemini model reads the receipt and fills in the date, provider, description, and cost. It reads the attachment if it's a PDF or a JPEG, PNG, WebP, or HEIC photo up to 15 MB, plus the email text. A forwarded email without an attachment is saved to Drive as a PDF; pictures sent inside the email are included, but pictures loaded from the web may not appear. If a forward has exactly one attachment, that file is saved instead.

To correct or skip Gemini, type any of these lines below the name. Typed values always win, and if you type date, provider, for, and cost, Gemini isn't called:

```text
sam
date: 2026-12-24
provider: Bright Smiles Dental
for: Dental exam
cost: $45.00
notes: optional
```

Dates can be `2026-12-24` or `12/24/2026`; costs are positive USD amounts such as `$45`, `$45.00`, or `$1,250.00`. A typed receipt date can't be later than the day you send the email. Only your lines above `---------- Forwarded message ---------` (or Apple Mail's `Begin forwarded message:`) are read, so the forwarded email's own `Date:` line is ignored.

When Gemini can't read a value, the cell is left blank and the notes column says what to check, such as `Check AI: cost`. If it can't read a valid date, the email's sent date is used and noted. If it isn't confident about the receipt, notes start with `Check AI: all values`, followed by any values it couldn't read.

To avoid retyping the start, bookmark this link or add it to your phone's home screen. Replace `YOUR_GMAIL` with your Gmail name first. It opens a new email to the `+hsa` address with the name line started; change the name if needed and attach the receipt.

```text
mailto:YOUR_GMAIL%2Bhsa@gmail.com?subject=hsa&body=NAME%0A
```

The receipt date decides where everything goes: the original file is saved under `YYYY/MM` in your configured Drive folder, and the `YYYY` tab in your spreadsheet gets one row filling these columns:

| date | who | description | provider | cost | notes | receipt link |
|---|---|---|---|---|---|---|
| receipt date | name from the first line | `for` | `provider` | `cost` as a number | `notes` and AI checks | link to the saved file in Drive |

Column names are matched case-insensitively, so your existing headers work in any order. If a tab is missing one of these columns, it is added on the right. The name on the first line (or a `who:` line, if the first line is a field) is written to the `who` column as plain text. To keep names spelled consistently, set the optional `RECEIPT_PEOPLE` script property to names separated by commas, such as `Alex, Sam`. Those names are matched in any case and written as listed, so `SAM` becomes `Sam`; any other name is written as typed. The saved file is renamed `date_provider_for` with its original extension, for example `2026-12-24_Bright Smiles Dental_Dental exam.pdf`.

## Set up in your Google account

1. Create a standalone project at [script.google.com](https://script.google.com). Copy `Code.gs`, `ReceiptAi.gs`, `ReceiptParser.gs`, and `ReceiptLedger.gs` into four script files. In **Project Settings**, enable **Show "appsscript.json" manifest file in editor**, then replace the manifest with `appsscript.json` from this repository. Set `timeZone` to your time zone, such as `America/Chicago`. If you linked a standard Google Cloud project, enable the Gmail API and Drive API there as well.
2. Under **Project Settings → Script properties**, set `RECEIPT_FOLDER_ID` to the ID after `/folders/` in your Drive URL and `RECEIPT_SHEET_ID` to the ID between `/d/` and `/edit` in your spreadsheet URL. The account running the script needs edit access to both. The script does not create a replacement spreadsheet or root folder if a destination is missing. Set `GCP_PROJECT_ID` to the ID of a Google Cloud project with billing turned on and the **Vertex AI API** enabled (in Google Cloud console, **APIs & Services → Enable APIs and services → Vertex AI API**). Gemini runs on Vertex AI in that project, billed monthly to its Cloud Billing account with no prepaid credits, and Google Cloud doesn't use your receipts to train its models. The script signs in as the Google account that runs it, which needs the **Vertex AI User** role (or Owner) on the project. Optionally set `GEMINI_MODEL` (default `gemini-3.8-flash`) or `GEMINI_LOCATION` (default `global`, or a region such as `us-central1`).
3. Run `setupReceipts` and authorize the requested Google permissions. It checks access to the configured resources and the current year's layout. If that tab exists, it adds any missing columns and removes dropdowns from its `who` column. To choose who can send receipts, add a `RECEIPT_SENDERS` script property listing the allowed From addresses, separated by commas (for example `alex@example.com, sam@example.com`). Emails from any other address are ignored. If the property isn't set, only emails from the Gmail account running the script are accepted. `setupReceipts` logs the `+hsa` address to send receipts to and the senders currently allowed. It also creates the Gmail label named in the optional `RECEIPT_LABEL` script property (default `Receipts/HSA`; use `/` for nested labels) if it's missing and adds a Gmail filter that applies that label to emails from the allowed senders to the `+hsa` address, replacing the earlier subject `hsa` filter. The importer finds receipts by address, whether or not they're in the Inbox or labeled, and labels each one with that label and `hsa-processed` once imported. Run `setupReceipts` again after changing `RECEIPT_SENDERS` to update the filter.
4. Send yourself a **synthetic** receipt first, with a name on the first line and a sample file attached. Run `processReceipts` and check the Drive file and dated tab. Then run `installReceiptTrigger` to enable processing approximately every 15 minutes. To disable it, remove the `processReceipts` trigger from the project's **Triggers** page.

## Yearly tabs

- Existing tabs must be named with the four-digit year, such as `2026`. The importer looks for one recognizable description and amount header row in the first 20 rows. It reuses matching columns in their existing order, appends rows below existing content, and adds any missing columns on the right. If it can't identify the layout unambiguously, it leaves the tab and email unmodified and reports the year in the execution log.
- For a missing year, the importer creates the tab on the first receipt as the second tab. If the sheet has a tab named `Template`, the new tab is a full copy of it, including formatting and formulas, so keep the `Template` tab free of receipt rows. Any dropdown in the copy's `who` column is removed, because `who` is plain text. Its header row must have recognizable description and cost columns. Without a `Template` tab, the importer copies only the column headings from the most recent prior populated year tab (or another populated year tab for older backfills), or uses `Date, Who, Description, Provider, Cost, Notes, Receipt link` if there are none. Existing summary formulas are not changed; check whether fixed-range formulas include newly appended rows.

## Deploy with GitHub Actions

[`.github/workflows/deploy-apps-script.yml`](.github/workflows/deploy-apps-script.yml) runs the tests and uploads `appsscript.json` and the `.gs` files with [clasp](https://github.com/google/clasp) whenever they change on `main`. You can also run it from the **Actions** tab. `.claspignore` keeps everything else out of Apps Script.

One-time setup:

1. Turn on **Google Apps Script API** at [script.google.com/home/usersettings](https://script.google.com/home/usersettings).
2. With Node.js 20 or later, run `npm install -g @google/clasp`, `clasp login`, then `clasp create --type standalone --title "HSA Receipts" --rootDir .` in this repository. `.clasp.json` is ignored by git; don't commit it. `clasp create` replaces `appsscript.json`, so restore it with `git checkout appsscript.json`.
3. Store your clasp sign-in, script ID, and time zone as repository secrets. Personal settings stay out of this public repository; the workflow writes them into `.clasp.json` and `appsscript.json` when it deploys.
   ```sh
   gh secret set CLASPRC_JSON < ~/.clasprc.json
   node -e "process.stdout.write(require('./.clasp.json').scriptId)" | gh secret set APPS_SCRIPT_ID
   gh secret set APPS_SCRIPT_TIME_ZONE --body America/Chicago
   ```
   The clasp sign-in can edit your Apps Script projects, so never commit it or print it. To revoke it, remove **clasp** from [Google Account → Third-party connections](https://myaccount.google.com/connections).
4. After the first deploy, open the project (`clasp open`) and complete steps 2–4 under **Set up in your Google account**. Set the IDs under **Script properties** rather than adding a script file in the editor; each deploy replaces the project's files with the ones in this repository, while script properties and triggers are kept.

The workflow only uploads code. If a change to `appsscript.json` adds permissions, run any function once in the editor to approve them, or scheduled runs will fail.

## Errors and privacy

- Emails without a name on the first line, with invalid typed fields, more than one file attachment, or no attachment (unless forwarded) are not imported. The execution log reports the problem; archive the rejected email and resend it corrected. If the Gemini request fails, the email is retried on the next run. Inline images are used only when the email has no regular attachment and isn't forwarded, so attach receipt photos as files.
- The Gmail message is labeled `hsa-processed` only after its ledger row is saved. Reruns reuse the Drive file and skip receipts whose Drive link is already in the **receipt link** column, so keep those links intact. Resending an already imported receipt in a new email can produce another row.
- Unless you type all four fields, the receipt file and email text are sent to Gemini on Vertex AI in your Google Cloud project. Gemini's answers are treated as data, checked like typed values, and written as text so they can't run as formulas. Keep the project, receipts folder, and ledger private, and limit who has access to the Google Cloud project. Do not commit receipts or ledger exports to this repository.

Run the local tests with `node --test test/receipts.test.cjs` (Node.js 18+). They use synthetic inputs and do not connect to Google.
