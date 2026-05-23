# Remove Attachment from Emails

This folder contains scripts that remove specific email attachments from an Outlook mailbox.

## Documented scripts

1. `Remove_PDF_Api.nfe.bat`
2. `Remove_PDF_Api.nfe.vbs`

## What each script does

### `Remove_PDF_Api.nfe.bat`
- Displays a short status message.
- Executes the VBScript using `cscript`.
- Entry point for scheduled tasks or manual execution.

### `Remove_PDF_Api.nfe.vbs`
- Connects to Outlook via MAPI.
- Opens mailbox: `email@mycompany.com`.
- Opens folder: `Inbox`.
- Loops through all emails in reverse order.
- Deletes attachments when file name contains:
  - `PDF`
  - `JPG`
- Saves the email item after each deletion.
- Prints an error message if the email cannot be read.

## Requirements

- Windows with Microsoft Outlook installed.
- Access to the target mailbox in the local Outlook profile.
- Script execution permissions for `.bat` and `.vbs` files.

## How to run

Use either method below from this folder:

```bat
Remove_PDF_Api.nfe.bat
```

or:

```bat
cscript //nologo Remove_PDF_Api.nfe.vbs
```

## Important notes

- This operation permanently removes matching attachments from emails.
- Test first in a non-critical mailbox or backup folder.
- Keep Outlook profile and mailbox names updated if account names change.
