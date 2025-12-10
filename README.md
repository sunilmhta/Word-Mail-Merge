# Word Mail Merge with Attachments (VBA Extension)

A Microsoft Word Add-in (`.dotm`) that extends standard Mail Merge functionality. It allows sending emails via Outlook with **individual file attachments** (from local paths), **CC support**, and **pre-send validation**.

## Features
*   **Individual Attachments:** Attach unique files to each email using file paths defined in Excel.
*   **CC Support:** Add a static CC (e.g., manager) or a dynamic CC per row.
*   **Validation Tools:** "Pre-flight" check to verify file paths exist and email formats are valid before sending.
*   **Draft or Send:** Option to generate Drafts in Outlook or Send immediately.
*   **Native UI:** Integrated directly into the Word Ribbon under a custom tab.

## Prerequisites
*   Microsoft Word & Outlook (Windows only). 
> Note that mails won't work on new Outlook. You need to use the classic Outlook.
*   Excel file containing your data.
*   **Important:** Attachments must be on a local drive (e.g., `C:\`, `D:\`), not cloud URLs.

## Installation

1.  Download the `Sunil Mail Merger.dotm` file from this repository.
2.  Close Microsoft Word.
3.  Open File Explorer and paste the following path into the address bar (you can press Ctrl + L):
    ```text
    %appdata%\Microsoft\Word\STARTUP
    ```
4.  Copy the `.dotm` file into this folder. And you are done.
5.  [Optional] **Unblock the file:** Right-click the file > **Properties** > Check **Unblock** (at the bottom) > **Apply**.
6.  Open Word. You will see a new tab named **Sunil Mail Merger**.

## Data Preparation (Excel)

Ensure your Excel file has headers. Use **Full File Paths** for attachments.

| Name | EmailAddress | AttachmentPath | CC_Email |
| :--- | :--- | :--- | :--- |
| John Doe | john@example.com | C:\Users\Docs\Invoice_001.pdf | boss@example.com |
| Jane Smith | jane@example.com | D:\Files\Contract_Final.docx | |

*   *Note: If a row has no attachment, leave the cell empty. The email will still send.*

## Usage

1.  **Open Word** and prepare your mail merge document (write your letter).
2.  **Connect Data:** Go to **Mailings** > **Select Recipients** > **Use an Existing List** and pick your Excel file.
3.  **Insert Fields:** Use standard Word "Insert Merge Field" for names, dates, etc.
4.  **Pre-Flight Check (Optional):**
    *   Go to the **Sunil Mail Merger** tab.
    *   Click **Validate Files** to scan for missing attachment paths.
    *   Click **Validate Addresses** to check for bad email formats.
5.  **Send:**
    *   Click **Send with Attachments**.
    *   Fill in the Subject Line.
    *   Verify the Excel Header names match your file (e.g., "EmailAddress", "AttachmentPath").
    *   Click **Generate Drafts** to review or **Send Emails** to send immediately.

## Troubleshooting

*   **Outlook Security Warning:** If Outlook asks to allow a program to send email, ensure your Antivirus is up to date (which usually suppresses this) or use "Drafts" mode.
*   **Emails stuck in Outbox:** Ensure Outlook is open and "Work Offline" is disabled.
*   **Button not appearing:** Ensure the file is in the `STARTUP` folder and "Unblocked" in Properties.

## Development

To edit the source code:
*   **VBA:** `Alt + F11` in Word.
*   **Ribbon UI:** Use the [Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor) to modify the XML buttons and icons.