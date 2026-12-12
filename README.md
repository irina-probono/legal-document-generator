# Generate Word documents from Excel

[Русская версия](README.ru.md)

Create a separate `.docx` document for each row in an Excel workbook, using a Word template with placeholders. This project adapts the Python example in section 4.6 of *«Сам себе айтишник: технологичные решения для юриста»*, edition 1.0, prepared by Irina Pankova together with ОКЮР (the Association of Corporate Counsel). See the usage terms below before distributing or using this material commercially.

## Video

[Watch the video](https://youtu.be/Ex2ONiBSsrk?si=8pDQRL_s1O2NWV3V). The original video was recorded in Russian for a meeting organized by ОКЮР, the Association of Corporate Counsel.

## Google Apps Script: emails and drafts

[`google-apps-script/mail_merge.gs`](google-apps-script/mail_merge.gs) contains three functions adapted from section 4.2 of the guide: `sendEmailsWithHTMLTemplateAndPDF` sends emails with PDFs, `createDraftsWithHTMLAndPDF` creates drafts with PDFs, and `sendEmailsWithHTMLOnly` sends emails without attachments.

1. Create a Google spreadsheet. On the active sheet, put headers in the first row and data from row two onward. Columns must be in this order: A — email, B — name, C — company, D — debt amount, E — status. Header labels can be arbitrary.
2. For functions with attachments, create a Google Drive folder and set `PDF_FOLDER_ID` in the code to its ID, found after `/folders/` in its URL. Name each PDF exactly after the company value, for example `ООО Пример.pdf`. Rows are skipped if no matching PDF or multiple matching PDFs are found.
3. In the spreadsheet, choose Extensions → Apps Script, paste the code, and save the project. Customize the `SUBJECT` and the message in `buildMessage_` as needed.
4. Select and run the desired function in the editor. Google will request access to the spreadsheet and Gmail, and Drive for the attachment functions. Start with test addresses; two of the functions **send emails immediately** without a confirmation step.

After a successful send, column E is marked `Отправлено`; after creating a draft it is marked `Черновик создан`. All functions skip rows bearing either status on subsequent runs. A draft is not sent automatically; review and send it in Gmail. Rows with empty addresses are skipped; see the execution log for skip reasons. If Gmail completes an action but the status update fails, rerunning can create a duplicate: check Sent or Drafts first. Google quotas and limits apply; if an error occurs, previously processed rows keep their status. The code is adapted from the guide and has not been run in a Google account.

## VBA macros from the guide

The [`vba`](vba/) folder contains adaptations of sections 4.1, 4.3 and 4.4:

- [`word_mail_merge.bas`](vba/word_mail_merge.bas) provides three Word macros: `FastSaveAsFileName` saves separate documents beside the template, `InteractiveMailMergeToIndDocx` lets you select an Excel workbook, worksheet, output folder and record range, and `SeparateDocsToSeparateFolders` creates folders from Excel data. These require Word for Windows, a template with mail merge fields, and an Excel column named `Название_файла`; the third also requires `Название_папки`. For the first and third macros, connect the spreadsheet through Word's Mailings tab and save the template first. The interactive macro connects the selected workbook and asks for its worksheet name.
- [`word_replace_variables.bas`](vba/word_replace_variables.bas) replaces `name` and `ogrn` in Word's main document text without mail merge. Edit the placeholder/value pairs in the code. Replacement is case-insensitive, matches inside words, and changes the open document. This example works with Word on Windows and macOS.
- [`excel_file_inventory.bas`](vba/excel_file_inventory.bas) lists a selected folder's files in a new Excel worksheet, with names, paths, sizes and creation/modification dates. Subfolders are included by default; change `True` to `False` in the `ListFilesInFolder` call to exclude them. It requires Excel for Windows because it uses `Scripting.FileSystemObject`.

In Word or Excel, open the VBA editor, create a standard module, and paste in the contents of the relevant `.bas` file (direct import may depend on the system encoding for Cyrillic characters). Save the macro-enabled workbook or document as `.xlsm` or `.docm`; Word templates can use `.dotm`. Run the desired macro from the macro menu. Office settings may require macros to be enabled. Work on copies and first check results with a small dataset. The merge macros stop if an output file already exists; documents already created remain in place. These VBA adaptations have not been run in Office.

## Python requirements

- Python 3.9 or later
- An `.xlsx` workbook and a `.docx` Word template

Install dependencies in a terminal from this project directory:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

On Windows, activate the environment with `.venv\Scripts\activate` instead of `source ...`.

## Prepare the input

Put the workbook `Данные.xlsx` and template `Шаблон_с_ключами.docx` in the project directory, or specify their paths when running the script. The first worksheet must have a header row with the exact column names `Название папки` (folder name) and `Название файла` (file name). Other column headings become placeholder names. For example:

| Название папки | Название файла | Клиент | Номер договора |
| --- | --- | --- | --- |
| Клиент 1 | Договор | ООО Пример | 123 |
| Клиент 2 | Письмо | АО Образец | 456 |

Use `{Клиент}` and `{Номер договора}` in the Word template. Placeholder names are case-sensitive and must exactly match the headers. Each row generates a file such as `Результаты/Клиент 1/Договор.docx`. An optional `.docx` extension in the file-name column is accepted. Blank cells become empty text; format identifiers such as numbers with leading zeros as text in Excel. The script reads the first sheet.

## Run

```bash
python generate_documents.py
```

Or provide paths explicitly:

```bash
python generate_documents.py --excel input.xlsx --template template.docx --output output
```

Use quotes around paths containing spaces. The output folder is created as needed. Invalid filename characters are replaced with underscores. Duplicate output paths and existing files stop the program before document generation; rename the conflicting entries or choose another output directory.

## How it works and limitations

The script opens the template for each row and substitutes `{column name}` in body paragraphs and tables, including nested tables. It supports placeholders split across text runs; replacement text uses the formatting of the first run. Unknown placeholders are left unchanged. Headers, footers, text boxes, comments and other special Word structures are not processed. Replacing text in a run can affect special inline content in that run; check the resulting documents, especially complex templates. Formulas use the values saved in the workbook, so recalculate and save it in Excel first. Output is generated locally. If an error occurs during generation, documents already created remain in the output directory.

## Source and usage terms

Based on section 4.6 of *«Сам себе айтишник: технологичные решения для юриста»*, edition 1.0, prepared by Irina Pankova in collaboration with ОКЮР. The source states that the material is for personal, non-commercial use; quotation requires attribution and a source reference; commercial use, copying, adaptation or distribution requires the authors' written consent. This repository-ready adaptation does not grant additional rights. Obtain the necessary consent before publishing or distributing it.
