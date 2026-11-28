# Local Documents

**Work with local PDF, Word, and Excel files and images directly from Claude Desktop.**

Local Documents is a Claude Desktop extension that lets Claude read documents, view images, search Word and Excel files, edit Excel workbooks, and organise files and folders on your computer.

Supports **macOS (Apple Silicon)** and **Windows (x64)**. No Python or separate document-processing software required.

## What you can do

- **Read PDFs:** Extract text, inspect document details, and render pages as images, up to 10 per request (useful for scanned pages, charts and diagrams).
- **Work with Word documents:** Read text and tables, and search document contents.
- **Read and edit Excel workbooks:** Inspect sheets, read cell ranges, search values, update cells and formulas, and add sheets.
- **View images:** Look at photos, scanned certificates, ID copies and screenshots. Phone photos are turned upright, and large images are scaled down to a readable size.
- **Organise files:** List directories, create folders, move or rename files and folders individually or in batches, and remove folders left empty.

### Example requests

Ask Claude to:

- "Which of the Word documents in this folder mention the Riverside project?"
- "Find every row in this workbook that mentions Helsinki."
- "Read the tables from these Word documents."
- "Update the prices in this Excel workbook and save a new copy."
- "Create folders for each year and move these documents into the appropriate folders, then remove the folders left empty."
- "Show me page 5 of this PDF."
- "Look at the passport photo in this applicant's folder and tell me the expiry date."

## Installation

Local Documents works with Claude Desktop on macOS (Apple Silicon) and Windows (x64).

1. Download [`LocalDocuments.mcpb`](https://github.com/okahilak/local-documents-mcp/releases/latest/download/LocalDocuments.mcpb) from [GitHub Releases](https://github.com/okahilak/local-documents-mcp/releases/latest).
2. In Claude Desktop, open **Settings → Desktop app → Extensions**.
3. Drag the downloaded `.mcpb` file into the Extensions window.
4. Review the extension details and confirm the installation.
5. Under **Allowed folders**, choose which folders Claude may access. The default is your `Documents` folder; use **Add directory** to add more.
6. Click **Save** to finish setup.

Local Documents is now ready to use. Start a new conversation and ask Claude to work with files in your selected folders. See [Example requests](#example-requests) for ideas.

**Folder access:** Local Documents can only access files inside the folders you select, including their subfolders. You can change these folders later in the extension's settings.

## Safety and file handling

**You control which folders Claude can access.** Files outside the selected folders are inaccessible to the extension.

- Excel edits are saved to a new file next to the original, named `<name> (edited).xlsx`, unless you ask for a different name. Existing files are overwritten only when explicitly requested.
- Other workbook content, including charts, pivot tables, and macros, is preserved.
- File organisation operations never overwrite or delete files. The only thing that can be removed is an empty folder (`remove_empty_folders`), together with the system files `.DS_Store`, `Thumbs.db` and `desktop.ini` inside it; a folder with anything else in it is left alone.
- Batch moves are transactional: if an operation fails, earlier changes are rolled back.

## Privacy

Local Documents processes files locally on your computer. It does not collect, store or send any data, and it makes no network connections. Document contents are passed only to Claude, as part of your conversation, when you ask Claude to read a file. How Claude handles conversation data is covered by [Anthropic's privacy policy](https://www.anthropic.com/legal/privacy).

## Supported files and limitations

- **PDF** (`.pdf`): text is read from the existing text layer; there is no OCR. Scanned pages can be viewed with `pdf_render_page`, several pages at a time.
- **Word** (`.docx`): the older `.doc` format is not supported.
- **Excel** (`.xlsx`, `.xlsm`): the older `.xls` format is not supported. Formulas are stored, not calculated; Excel recalculates them when the file is opened. Some workbooks made by other programs can't be read by the main Excel reader; these are read with a simpler built-in reader instead, which reads cell values, formulas and sheet structure (not charts or images).
- **Images** (`.jpg`, `.jpeg`, `.jfif`, `.png`, `.gif`, `.webp`, `.bmp`, `.avif`): images are shown to Claude scaled to at most 2200 pixels on the longest side (1600 by default), and only the first frame of an animated GIF is shown. HEIC (the iPhone photo format) and TIFF are not supported.
- Searching works within one Word or Excel file at a time; there is no search across files or within PDFs.

## Available tools

| Category | Tools |
|---|---|
| PDF | `pdf_info`, `pdf_read_text`, `pdf_render_page` |
| Word | `docx_info`, `docx_read_text`, `docx_read_tables`, `docx_search` |
| Excel | `xlsx_info`, `xlsx_read_range`, `xlsx_search`, `xlsx_edit` |
| Images | `image_read` |
| Files and folders | `list_directory`, `create_folder`, `rename`, `move`, `move_batch`, `remove_empty_folders` |

### Excel editing

`xlsx_edit` supports:

- Setting cell values and formulas. A date written to a cell that isn't formatted as a date gets Excel's short date format, which follows the regional settings of whoever opens the file; the cell's other formatting is kept.
- Clearing cells
- Adding worksheets
- Renaming Excel table columns (setting a table's header cell also updates the table's column name)

All edits in one call are applied together: if any edit is invalid, nothing is written.

## Troubleshooting

- **Claude doesn't seem to use the extension.** Check that Local Documents is installed and enabled under **Settings → Desktop app → Extensions**, then start a new conversation.
- **"Access denied: … resolves outside the allowed directories."** The file or folder isn't inside one of your allowed folders. Add its folder under **Allowed folders** in the extension's settings. Shortcuts and symbolic links that point outside the allowed folders are also blocked.
- **"Permission denied" on macOS.** macOS may be blocking Claude from folders such as Documents, Desktop or Downloads. Allow access in **System Settings → Privacy & Security → Files and Folders** (or **Full Disk Access**) for Claude.
- **A PDF returns little or no text.** The PDF is probably scanned and has no text layer. Ask Claude to view the pages as images instead.
- **"Unsupported file type".** Only `.pdf`, `.docx`, `.xlsx`, `.xlsm` and the image types listed above can be read. Save older `.doc` and `.xls` files in the newer format first, and HEIC photos as JPEG.
- **"File is too large".** Files over 512 MB (images over 100 MB) are not opened.
- **"Cannot save over … it is open in Excel".** On Windows, a workbook that is open in Excel cannot be replaced. Close it in Excel and try again, or let Claude save the changes as a new file (the default). On macOS the save works, but close the workbook in Excel without saving and reopen it, or Excel may overwrite the changes.
- **An Excel edit was refused.** Edits are checked before anything is written. If one edit in a request is invalid (for example, a cell inside an array formula or data table), nothing is saved and the error explains why.

- **"Connection closed" or the extension stops responding.** Try again; Claude Desktop restarts the extension. If it keeps happening, the extension's log shows what happened (whether the connection was closed, the extension was stopped, or it stopped during a tool call). The log is `mcp-server-Local Documents.log` in `~/Library/Logs/Claude/` on macOS or `%APPDATA%\Claude\logs\` on Windows. It lists tool names, timings, memory use and error messages, which can include file names, but no document contents.

Still stuck? [Open an issue](https://github.com/okahilak/local-documents-mcp/issues) with the error message and your operating system.

## Build from source

If you prefer to build the extension yourself, you need Node.js 22.13 or later. The build downloads platform-specific binaries, so it needs network access, and produces a single bundle that works on both macOS and Windows.

```bash
npm install
npm test
npm run build
```

The build produces `LocalDocuments.mcpb`, which you can install using the same steps as above, starting from step 2.

## Security

To report a vulnerability, see [SECURITY.md](SECURITY.md).

## License

MIT
