# Mistral for Word

A Word task-pane add-in that brings the [Mistral AI API](https://docs.mistral.ai) into your documents. It is the sibling of [`../mistral-excel`](../mistral-excel) and shares its chat panel, settings, Mistral client, build and deployment setup; only the tools differ.

## How it works

The pane is a single chat. Mistral is given tools (via [function calling](https://docs.mistral.ai/capabilities/function_calling/)) and decides on its own when to use them. Paragraphs and tables are addressed by number (1-based, in document order; table cell paragraphs count too).

| Tool | Effect | Min. WordApi |
| --- | --- | --- |
| `get_document_overview` | Size, headings outline, tables, comment / tracked-change counts, track-changes mode, selection. | 1.3 |
| `get_selection` / `read_paragraphs` / `find` | Selected text and paragraph numbers; text, style (and optionally fonts/spacing) of paragraph ranges; search with paragraph numbers. | 1.3 |
| `read_table` / `read_comments` / `get_tracked_changes` / `list_styles` | Table values, comments with replies, tracked changes, styles in use. | 1.3 / 1.4 / 1.6 / 1.5 |
| `insert_paragraphs` / `insert_text` | New paragraphs with styles (headings, lists, quotes …) or inline text, at the start/end, around a paragraph or around/replacing the selection. | 1.3 |
| `replace_text` / `edit_paragraph` / `delete_paragraphs` | Find & replace (keeps formatting), rewrite a paragraph, delete paragraphs (many → confirmation). | 1.3 |
| `insert_html` | Rich inline content that plain paragraphs cannot express. | 1.3 |
| `format_text` / `format_paragraphs` / `modify_style` | Character formatting, paragraph formatting and lists, change or create styles. | 1.3 / 1.3 / 1.5 |
| `insert_table` / `update_table` / `import_csv_as_table` | Tables: create, set cells, add/delete rows and columns, style, delete. | 1.3 |
| `insert_break` / `set_header_footer` / `insert_table_of_contents` | Page and section breaks, headers/footers with page numbers, automatic table of contents. | 1.3 / 1.3 (+1.5 for page numbers) / 1.5 |
| `add_hyperlink` / `insert_note` | Hyperlinks, footnotes and endnotes. | 1.3 / 1.5 |
| `comment` / `set_track_changes` / `review_tracked_changes` | Add, reply to, resolve, delete comments; track changes on/off; accept/reject all (confirmation). | 1.4 / 1.4 / 1.6 |
| `select_text` | Select and scroll to a paragraph range or text. | 1.3 |
| `read_attachment` / `insert_document` / `insert_image` | Read an attached `.docx` / `.txt` / `.md` / CSV; copy an attached `.docx` into the document; place an image. | 1.3 / 1.1 / 1.3 |
| `delete_ai_content` | Removes everything Mistral inserted. | 1.3 |

**Attachments:** use 📎, paste, or drag & drop images, `.docx`, `.txt`/`.md` and `.csv`/`.tsv` files into the chat. Images are also shown to Mistral (vision). Attachments live only for the current chat.

**Remove AI content:** inserted paragraphs, tables, images and HTML are wrapped in *hidden* content controls tagged `mistral-ai` (can be switched off in the settings). The Actions menu → *Remove AI content* deletes them after a confirmation. Edits inside your own paragraphs (replace text, formatting) are not tracked; use *track changes* for those (the *Proofread (tracked)* action does).

Not available: macros, charts/SmartArt, editing existing images, mail merge, access to other files. Word's Undo (Ctrl+Z / Cmd+Z) may or may not revert add-in changes depending on version and operation — rely on track changes for reviewable edits.

Examples: *"Make this paragraph more concise"*, *"Translate the selection to English"*, *"Proofread the document with tracked changes"*, *"Add a table of contents and page numbers in the footer"*, *"Turn the list below into a table"*, *"Review this contract and add comments on risky clauses"*. The **Actions** menu next to Send holds predefined requests. Settings (API key, model, temperature, base URL) are behind ⚙; **＋** starts a new chat.

The system prompt and tool definitions live in [`src/tools.ts`](src/tools.ts); Office.js helpers are in [`src/word.ts`](src/word.ts). The dev server runs on port **3002** (Excel: 3001, PowerPoint: 3000), so all add-ins can run side by side.

Calls go directly from the add-in to `https://api.mistral.ai/v1`. The API key is kept in the add-in's `localStorage` on your machine only.

## Requirements

- Node.js 20+
- Word (Microsoft 365 / 2019+ on Windows or macOS, or Word on the web) with **WordApi 1.3+**. Comments need 1.4, footnotes, fields (TOC, page numbers) and styles need 1.5, tracked changes need 1.6. Tools whose API set is missing report that to Mistral instead of failing silently.
- A Mistral API key from <https://console.mistral.ai/api-keys>

## Getting started

```bash
npm install
```

```bash
npm run certs
```

Installs and trusts a localhost HTTPS certificate (one-time; asks for your password).

```bash
npm run dev
```

Serves the add-in at `https://localhost:3002`. Then, in a second terminal, sideload it into Word desktop:

```bash
npm start
```

Open Word → **Home** tab → **Mistral** button. Paste your API key in the settings (⚙), then **Save**. Stop sideloading with `npm run stop`.

### Word on the web

With `npm run dev` running, open a document in Word on the web → **Home → Add-ins → More add-ins → My add-ins → Upload my add-in** and choose `manifest.xml`.

## Scripts

| Script | Purpose |
| --- | --- |
| `npm run dev` | Vite dev server with HTTPS on port 3002 |
| `npm run build` | Production build into `dist/` |
| `npm run typecheck` | TypeScript type-check |
| `npm run validate` | Validate `manifest.xml` |
| `npm run manifest:prod` / `npm run validate:prod` | Generate / validate `manifest.prod.xml` for the hosted add-in |
| `npm start` / `npm run stop` | Sideload / unload in Word desktop |

## Project layout

```
manifest.xml              Office add-in manifest (Home tab button → task pane)
manifest.prod.xml         Production manifest (GitHub Pages URLs, separate add-in ID)
.github/workflows/        GitHub Pages deployment
scripts/                  Production manifest generator
assets/                   Icons and the install landing page (served at the site root)
src/taskpane/             Task pane HTML, CSS, chat UI and agent loop
src/mistral.ts            Mistral client: chat, SSE streaming with tool calls, model listing
src/tools.ts              System prompt, tool definitions and tool execution
src/word.ts               Office.js helpers: reading, writing, formatting, tables, comments, track changes, AI-content tracking
src/docx.ts               Text extraction from attached .docx files (ZIP + XML, no dependencies)
src/attachments.ts        Chat attachments (images, .docx, text/Markdown, CSV/TSV)
src/settings.ts           Settings persistence
```

## Deploying

Same as the Excel add-in: every push to `main` runs [`.github/workflows/deploy.yml`](.github/workflows/deploy.yml) (typecheck, build, generate the production manifest, publish `dist/` to GitHub Pages at `https://mistral-unofficial.github.io/mistral-word/`). The site root is an install page with a **Download manifest** button. [`manifest.prod.xml`](manifest.prod.xml) is the same production manifest, checked in for admins; regenerate it with `npm run manifest:prod` (another host: `npm run manifest:prod -- https://your.host/path/`) and check it with `npm run validate:prod`. It has its own add-in ID, so the hosted and the local dev version can be installed side by side. Manifest changes (icons, ribbon) need a higher `<Version>` and a redistribution.

### Distributing to colleagues

| Option | How |
| --- | --- |
| **Microsoft 365 admin center** (recommended for teams) | Admin center → Settings → **Integrated apps** → **Upload custom apps** → upload `manifest.prod.xml` and assign users/groups. |
| **Word on the web** | Home → Add-ins → More add-ins → My add-ins → **Upload my add-in** → the downloaded manifest. |
| **Word for Mac** | Copy the manifest into `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` and restart Word. |
| **Word for Windows** | Put the manifest in a shared network folder, add it under File → Options → Trust Center → **Trusted Add-in Catalogs**, restart, then Add-ins → Shared Folder. |

> **Note:** Every user brings their own Mistral key. For an organisation-wide key, put a small backend proxy in front of the API and point **API base URL** at it.
