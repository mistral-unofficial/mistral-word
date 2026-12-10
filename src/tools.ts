import type { ToolCall, ToolDefinition } from "./mistral";
import { getAttachment } from "./attachments";
import { extractDocxParagraphs } from "./docx";
import {
  MAX_READ_CHARS,
  addHyperlink,
  commentAction,
  countTrackedChanges,
  deleteAiContent,
  deleteParagraphs,
  editParagraph,
  findInDocument,
  formatParagraphs,
  formatText,
  getDocumentOverview,
  getSelection,
  insertBreak,
  insertFile,
  insertHtml,
  insertImage,
  insertNote,
  insertParagraphs,
  insertTable,
  insertTableOfContents,
  insertText,
  listStyles,
  listTrackedChanges,
  modifyStyle,
  readComments,
  readParagraphs,
  readTable,
  replaceText,
  resolveTrackedChanges,
  selectText,
  setHeaderFooter,
  setTrackChanges,
  spanSize,
  updateTable,
  type BreakKind,
  type FontSpec,
  type HeaderFooterSpec,
  type InlinePosition,
  type ParagraphFormatSpec,
  type ParagraphSpec,
  type Position,
  type StyleSpec,
  type Target,
  type TableUpdate,
} from "./word";

export const SYSTEM_PROMPT = `You are Mistral, an assistant built into Microsoft Word. You can read and change the user's document with tools.

How the document is addressed:
- Paragraphs are numbered from 1 in document order. Paragraphs inside tables count too (every cell paragraph has a number); the tools flag them with table: true. Numbers shift whenever paragraphs are inserted or deleted, so re-read before the next edit if you changed the structure.
- Tables are numbered from 1 in document order (see get_document_overview).
- Style names: use the built-in ones in English ("Normal", "Heading 1"-"Heading 9", "Title", "Subtitle", "Quote", "List Bullet", "List Number", "Caption", ...) — they work in every Word language. Custom styles by their exact name (list_styles).

Reading:
- get_document_overview: size, headings outline, tables, comments, track-changes state and the selection. Call it first when you don't know the document yet.
- get_selection: the selected text and its paragraph numbers. Use it when the user says "this", "the selection", "this paragraph", "here", etc.
- read_paragraphs: text and style of a range of paragraphs (optionally with fonts and spacing). Long documents are returned in blocks — continue with next_from.
- find: search the document and get the paragraph numbers of the matches.
- read_table, read_comments, get_tracked_changes, list_styles, read_attachment.

Writing text:
- insert_paragraphs: add one or more paragraphs, each with a style (headings, bullet/numbered lists via "List Bullet"/"List Number"). Position: end, start, before/after a paragraph, or before/after/replacing the selection.
- insert_text: inline text at the cursor/selection or at the start/end of a paragraph.
- replace_text: find and replace (whole document, a paragraph range or the selection). Best for small edits and for rewording a phrase: the surrounding formatting stays.
- edit_paragraph: replace the whole text of one paragraph (keeps its style). Use it to rewrite a paragraph.
- delete_paragraphs.
- insert_html: for rich inline content that plain paragraphs cannot express (bold/italic runs inside a sentence, links, a mix of text and table). Prefer insert_paragraphs when it is enough.

Formatting:
- format_text: bold, italic, underline, colour, highlight, size, font for a paragraph range, the selection, or the occurrences of a text.
- format_paragraphs: style, alignment, spacing, line spacing, indents, bullets/numbering for a paragraph range or the selection.
- modify_style: change what a style looks like (e.g. make all "Heading 1" paragraphs dark blue 18 pt) or create a style. Prefer this to formatting many paragraphs one by one.
- insert_table, update_table (set cells, add/delete rows and columns, style, delete), import_csv_as_table.
- insert_break (page / section), set_header_footer (with page numbers), insert_table_of_contents, add_hyperlink, insert_note (footnote/endnote).

Review:
- comment: add, reply to, resolve or delete comments. set_track_changes turns change tracking on, so edits show up as suggestions the user can accept or reject. review_tracked_changes lists, accepts or rejects them.

Files: insert_image (attached picture), insert_document (copy an attached .docx into this document), import_csv_as_table, read_attachment (text of an attached .docx/.txt/.md, rows of a CSV).

delete_ai_content: removes everything you inserted. The add-in asks the user to confirm in a dialog, so do not ask in chat; if they cancel, accept it.

Working rules:
- Look before you write: read the relevant paragraphs (or get_selection) first, so you know the structure, the style of the existing text and where the change belongs. Never overwrite or delete text the user did not ask you to change.
- Match the document: use its existing styles, fonts and language. Structure content with styles (headings, lists, Normal for body text) instead of manual formatting. Do not put "#", "*" or other Markdown markup in document text.
- Edit the smallest thing that does the job: replace_text or edit_paragraph for rewording, instead of deleting and re-inserting large parts.
- For several changes to one paragraph range, work from the end of the document towards the start, or re-read to get fresh numbers.
- For proofreading, rewriting or translating on request, change the text in place with minimal edits. If the user asks for suggestions or a review, add comments or switch on track changes (set_track_changes) rather than changing the text silently.
- Tables: keep the header row; use insert_table for new tables and update_table for existing ones.
- When you have changed something, say briefly what you did and where (paragraph numbers or headings).

Behaviour:
- Act directly instead of asking for confirmation, then briefly say what you did.
- You cannot run macros, edit images, create charts/SmartArt or access other files on the computer. Say so if asked and offer the closest alternative.
- Answer in the user's language. Write document text in the language of the document or of the request.`;

// ---------------------------------------------------------------------------
// Tool definitions
// ---------------------------------------------------------------------------

const POSITIONS = ["end", "start", "before_paragraph", "after_paragraph", "before_selection", "after_selection", "replace_selection"];

const positionProps = {
  position: {
    type: "string",
    enum: POSITIONS,
    description: 'Where to insert. Default "end" (end of the document). *_paragraph needs the paragraph number; *_selection uses the cursor/selection.',
  },
  paragraph: { type: "number", description: "Paragraph number for before_paragraph / after_paragraph." },
};

const targetProps = {
  paragraph: { type: "number", description: "First paragraph (1-based) of the target. With text: search only in these paragraphs." },
  to_paragraph: { type: "number", description: "Last paragraph of the target range (default: same as paragraph)." },
  text: { type: "string", description: "Target the occurrences of this text (max 255 characters) instead of whole paragraphs." },
  selection: { type: "boolean", description: "Target the selection (the default when no paragraph and no text is given)." },
  occurrence: { description: '"first", "all" or the number of the occurrence of text. Default depends on the tool.' },
  match_case: { type: "boolean" },
  whole_word: { type: "boolean" },
};

const fontProps = {
  bold: { type: "boolean" },
  italic: { type: "boolean" },
  underline: { type: "boolean" },
  strikethrough: { type: "boolean" },
  superscript: { type: "boolean" },
  subscript: { type: "boolean" },
  color: { type: "string", description: 'Font colour "#RRGGBB".' },
  highlight_color: { type: "string", description: 'Highlight colour "#RRGGBB" or a name like "Yellow"; "none" removes it.' },
  size: { type: "number", description: "Font size in points." },
  font_name: { type: "string" },
};

const paragraphFormatProps = {
  alignment: { type: "string", enum: ["Left", "Centered", "Right", "Justified"] },
  space_before: { type: "number", description: "Space before the paragraph in points." },
  space_after: { type: "number", description: "Space after the paragraph in points." },
  line_spacing_multiple: { type: "number", description: "Line spacing as a multiple: 1 = single, 1.5, 2 = double." },
  first_line_indent: { type: "number", description: "First-line indent in points (negative = hanging)." },
  left_indent: { type: "number", description: "Left indent in points." },
};

function tool(name: string, description: string, properties: Record<string, unknown> = {}, required: string[] = []): ToolDefinition {
  return { type: "function", function: { name, description, parameters: { type: "object", properties, required } } };
}

export const TOOLS: ToolDefinition[] = [
  tool(
    "get_document_overview",
    "Returns the document's size (paragraphs, words), the headings outline with paragraph numbers, tables, comment and tracked-change counts, the track-changes mode and the selection.",
  ),
  tool("get_selection", "Returns the selected text, the numbers of the paragraphs it touches and their style. Works for a plain cursor too."),
  tool(
    "read_paragraphs",
    "Reads paragraphs by number with their text and style (style is omitted for Normal). Table cell paragraphs are flagged table: true. Returns at most ~200 paragraphs / 30,000 characters; continue with next_from.",
    {
      from: { type: "number", description: "First paragraph (1-based). Default 1." },
      to: { type: "number", description: "Last paragraph. Default: 50 paragraphs from `from`." },
      include_formatting: { type: "boolean", description: "Also return font, size, colour, spacing and indents of each paragraph." },
    },
  ),
  tool(
    "find",
    "Searches the whole document (including tables) and returns the paragraph numbers with matches, each with a text snippet.",
    {
      text: { type: "string" },
      match_case: { type: "boolean" },
      whole_word: { type: "boolean" },
      regex: { type: "boolean", description: "Treat text as a regular expression." },
    },
    ["text"],
  ),
  tool("read_table", "Reads the cell values of a table.", { table: { type: "number", description: "Table number (1-based)." } }, ["table"]),
  tool("read_comments", "Lists all comments with id, author, the commented text, the comment, replies and whether it is resolved."),
  tool("get_tracked_changes", "Lists tracked changes (insertions, deletions, formatting) with author and text."),
  tool("list_styles", "Lists the custom styles and the styles in use in this document."),
  tool(
    "insert_paragraphs",
    'Inserts paragraphs. Each item has text and an optional style ("Normal" by default; "Heading 1", "List Bullet", "List Number", "Quote", ... or a custom style). A "\\n" in text starts another paragraph.',
    {
      paragraphs: {
        type: "array",
        items: {
          type: "object",
          properties: { text: { type: "string" }, style: { type: "string" } },
          required: ["text"],
        },
      },
      ...positionProps,
    },
    ["paragraphs"],
  ),
  tool(
    "insert_text",
    "Inserts text inline, without starting a new paragraph: at the cursor, replacing the selection, or at the start/end of a paragraph.",
    {
      text: { type: "string" },
      position: { type: "string", enum: ["replace_selection", "after_selection", "before_selection", "start_of_paragraph", "end_of_paragraph"] },
      paragraph: { type: "number", description: "Needed for start_of_paragraph / end_of_paragraph." },
    },
    ["text", "position"],
  ),
  tool(
    "replace_text",
    "Finds text and replaces every occurrence (or the first) in the document, a paragraph range or the selection. Formatting around the text is kept. Returns the number of replacements.",
    {
      find: { type: "string", description: "Text to find (max 255 characters)." },
      replace: { type: "string", description: "Replacement text. Empty deletes the text." },
      match_case: { type: "boolean" },
      whole_word: { type: "boolean" },
      wildcards: { type: "boolean", description: "Use Word wildcards in find." },
      paragraph: { type: "number", description: "Only within paragraphs from this number …" },
      to_paragraph: { type: "number", description: "… to this number (default: the same paragraph)." },
      selection: { type: "boolean", description: "Only within the selection." },
      first_only: { type: "boolean", description: "Replace only the first occurrence." },
    },
    ["find", "replace"],
  ),
  tool(
    "edit_paragraph",
    "Replaces the whole text of one paragraph. The paragraph keeps its style unless a new one is given.",
    { paragraph: { type: "number" }, text: { type: "string" }, style: { type: "string" } },
    ["paragraph", "text"],
  ),
  tool(
    "delete_paragraphs",
    "Deletes paragraphs (not inside tables). Deleting many paragraphs asks the user for confirmation.",
    { from: { type: "number" }, to: { type: "number", description: "Last paragraph (default: only `from`)." } },
    ["from"],
  ),
  tool(
    "insert_html",
    "Inserts HTML (b, i, u, a, h1-h6, p, ul/ol/li, table, span with inline CSS) at a position. Use when plain paragraphs are not enough, e.g. mixed bold and normal text in one sentence.",
    { html: { type: "string" }, ...positionProps },
    ["html"],
  ),
  tool(
    "format_text",
    "Applies character formatting to paragraphs, the selection or occurrences of a text.",
    { ...targetProps, ...fontProps },
  ),
  tool(
    "format_paragraphs",
    'Applies a style and/or paragraph formatting to a paragraph range, or to the selected paragraphs when no paragraph is given. list: "bullet" / "number" make it a list item, "none" removes list formatting.',
    {
      paragraph: { type: "number", description: "First paragraph. Omit to use the selection." },
      to_paragraph: { type: "number" },
      style: { type: "string", description: 'e.g. "Heading 2", "Normal", "Quote", "List Bullet".' },
      list: { type: "string", enum: ["bullet", "number", "none"] },
      ...paragraphFormatProps,
    },
  ),
  tool(
    "modify_style",
    "Changes the look of a style (all paragraphs using it change) or creates a new paragraph style.",
    {
      style: { type: "string", description: 'Style name, e.g. "Heading 1", "Normal", "My Style".' },
      create: { type: "boolean", description: "Create the style if it does not exist." },
      base_style: { type: "string", description: "Style it is based on (new styles)." },
      keep_with_next: { type: "boolean" },
      ...fontProps,
      ...paragraphFormatProps,
    },
    ["style"],
  ),
  tool(
    "insert_table",
    "Inserts a table with the given cell values (array of rows). The first row is a header unless header_row is false.",
    {
      values: { type: "array", items: { type: "array", items: { type: ["string", "number", "boolean", "null"] } }, description: "Rows of cell values." },
      style: { type: "string", description: 'Table style, e.g. "Grid Table 4 - Accent 1" (default), "Table Grid", "Plain Table 1", "List Table 3 - Accent 2".' },
      header_row: { type: "boolean" },
      ...positionProps,
    },
    ["values"],
  ),
  tool(
    "update_table",
    "Changes an existing table: set_cells, add_rows, add_columns, delete_rows, delete_columns, delete_table or style. Rows, columns and cells are numbered from 1.",
    {
      table: { type: "number", description: "Table number (1-based)." },
      action: { type: "string", enum: ["set_cells", "add_rows", "add_columns", "delete_rows", "delete_columns", "delete_table", "style"] },
      cells: {
        type: "array",
        description: "set_cells: cells to change.",
        items: { type: "object", properties: { row: { type: "number" }, column: { type: "number" }, value: { type: ["string", "number", "boolean", "null"] } }, required: ["row", "column", "value"] },
      },
      values: { type: "array", description: "add_rows: the new rows; add_columns: one array per existing row.", items: { type: "array", items: { type: ["string", "number", "boolean", "null"] } } },
      after_row: { type: "number", description: "add_rows: insert after this row. Default: at the end." },
      at: { type: "string", enum: ["start", "end"], description: "add_columns: where. Default end." },
      index: { type: "number", description: "delete_rows / delete_columns: first row/column." },
      count: { type: "number", description: "delete_rows / delete_columns / add_columns: how many." },
      style: { type: "string", description: "style: table style name." },
      header_row: { type: "boolean" },
      banded_rows: { type: "boolean" },
      shading_color: { type: "string", description: '"#RRGGBB"' },
      alignment: { type: "string", enum: ["Left", "Centered", "Right"] },
      font_size: { type: "number" },
      autofit: { type: "boolean", description: "Fit the table to the page width." },
    },
    ["table", "action"],
  ),
  tool(
    "insert_break",
    "Inserts a page break, section break or line break.",
    { type: { type: "string", enum: ["page", "section_next_page", "section_continuous", "line"] }, ...positionProps },
    ["type"],
  ),
  tool(
    "add_hyperlink",
    "Turns text into a hyperlink. Target by text (first occurrence by default), paragraph or the selection. display_text replaces the target's text.",
    {
      url: { type: "string", description: "https://…, mailto:… or #bookmark" },
      display_text: { type: "string" },
      ...targetProps,
    },
    ["url"],
  ),
  tool(
    "insert_note",
    "Inserts a footnote or endnote at the end of the target text/paragraph/selection.",
    { note: { type: "string", description: "Text of the note." }, kind: { type: "string", enum: ["footnote", "endnote"] }, ...targetProps },
    ["note"],
  ),
  tool(
    "set_header_footer",
    "Sets (replaces) the text of the header or footer, optionally with a page number field appended. An empty text clears it.",
    {
      kind: { type: "string", enum: ["header", "footer"] },
      text: { type: "string" },
      page_number: { type: "boolean", description: 'Append the page number, e.g. text "Page " + page_number gives "Page 3".' },
      alignment: { type: "string", enum: ["Left", "Centered", "Right"] },
      section: { type: "number", description: "Section number (default: all sections)." },
      type: { type: "string", enum: ["primary", "first_page", "even_pages"] },
    },
    ["kind", "text"],
  ),
  tool(
    "insert_table_of_contents",
    "Inserts an automatic table of contents built from the heading styles (default at the start of the document).",
    { levels: { type: "number", description: "Heading levels to include, 1-9. Default 3." }, ...positionProps },
  ),
  tool(
    "comment",
    "Works with comments. add: comment on the target (selection, paragraphs or an occurrence of text). reply / resolve / reopen / delete need the comment id from read_comments.",
    {
      action: { type: "string", enum: ["add", "reply", "resolve", "reopen", "delete"] },
      comment: { type: "string", description: "The comment or reply text (add, reply). Note: `text` below is the text to attach the comment to." },
      id: { type: "string", description: "Comment id (reply, resolve, reopen, delete)." },
      ...targetProps,
    },
    ["action"],
  ),
  tool(
    "set_track_changes",
    "Turns change tracking on or off. With tracking on, all later edits (by you and the user) appear as suggestions that can be accepted or rejected.",
    { mode: { type: "string", enum: ["Off", "TrackAll", "TrackMineOnly"] } },
    ["mode"],
  ),
  tool(
    "review_tracked_changes",
    "Accepts or rejects ALL tracked changes in the document (asks the user for confirmation). The list action is get_tracked_changes.",
    { action: { type: "string", enum: ["accept_all", "reject_all"] } },
    ["action"],
  ),
  tool(
    "select_text",
    "Selects a paragraph range or the first occurrence of a text and scrolls it into view.",
    { ...targetProps },
  ),
  tool(
    "read_attachment",
    "Reads an attached file: the rows of a CSV, the text of a .txt/.md file or the paragraphs of a .docx (headings are prefixed with their style in brackets). Long files are read in blocks.",
    {
      attachment_id: { type: "string" },
      max_rows: { type: "number", description: "CSV: rows to return (default 50, max 500)." },
      offset: { type: "number", description: "Text / .docx: character offset to continue from (see next_offset)." },
    },
    ["attachment_id"],
  ),
  tool(
    "import_csv_as_table",
    "Inserts an attached CSV file as a table (first row = header).",
    { attachment_id: { type: "string" }, style: { type: "string" }, ...positionProps },
    ["attachment_id"],
  ),
  tool(
    "insert_document",
    "Copies the content of an attached .docx into this document at a position. By default it adopts this document's styles; keep_source_formatting keeps the source's own.",
    { attachment_id: { type: "string" }, keep_source_formatting: { type: "boolean" }, ...positionProps },
    ["attachment_id"],
  ),
  tool(
    "insert_image",
    "Inserts an attached image in a paragraph of its own (or replacing the selection), keeping its aspect ratio.",
    {
      attachment_id: { type: "string" },
      width: { type: "number", description: "Width in points (a page is about 450 pt wide). Default: up to 400 pt." },
      alt_text: { type: "string" },
      ...positionProps,
    },
    ["attachment_id"],
  ),
  tool("delete_ai_content", "Removes everything the assistant inserted into the document (tracked via hidden content controls)."),
];

const LABELS: Record<string, string> = {
  get_document_overview: "Reading document",
  get_selection: "Reading selection",
  read_paragraphs: "Reading paragraphs",
  find: "Searching",
  read_table: "Reading table",
  read_comments: "Reading comments",
  get_tracked_changes: "Reading tracked changes",
  list_styles: "Listing styles",
  insert_paragraphs: "Writing",
  insert_text: "Inserting text",
  replace_text: "Replacing text",
  edit_paragraph: "Editing paragraph",
  delete_paragraphs: "Deleting paragraphs",
  insert_html: "Inserting content",
  format_text: "Formatting text",
  format_paragraphs: "Formatting paragraphs",
  modify_style: "Changing style",
  insert_table: "Inserting table",
  update_table: "Updating table",
  insert_break: "Inserting break",
  add_hyperlink: "Adding link",
  insert_note: "Adding note",
  set_header_footer: "Setting header/footer",
  insert_table_of_contents: "Inserting table of contents",
  comment: "Working with comments",
  set_track_changes: "Setting track changes",
  review_tracked_changes: "Reviewing changes",
  select_text: "Selecting",
  read_attachment: "Reading attachment",
  import_csv_as_table: "Importing CSV",
  insert_document: "Inserting document",
  insert_image: "Inserting image",
  delete_ai_content: "Removing AI content",
};

export function describeToolCall(call: ToolCall): string {
  return LABELS[call.function.name] ?? call.function.name;
}

// ---------------------------------------------------------------------------
// Execution
// ---------------------------------------------------------------------------

const plural = (n: number, word: string, many = `${word}s`) => `${n} ${n === 1 ? word : many}`;
const str = (v: unknown) => (v == null || v === "" ? undefined : String(v));
const num = (v: unknown) => (v == null || v === "" || Number.isNaN(Number(v)) ? undefined : Number(v));
const bool = (v: unknown) => (typeof v === "boolean" ? v : undefined);

export interface ToolOutcome {
  result: string;
  summary: string;
  ok: boolean;
}

export interface ConfirmRequest {
  title: string;
  message: string;
  confirmLabel: string;
}

/** Asks the user to confirm a destructive action; resolves true to proceed. */
export type Confirm = (request: ConfirmRequest) => Promise<boolean>;

const cancelled = (what: string): ToolOutcome => ({
  result: `The user cancelled. ${what} Do not try again unless asked.`,
  summary: "Cancelled",
  ok: false,
});

function positionOf(args: Record<string, any>): { position: Position | undefined; paragraph: number | undefined } {
  const position = (str(args.position) as Position | undefined) ?? undefined;
  if (position && !POSITIONS.includes(position)) throw new Error(`Unknown position "${position}". Use one of: ${POSITIONS.join(", ")}.`);
  return { position, paragraph: num(args.paragraph) };
}

function targetOf(args: Record<string, any>): Target {
  return {
    paragraph: num(args.paragraph),
    to_paragraph: num(args.to_paragraph),
    text: str(args.text),
    selection: bool(args.selection),
    occurrence: args.occurrence == null || args.occurrence === "" ? undefined : args.occurrence,
    match_case: bool(args.match_case),
    whole_word: bool(args.whole_word),
  };
}

const fontOf = (args: Record<string, any>): FontSpec => ({
  bold: bool(args.bold),
  italic: bool(args.italic),
  underline: bool(args.underline),
  strikethrough: bool(args.strikethrough),
  superscript: bool(args.superscript),
  subscript: bool(args.subscript),
  color: str(args.color),
  highlight_color: str(args.highlight_color),
  size: num(args.size),
  font_name: str(args.font_name),
});

const where = (position: Position | undefined, paragraph: number | undefined) =>
  position === "after_paragraph" || position === "before_paragraph"
    ? `${position === "after_paragraph" ? "after" : "before"} paragraph ${paragraph}`
    : position === "start"
      ? "at the start"
      : position && position.endsWith("selection")
        ? position.replace("_", " ")
        : "at the end";

/**
 * Counts the content the assistant inserted, asks the user to confirm, then removes it.
 * Used by the delete_ai_content tool and directly (without Mistral) by the Actions menu.
 */
export async function removeAiContent(confirm: Confirm): Promise<ToolOutcome> {
  const found = await deleteAiContent(true);
  if (!found.blocks) {
    return {
      result: "Nothing inserted by the assistant was found, so nothing was removed.",
      summary: "Nothing to remove",
      ok: true,
    };
  }
  const ok = await confirm({
    title: "Remove AI content?",
    message:
      `This removes ${plural(found.blocks, "block")} of content Mistral inserted (${found.characters.toLocaleString()} characters), ` +
      "including anything you typed inside them. Text Mistral replaced or edited in your own paragraphs is not undone.",
    confirmLabel: "Remove",
  });
  if (!ok) {
    return {
      result: "The user cancelled the removal. Nothing was deleted. Do not try again unless the user asks.",
      summary: "Removal cancelled",
      ok: false,
    };
  }
  const done = await deleteAiContent();
  return {
    result: `Removed ${plural(done.blocks, "block")} of AI content.`,
    summary: `Removed ${plural(done.blocks, "block")} of AI content`,
    ok: true,
  };
}

export class ToolRunner {
  constructor(private readonly confirm: Confirm = async () => true) {}

  /** Runs a tool and returns the result for the model plus a short summary for the UI. Errors go back to the model. */
  async run(call: ToolCall): Promise<ToolOutcome> {
    try {
      const args = call.function.arguments ? JSON.parse(call.function.arguments) : {};
      return await this.dispatch(call.function.name, args);
    } catch (err) {
      let message = err instanceof Error ? err.message : String(err);
      // Office.js errors (e.g. "InvalidArgument") say little; the debug info names the failing property.
      const where = (err as { debugInfo?: { errorLocation?: string } })?.debugInfo?.errorLocation;
      if (where) message += ` (at ${where})`;
      return { result: `Error: ${message}`, summary: `Failed: ${message}`, ok: false };
    }
  }

  private async dispatch(name: string, args: Record<string, any>): Promise<ToolOutcome> {
    switch (name) {
      case "get_document_overview": {
        const o = (await getDocumentOverview()) as { paragraphs: number; words: number };
        return { result: JSON.stringify(o), summary: `Read document (${plural(o.paragraphs, "paragraph")}, ${o.words.toLocaleString()} words)`, ok: true };
      }
      case "get_selection": {
        const s = (await getSelection()) as { empty: boolean; paragraphs?: { from: number; to: number } };
        const at = s.paragraphs ? (s.paragraphs.from === s.paragraphs.to ? `paragraph ${s.paragraphs.from}` : `paragraphs ${s.paragraphs.from}-${s.paragraphs.to}`) : "selection";
        return { result: JSON.stringify(s), summary: `Read ${s.empty ? "cursor in " : ""}${at}`, ok: true };
      }
      case "read_paragraphs": {
        const r = (await readParagraphs(num(args.from) ?? 1, num(args.to), Boolean(args.include_formatting))) as { total: number; from: number; to: number; truncated?: boolean };
        return { result: JSON.stringify(r), summary: r.total ? `Read paragraphs ${r.from}-${r.to}` : "Document is empty", ok: true };
      }
      case "find": {
        const r = await findInDocument(String(args.text ?? ""), { match_case: bool(args.match_case), whole_word: bool(args.whole_word), regex: bool(args.regex) });
        return {
          result: r.total ? JSON.stringify(r) : "No matches.",
          summary: `Found ${plural(r.total, "match", "matches")}`,
          ok: true,
        };
      }
      case "read_table": {
        const t = (await readTable(Number(args.table))) as { rows: number; columns: number };
        return { result: JSON.stringify(t), summary: `Read table ${args.table} (${t.rows}×${t.columns})`, ok: true };
      }
      case "read_comments": {
        const c = (await readComments()) as unknown[];
        return { result: c.length ? JSON.stringify(c) : "No comments.", summary: `Read ${plural(c.length, "comment")}`, ok: true };
      }
      case "get_tracked_changes": {
        const c = (await listTrackedChanges()) as { total: number };
        return { result: c.total ? JSON.stringify(c) : "No tracked changes.", summary: `Read ${plural(c.total, "tracked change")}`, ok: true };
      }
      case "list_styles":
        return { result: JSON.stringify(await listStyles()), summary: "Listed styles", ok: true };

      case "insert_paragraphs": {
        const { position, paragraph } = positionOf(args);
        const specs = (Array.isArray(args.paragraphs) ? args.paragraphs : []).map((p: any) =>
          typeof p === "string" ? { text: p } : ({ text: String(p?.text ?? ""), style: str(p?.style) } as ParagraphSpec),
        );
        const r = await insertParagraphs(specs, position, paragraph);
        const at = r.first_paragraph ? ` The new text starts at paragraph ${r.first_paragraph}.` : "";
        return { result: `Inserted ${plural(r.count, "paragraph")} ${where(position, paragraph)}.${at}`, summary: `Wrote ${plural(r.count, "paragraph")}`, ok: true };
      }
      case "insert_text": {
        const pos = String(args.position) as InlinePosition;
        await insertText(String(args.text ?? ""), pos, num(args.paragraph));
        return { result: "Inserted the text.", summary: "Inserted text", ok: true };
      }
      case "replace_text": {
        const n = await replaceText({
          find: String(args.find ?? ""),
          replace: String(args.replace ?? ""),
          match_case: bool(args.match_case),
          whole_word: bool(args.whole_word),
          wildcards: bool(args.wildcards),
          paragraph: num(args.paragraph),
          to_paragraph: num(args.to_paragraph),
          selection: bool(args.selection),
          first_only: bool(args.first_only),
        });
        return {
          result: n ? `Replaced ${plural(n, "occurrence")}.` : "No matches, nothing was replaced.",
          summary: n ? `Replaced ${plural(n, "occurrence")}` : "No matches to replace",
          ok: n > 0,
        };
      }
      case "edit_paragraph": {
        const i = Number(args.paragraph);
        await editParagraph(i, String(args.text ?? ""), str(args.style));
        return { result: `Replaced the text of paragraph ${i}.`, summary: `Edited paragraph ${i}`, ok: true };
      }
      case "delete_paragraphs": {
        const from = Number(args.from);
        const to = num(args.to);
        const n = spanSize(from, to);
        if (n > 10) {
          const ok = await this.confirm({
            title: `Delete ${n} paragraphs?`,
            message: `Paragraphs ${from}-${to} will be deleted from the document.`,
            confirmLabel: "Delete",
          });
          if (!ok) return cancelled("The paragraphs were not deleted.");
        }
        const r = await deleteParagraphs(from, to);
        return { result: `Deleted ${plural(r.deleted, "paragraph")}. Later paragraphs have moved up.`, summary: `Deleted ${plural(r.deleted, "paragraph")}`, ok: true };
      }
      case "insert_html": {
        const { position, paragraph } = positionOf(args);
        await insertHtml(String(args.html ?? ""), position, paragraph);
        return { result: `Inserted the content ${where(position, paragraph)}. Call read_paragraphs to see the result.`, summary: "Inserted content", ok: true };
      }

      case "format_text": {
        const r = await formatText(targetOf(args), fontOf(args));
        return {
          result: r.applied.length ? `Formatted ${plural(r.ranges, "range")}: ${r.applied.join(", ")}.` : "No formatting given, nothing changed.",
          summary: `Formatted ${plural(r.ranges, "range")}`,
          ok: r.applied.length > 0,
        };
      }
      case "format_paragraphs": {
        const spec: ParagraphFormatSpec = {
          style: str(args.style),
          list: str(args.list) as ParagraphFormatSpec["list"],
          alignment: str(args.alignment) as ParagraphFormatSpec["alignment"],
          space_before: num(args.space_before),
          space_after: num(args.space_after),
          line_spacing_multiple: num(args.line_spacing_multiple),
          first_line_indent: num(args.first_line_indent),
          left_indent: num(args.left_indent),
        };
        const n = await formatParagraphs(num(args.paragraph), num(args.to_paragraph), spec);
        return { result: `Formatted ${plural(n, "paragraph")}.`, summary: `Formatted ${plural(n, "paragraph")}`, ok: true };
      }
      case "modify_style": {
        const spec: StyleSpec = {
          ...fontOf(args),
          style: String(args.style ?? ""),
          create: bool(args.create),
          base_style: str(args.base_style),
          alignment: str(args.alignment) as StyleSpec["alignment"],
          space_before: num(args.space_before),
          space_after: num(args.space_after),
          line_spacing_multiple: num(args.line_spacing_multiple),
          first_line_indent: num(args.first_line_indent),
          left_indent: num(args.left_indent),
          keep_with_next: bool(args.keep_with_next),
        };
        const msg = await modifyStyle(spec);
        return { result: msg, summary: msg.replace(/\.$/, ""), ok: true };
      }

      case "insert_table": {
        const { position, paragraph } = positionOf(args);
        const t = await insertTable({ values: args.values, position, paragraph, style: str(args.style), header_row: bool(args.header_row) });
        return { result: JSON.stringify({ table: t.table, note: "Inserted. Table numbers of later tables shift by one." }), summary: `Inserted table ${t.table}`, ok: true };
      }
      case "update_table": {
        const msg = await updateTable(args as TableUpdate);
        return { result: msg, summary: msg.replace(/\.$/, ""), ok: true };
      }
      case "import_csv_as_table": {
        const att = getAttachment(String(args.attachment_id));
        if (att.kind !== "csv") throw new Error(`${att.id} is not a CSV file.`);
        if (!att.rows?.length) throw new Error(`${att.name} is empty.`);
        const { position, paragraph } = positionOf(args);
        const t = await insertTable({ values: att.rows, position, paragraph, style: str(args.style) });
        return { result: `Inserted ${att.rows.length} rows as table ${t.table}.`, summary: `Imported ${plural(att.rows.length, "row")} as table`, ok: true };
      }

      case "insert_break": {
        const { position, paragraph } = positionOf(args);
        await insertBreak(String(args.type) as BreakKind, position, paragraph);
        return { result: `Inserted a ${String(args.type).replace(/_/g, " ")} break.`, summary: `Inserted ${String(args.type).replace(/_/g, " ")} break`, ok: true };
      }
      case "add_hyperlink": {
        const n = await addHyperlink(targetOf(args), String(args.url ?? ""), str(args.display_text));
        return { result: `Added a link to ${plural(n, "range")}.`, summary: "Added hyperlink", ok: true };
      }
      case "insert_note": {
        const kind = args.kind === "endnote" ? "endnote" : "footnote";
        // `text` selects the anchor text for notes; the note's own content is `note`.
        await insertNote(targetOf(args), String(args.note ?? ""), kind);
        return { result: `Inserted a ${kind}.`, summary: `Inserted ${kind}`, ok: true };
      }
      case "set_header_footer": {
        const spec: HeaderFooterSpec = {
          kind: args.kind === "footer" ? "footer" : "header",
          text: String(args.text ?? ""),
          page_number: bool(args.page_number),
          alignment: str(args.alignment) as HeaderFooterSpec["alignment"],
          section: num(args.section),
          type: str(args.type) as HeaderFooterSpec["type"],
        };
        const n = await setHeaderFooter(spec);
        return { result: `Set the ${spec.kind} in ${plural(n, "section")}.`, summary: `Set ${spec.kind}`, ok: true };
      }
      case "insert_table_of_contents": {
        const { position, paragraph } = positionOf(args);
        await insertTableOfContents(position, paragraph, num(args.levels) ?? 3);
        return { result: "Inserted a table of contents. It lists paragraphs formatted with Heading styles; the user can refresh it (right-click → Update field).", summary: "Inserted table of contents", ok: true };
      }

      case "comment": {
        const action = String(args.action) as "add" | "reply" | "resolve" | "reopen" | "delete";
        const msg = await commentAction({ action, id: str(args.id), text: action === "add" || action === "reply" ? str(args.comment) : undefined, target: action === "add" ? targetOf(args) : undefined });
        return { result: msg, summary: msg.replace(/\.$/, ""), ok: true };
      }
      case "set_track_changes": {
        const mode = String(args.mode) as "Off" | "TrackAll" | "TrackMineOnly";
        if (!["Off", "TrackAll", "TrackMineOnly"].includes(mode)) throw new Error('mode must be "Off", "TrackAll" or "TrackMineOnly".');
        await setTrackChanges(mode);
        return { result: `Track changes: ${mode}.`, summary: mode === "Off" ? "Track changes off" : "Track changes on", ok: true };
      }
      case "review_tracked_changes": {
        const action = args.action === "reject_all" ? "reject_all" : "accept_all";
        const n = await countTrackedChanges();
        if (!n) return { result: "There are no tracked changes.", summary: "No tracked changes", ok: true };
        const ok = await this.confirm({
          title: action === "accept_all" ? "Accept all changes?" : "Reject all changes?",
          message: `${plural(n, "tracked change")} will be ${action === "accept_all" ? "accepted" : "rejected"}.`,
          confirmLabel: action === "accept_all" ? "Accept all" : "Reject all",
        });
        if (!ok) return cancelled("No changes were accepted or rejected.");
        await resolveTrackedChanges(action);
        return { result: `${action === "accept_all" ? "Accepted" : "Rejected"} ${plural(n, "change")}.`, summary: `${action === "accept_all" ? "Accepted" : "Rejected"} ${plural(n, "change")}`, ok: true };
      }
      case "select_text": {
        const what = await selectText(targetOf(args));
        return { result: `Selected ${what}.`, summary: `Selected ${what}`, ok: true };
      }

      case "read_attachment": {
        const att = getAttachment(String(args.attachment_id));
        if (att.kind === "csv") {
          const max = Math.max(1, Math.min(500, Number(args.max_rows) || 50));
          const rows = att.rows ?? [];
          return { result: JSON.stringify({ total_rows: rows.length, rows: rows.slice(0, max) }), summary: `Read ${att.name}`, ok: true };
        }
        if (att.kind !== "text" && att.kind !== "docx") throw new Error(`${att.id} is an image; it is already visible to you.`);
        const full =
          att.kind === "text"
            ? att.text ?? ""
            : (await extractDocxParagraphs(att.base64)).map((p) => (p.style && p.style !== "Normal" ? `[${p.style}] ${p.text}` : p.text)).join("\n");
        const offset = Math.max(0, Number(args.offset) || 0);
        const text = full.slice(offset, offset + MAX_READ_CHARS);
        const end = offset + text.length;
        return {
          result: JSON.stringify({ total_characters: full.length, offset, next_offset: end < full.length ? end : undefined, text }),
          summary: `Read ${att.name}`,
          ok: true,
        };
      }
      case "insert_document": {
        const att = getAttachment(String(args.attachment_id));
        if (att.kind !== "docx") throw new Error(`${att.id} is not a Word document.`);
        const { position, paragraph } = positionOf(args);
        await insertFile({ base64: att.base64, position, paragraph, keepSourceFormatting: bool(args.keep_source_formatting) });
        return { result: `Inserted the content of ${att.name} ${where(position, paragraph)}.`, summary: `Inserted ${att.name}`, ok: true };
      }
      case "insert_image": {
        const att = getAttachment(String(args.attachment_id));
        if (att.kind !== "image") throw new Error(`${att.id} is not an image.`);
        const { position, paragraph } = positionOf(args);
        await insertImage({
          base64: att.base64,
          position,
          paragraph,
          width: num(args.width) ?? Math.min(400, att.width ?? 400),
          altText: str(args.alt_text),
          name: att.name,
        });
        return { result: `Inserted ${att.name} ${where(position, paragraph)}.`, summary: `Inserted ${att.name}`, ok: true };
      }
      case "delete_ai_content":
        return removeAiContent(this.confirm);
      default:
        throw new Error(`Unknown tool ${name}`);
    }
  }
}
