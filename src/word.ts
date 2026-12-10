/**
 * Office.js helpers for Word: reading, writing, formatting, tables, comments, track changes and AI-content tracking.
 *
 * Paragraphs are addressed by their 1-based index in the document body. Paragraphs inside table cells are part of
 * that numbering (each cell paragraph counts), which is why reads flag them with `table: true`.
 */

export const MAX_READ_PARAGRAPHS = 200;
export const MAX_READ_CHARS = 30_000;
const MAX_FIND_RESULTS = 60;

/** Content controls with this tag wrap everything the assistant inserted, so it can be removed again. */
export const AI_TAG = "mistral-ai";

let trackAi = true;
/** Turns the hidden content controls that mark AI-inserted content on or off. */
export function setTrackAiContent(on: boolean): void {
  trackAi = on;
}

// ---------------------------------------------------------------------------
// Requirements and helpers
// ---------------------------------------------------------------------------

export function isApiSupported(version: string, set = "WordApi"): boolean {
  return typeof Office !== "undefined" && !!Office.context?.requirements?.isSetSupported(set, version);
}

/** Throws a readable error when the running Word does not support the given API version. */
export function requireApi(version: string, feature: string, set = "WordApi"): void {
  if (!isApiSupported(version, set)) {
    throw new Error(`${feature} needs ${set} ${version}, which this Word version does not support.`);
  }
}

const clip = (text: string, max: number) => (text.length > max ? `${text.slice(0, max)}…` : text);

async function optional<T>(task: () => Promise<T>): Promise<T | undefined> {
  try {
    return await task();
  } catch {
    return undefined;
  }
}

// Style names the model may use. Built-in styles are applied by their language-independent id.
const BUILT_IN_STYLES = [
  "Normal", "Title", "Subtitle", "Heading1", "Heading2", "Heading3", "Heading4", "Heading5", "Heading6", "Heading7",
  "Heading8", "Heading9", "Quote", "IntenseQuote", "ListParagraph", "ListBullet", "ListBullet2", "ListBullet3",
  "ListNumber", "ListNumber2", "ListNumber3", "NoSpacing", "Caption", "Header", "Footer", "FootnoteText", "TocHeading",
  "Toc1", "Toc2", "Toc3", "Strong", "Emphasis", "Hyperlink", "PlainText", "Bibliography",
];
const STYLE_LOOKUP = new Map(BUILT_IN_STYLES.map((s) => [s.toLowerCase(), s]));
const normalizeStyle = (s: string) => s.toLowerCase().replace(/[\s_-]+/g, "");
for (const s of BUILT_IN_STYLES) STYLE_LOOKUP.set(normalizeStyle(s), s);

function applyStyle(p: Word.Paragraph, style: string | undefined): void {
  if (!style) return;
  const builtIn = STYLE_LOOKUP.get(normalizeStyle(style));
  if (builtIn) p.styleBuiltIn = builtIn as Word.BuiltInStyleName;
  else p.style = style;
}

const TABLE_STYLES = [
  "TableGrid", "PlainTable1", "PlainTable2", "PlainTable3", "PlainTable4", "PlainTable5", "GridTable1Light", "GridTable2",
  "GridTable3", "GridTable4", "GridTable5Dark", "GridTable6Colorful", "GridTable7Colorful", "ListTable1Light", "ListTable2",
  "ListTable3", "ListTable4", "ListTable5Dark", "ListTable6Colorful", "ListTable7Colorful",
];

/** Maps "Grid Table 4 - Accent 1", "GridTable4_Accent1" or "Table Grid" to a built-in table style id, else undefined. */
function tableStyleId(style: string | undefined): string | undefined {
  if (!style) return undefined;
  const n = normalizeStyle(style).replace(/accent/g, "_accent").replace(/__+/g, "_");
  const [base, accent] = n.split("_accent");
  const hit = TABLE_STYLES.find((t) => normalizeStyle(t) === base);
  if (!hit) return undefined;
  return accent ? `${hit}_Accent${accent}` : hit;
}

// ---------------------------------------------------------------------------
// Paragraph model
// ---------------------------------------------------------------------------

const PARAGRAPH_PROPS = "items/text,items/style,items/styleBuiltIn,items/isListItem,items/tableNestingLevel,items/alignment";

async function loadParagraphs(ctx: Word.RequestContext): Promise<Word.ParagraphCollection> {
  const ps = ctx.document.body.paragraphs;
  ps.load(PARAGRAPH_PROPS);
  await ctx.sync();
  return ps;
}

function paragraphAt(ps: Word.ParagraphCollection, index: unknown, label = "paragraph"): Word.Paragraph {
  const i = Number(index);
  if (!Number.isInteger(i) || i < 1 || i > ps.items.length) {
    throw new Error(`${label} ${index} does not exist; the document has ${ps.items.length} paragraphs (numbered from 1).`);
  }
  return ps.items[i - 1];
}

/** Inclusive 1-based paragraph range, clamped to the document. */
function paragraphSpan(ps: Word.ParagraphCollection, from: unknown, to?: unknown): { from: number; to: number } {
  const a = Number(from);
  const b = to == null || to === "" ? a : Number(to);
  paragraphAt(ps, a, "Paragraph");
  paragraphAt(ps, b, "Paragraph");
  if (b < a) throw new Error(`Invalid paragraph range ${a}-${b}.`);
  return { from: a, to: b };
}

const headingLevel = (builtIn: string): number | undefined => {
  const m = /^Heading([1-9])$/.exec(builtIn);
  return m ? Number(m[1]) : builtIn === "Title" ? 0 : undefined;
};

/** First and last body-paragraph index (1-based) touched by the selection, or null when it cannot be determined. */
async function selectionSpan(ctx: Word.RequestContext, ps: Word.ParagraphCollection): Promise<{ from: number; to: number } | null> {
  if (ps.items.length > 3000) return null;
  const sel = ctx.document.getSelection();
  const selParas = sel.paragraphs;
  selParas.load("items");
  await ctx.sync();
  if (!selParas.items.length) return null;
  const first = selParas.items[0];
  const last = selParas.items[selParas.items.length - 1];
  const locate = (target: Word.Paragraph) => ps.items.map((p) => p.getRange("Whole").compareLocationWith(target.getRange("Whole")));
  const a = locate(first);
  const b = last === first ? a : locate(last);
  await ctx.sync();
  const indexIn = (results: OfficeExtension.ClientResult<Word.LocationRelation>[]) => results.findIndex((r) => r.value === "Equal") + 1;
  const from = indexIn(a);
  const to = indexIn(b);
  return from && to ? { from, to } : null;
}

// ---------------------------------------------------------------------------
// Reading
// ---------------------------------------------------------------------------

export async function getDocumentOverview(): Promise<unknown> {
  const core = await Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const tables = ctx.document.body.tables;
    tables.load("items/rowCount,items/headerRowCount,items/style,items/values");
    const sections = ctx.document.sections;
    sections.load("items");
    const props = ctx.document.properties;
    props.load("title,author,subject");
    const sel = ctx.document.getSelection();
    sel.load("text");
    await ctx.sync();

    const span = await selectionSpan(ctx, ps);

    const text = ps.items.map((p) => p.text).join(" ");
    const words = text.trim() ? text.trim().split(/\s+/).length : 0;

    // Table cell paragraphs are numbered like any other, so tables show up as runs of consecutive paragraphs.
    const runs: { from: number; to: number }[] = [];
    ps.items.forEach((p, i) => {
      if (p.tableNestingLevel <= 0) return;
      const last = runs[runs.length - 1];
      if (last && last.to === i) last.to = i + 1;
      else runs.push({ from: i + 1, to: i + 1 });
    });
    const runsMatch = runs.length === tables.items.length;

    const outline: { paragraph: number; level: number; text: string }[] = [];
    ps.items.forEach((p, i) => {
      const level = headingLevel(p.styleBuiltIn);
      if (level !== undefined && p.text.trim() && outline.length < 150) outline.push({ paragraph: i + 1, level, text: clip(p.text.trim(), 120) });
    });

    return {
      title: props.title || undefined,
      author: props.author || undefined,
      paragraphs: ps.items.length,
      words,
      characters: text.length,
      sections: sections.items.length,
      tables: tables.items.map((t, i) => ({
        table: i + 1,
        rows: t.rowCount,
        columns: t.values[0]?.length ?? 0,
        style: t.style,
        header_rows: t.headerRowCount,
        paragraphs: runsMatch ? `${runs[i].from}-${runs[i].to}` : undefined,
        first_row: (t.values[0] ?? []).map((c) => clip(String(c), 30)),
      })),
      outline,
      selection: { text: clip(sel.text, 300), paragraphs: span ? (span.from === span.to ? `${span.from}` : `${span.from}-${span.to}`) : undefined },
    };
  });

  const comments = isApiSupported("1.4")
    ? await optional(() =>
        Word.run(async (ctx) => {
          const c = ctx.document.body.getComments();
          c.load("items/resolved");
          ctx.document.load("changeTrackingMode");
          await ctx.sync();
          return { comments: c.items.length, open_comments: c.items.filter((x) => !x.resolved).length, track_changes: ctx.document.changeTrackingMode };
        }),
      )
    : undefined;
  const changes = isApiSupported("1.6")
    ? await optional(() =>
        Word.run(async (ctx) => {
          const t = ctx.document.body.getTrackedChanges();
          t.load("items");
          await ctx.sync();
          return t.items.length;
        }),
      )
    : undefined;

  return { ...core, ...comments, pending_tracked_changes: changes };
}

export async function getSelection(): Promise<unknown> {
  return Word.run(async (ctx) => {
    const sel = ctx.document.getSelection();
    sel.load("text,isEmpty");
    const ps = await loadParagraphs(ctx);
    const span = await selectionSpan(ctx, ps);
    const items = span ? ps.items.slice(span.from - 1, Math.min(span.to, span.from + 29)) : [];
    return {
      empty: sel.isEmpty,
      text: clip(sel.text, 6000),
      paragraphs: span ? { from: span.from, to: span.to } : undefined,
      paragraph_details: items.map((p, k) => paragraphInfo(p, span!.from + k, 1000)),
      note: sel.isEmpty ? "Nothing is selected; the cursor is in the paragraph(s) listed." : undefined,
    };
  });
}

function paragraphInfo(p: Word.Paragraph, index: number, maxText: number) {
  return {
    paragraph: index,
    text: clip(p.text, maxText),
    style: p.styleBuiltIn === "Normal" ? undefined : p.style,
    list: p.isListItem || undefined,
    table: p.tableNestingLevel > 0 || undefined,
    alignment: p.alignment === "Left" || p.alignment === "Mixed" ? undefined : p.alignment,
  };
}

export async function readParagraphs(from = 1, to?: number, formatting = false): Promise<unknown> {
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const total = ps.items.length;
    if (!total) return { total: 0, paragraphs: [] };
    const start = Math.min(Math.max(1, Math.floor(from) || 1), total);
    const end = Math.min(total, Math.max(start, Math.floor(to ?? start + 49)), start + MAX_READ_PARAGRAPHS - 1);

    const fmt = new Map<number, Word.Paragraph>();
    if (formatting) {
      for (let i = start; i <= end; i++) {
        const p = ps.items[i - 1];
        p.load("firstLineIndent,leftIndent,rightIndent,spaceBefore,spaceAfter,lineSpacing,font/name,font/size,font/bold,font/italic,font/color");
        fmt.set(i, p);
      }
      await ctx.sync();
    }

    const out: unknown[] = [];
    let chars = 0;
    let last = start - 1;
    for (let i = start; i <= end; i++) {
      const p = ps.items[i - 1];
      chars += p.text.length;
      if (chars > MAX_READ_CHARS && out.length) break;
      const info: Record<string, unknown> = { ...paragraphInfo(p, i, MAX_READ_CHARS) };
      if (formatting) {
        info.format = {
          font: p.font.name,
          size: p.font.size,
          bold: p.font.bold,
          italic: p.font.italic,
          color: p.font.color,
          space_before: p.spaceBefore,
          space_after: p.spaceAfter,
          line_spacing_multiple: Math.round((p.lineSpacing / 12) * 100) / 100,
          first_line_indent: p.firstLineIndent,
          left_indent: p.leftIndent,
        };
      }
      out.push(info);
      last = i;
    }
    return { total, from: start, to: last, truncated: last < Math.min(end, total) || undefined, next_from: last < total ? last + 1 : undefined, paragraphs: out };
  });
}

export interface FindOptions {
  match_case?: boolean;
  whole_word?: boolean;
  regex?: boolean;
}

/** Text search over all paragraphs (including table cells). Returns the paragraph numbers, so they can be used for edits. */
export async function findInDocument(text: string, opts: FindOptions = {}): Promise<{ total: number; paragraphs: number; matches: unknown[] }> {
  if (!text) throw new Error("No search text given.");
  let source = opts.regex ? text : text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  if (opts.whole_word) source = `(?<![\\p{L}\\p{N}_])(?:${source})(?![\\p{L}\\p{N}_])`;
  const re = new RegExp(source, `g${opts.match_case ? "" : "i"}u`);
  return Word.run(async (ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load("items/text,items/styleBuiltIn,items/tableNestingLevel");
    await ctx.sync();
    const matches: unknown[] = [];
    let total = 0;
    let paragraphs = 0;
    ps.items.forEach((p, i) => {
      const hits = p.text.match(re);
      if (!hits) return;
      paragraphs++;
      total += hits.length;
      if (matches.length < MAX_FIND_RESULTS) {
        matches.push({ paragraph: i + 1, count: hits.length, table: p.tableNestingLevel > 0 || undefined, text: clip(p.text, 200) });
      }
    });
    return { total, paragraphs, matches };
  });
}

export async function readTable(index: number): Promise<unknown> {
  return Word.run(async (ctx) => {
    const tables = ctx.document.body.tables;
    tables.load("items/values,items/rowCount,items/headerRowCount,items/style");
    await ctx.sync();
    if (!Number.isInteger(index) || index < 1 || index > tables.items.length) {
      throw new Error(`Table ${index} does not exist; the document has ${tables.items.length} tables (numbered from 1).`);
    }
    const t = tables.items[index - 1];
    const cols = t.values[0]?.length ?? 0;
    const maxRows = Math.max(1, Math.floor(2500 / Math.max(cols, 1)));
    return {
      table: index,
      style: t.style,
      rows: t.rowCount,
      columns: cols,
      header_rows: t.headerRowCount,
      truncated: t.rowCount > maxRows || undefined,
      values: t.values.slice(0, maxRows),
    };
  });
}

export async function readComments(): Promise<unknown> {
  requireApi("1.4", "Comments");
  return Word.run(async (ctx) => {
    const comments = ctx.document.body.getComments();
    comments.load("items/id,items/content,items/authorName,items/creationDate,items/resolved");
    await ctx.sync();
    const ranges = comments.items.map((c) => c.getRange().load("text"));
    const replies = comments.items.map((c) => c.replies.load("items/content,items/authorName"));
    await ctx.sync();
    return comments.items.slice(0, 100).map((c, i) => ({
      id: c.id,
      author: c.authorName,
      date: c.creationDate,
      resolved: c.resolved,
      on_text: clip(ranges[i].text, 150),
      comment: c.content,
      replies: replies[i].items.map((r) => ({ author: r.authorName, comment: r.content })),
    }));
  });
}

export async function listTrackedChanges(): Promise<unknown> {
  requireApi("1.6", "Tracked changes");
  return Word.run(async (ctx) => {
    const changes = ctx.document.body.getTrackedChanges();
    changes.load("items/author,items/date,items/text,items/type");
    await ctx.sync();
    return {
      total: changes.items.length,
      changes: changes.items.slice(0, 100).map((c) => ({ type: c.type, author: c.author, date: c.date, text: clip(c.text, 150) })),
    };
  });
}

export async function listStyles(): Promise<unknown> {
  requireApi("1.5", "Listing styles");
  return Word.run(async (ctx) => {
    const styles = ctx.document.getStyles();
    styles.load("items/nameLocal,items/type,items/builtIn,items/inUse");
    await ctx.sync();
    const relevant = styles.items.filter((s) => !s.builtIn || s.inUse);
    return {
      note: "Built-in styles can also be used by their English name (Normal, Heading 1-9, Title, Subtitle, Quote, List Bullet, List Number, Caption, ...) in any Word language.",
      styles: relevant.slice(0, 150).map((s) => ({ name: s.nameLocal, type: s.type, custom: !s.builtIn || undefined })),
    };
  });
}

// ---------------------------------------------------------------------------
// Positions and targets
// ---------------------------------------------------------------------------

export type Position =
  | "end"
  | "start"
  | "before_paragraph"
  | "after_paragraph"
  | "before_selection"
  | "after_selection"
  | "replace_selection";

type Loc = "Start" | "End" | "Before" | "After" | "Replace";

interface Anchor {
  kind: "body" | "paragraph" | "selection";
  // Body, Paragraph and Range share the insert* method names but not their TypeScript types.
  obj: any;
  loc: Loc;
}

function anchorFor(ctx: Word.RequestContext, ps: Word.ParagraphCollection, pos: Position | undefined, paragraph?: number): Anchor {
  switch (pos ?? "end") {
    case "end":
      return { kind: "body", obj: ctx.document.body, loc: "End" };
    case "start":
      return { kind: "body", obj: ctx.document.body, loc: "Start" };
    case "before_paragraph":
      return { kind: "paragraph", obj: paragraphAt(ps, paragraph), loc: "Before" };
    case "after_paragraph":
      return { kind: "paragraph", obj: paragraphAt(ps, paragraph), loc: "After" };
    case "before_selection":
      return { kind: "selection", obj: ctx.document.getSelection(), loc: "Before" };
    case "after_selection":
      return { kind: "selection", obj: ctx.document.getSelection(), loc: "After" };
    case "replace_selection":
      return { kind: "selection", obj: ctx.document.getSelection(), loc: "Replace" };
    default:
      throw new Error(`Unknown position "${pos}".`);
  }
}

/** Index (1-based) the first newly inserted paragraph will have, when the position makes that predictable. */
function firstIndexFor(pos: Position | undefined, paragraph: number | undefined, total: number): number | undefined {
  switch (pos ?? "end") {
    case "end":
      return total + 1;
    case "start":
    case "before_paragraph":
      return pos === "before_paragraph" ? paragraph : 1;
    case "after_paragraph":
      return (paragraph ?? 0) + 1;
    default:
      return undefined;
  }
}

/** The loc to use where a method has no "Replace" (tables, breaks, ...): insert after the selection instead. */
const noReplace = (loc: Loc): Exclude<Loc, "Replace"> => (loc === "Replace" ? "After" : loc);

/** Wraps newly inserted content in a hidden content control so "Remove AI content" can find it again. */
async function trackRange(ctx: Word.RequestContext, range: Word.Range): Promise<void> {
  if (!trackAi) return;
  try {
    const cc = range.insertContentControl("RichText");
    cc.tag = AI_TAG;
    cc.title = "Mistral";
    cc.appearance = "Hidden";
    await ctx.sync();
  } catch {
    // Marking is best effort; the content itself is already in the document.
  }
}

export interface Target {
  paragraph?: number;
  to_paragraph?: number;
  /** Text to find, within the paragraph range if given, else within the selection (if selection) or the whole document. */
  text?: string;
  selection?: boolean;
  occurrence?: "first" | "all" | number;
  match_case?: boolean;
  whole_word?: boolean;
}

/** Resolves a target to ranges: the selection, paragraphs, or the occurrences of some text. Throws if nothing matches. */
async function resolveRanges(
  ctx: Word.RequestContext,
  ps: Word.ParagraphCollection,
  t: Target,
  defaultOccurrence: "first" | "all",
): Promise<Word.Range[]> {
  let scope: Word.Range | undefined;
  if (t.paragraph != null) {
    const span = paragraphSpan(ps, t.paragraph, t.to_paragraph);
    scope = ps.items[span.from - 1].getRange("Content").expandTo(ps.items[span.to - 1].getRange("Content"));
  } else if (t.selection || !t.text) {
    scope = ctx.document.getSelection();
  }
  if (!t.text) return [scope!];
  if (t.text.length > 255) throw new Error("Search text is limited to 255 characters; pass a shorter, distinctive part of the text.");

  const hits = (scope ?? ctx.document.body).search(t.text, { matchCase: Boolean(t.match_case), matchWholeWord: Boolean(t.whole_word) });
  hits.load("items");
  await ctx.sync();
  if (!hits.items.length) throw new Error(`"${clip(t.text, 60)}" was not found${t.paragraph != null ? " in those paragraphs" : ""}.`);
  const occurrence = t.occurrence ?? defaultOccurrence;
  if (occurrence === "all") return hits.items;
  if (occurrence === "first") return [hits.items[0]];
  const n = Number(occurrence);
  if (!Number.isInteger(n) || n < 1 || n > hits.items.length) throw new Error(`Occurrence ${occurrence} does not exist; found ${hits.items.length}.`);
  return [hits.items[n - 1]];
}

// ---------------------------------------------------------------------------
// Writing: text
// ---------------------------------------------------------------------------

export interface ParagraphSpec {
  text: string;
  style?: string;
}

export async function insertParagraphs(
  specs: ParagraphSpec[],
  pos: Position | undefined,
  paragraph?: number,
): Promise<{ count: number; first_paragraph?: number }> {
  const lines = (specs ?? []).flatMap((s) => String(s.text ?? "").split(/\r?\n/).map((text) => ({ text, style: s.style })));
  if (!lines.length) throw new Error("No paragraphs given.");
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const a = anchorFor(ctx, ps, pos, paragraph);
    const created: Word.Paragraph[] = [];
    const reused = new Set<number>(); // first paragraph that took over existing content keeps its style unless one is given
    let next = 0;

    const emptyDocument = ps.items.length === 1 && ps.items[0].text === "";
    if (a.kind === "body" && emptyDocument) {
      const p = ps.items[0];
      p.getRange("Content").insertText(lines[0].text, "Replace");
      created.push(p);
      reused.add(0);
      next = 1;
    } else if (a.kind === "selection" && a.loc === "Replace") {
      const sel = a.obj as Word.Range;
      sel.insertText(lines[0].text, "Replace");
      created.push(sel.paragraphs.getFirst());
      reused.add(0);
      next = 1;
    }
    for (; next < lines.length; next++) {
      const prev = created[created.length - 1];
      created.push(prev ? prev.insertParagraph(lines[next].text, "After") : a.obj.insertParagraph(lines[next].text, noReplace(a.loc)));
    }
    // New paragraphs inherit the formatting of their neighbour, so always set a style.
    lines.forEach((l, k) => applyStyle(created[k], l.style ?? (reused.has(k) ? undefined : "Normal")));
    await ctx.sync();

    await trackRange(ctx, created[0].getRange("Whole").expandTo(created[created.length - 1].getRange("Whole")));
    return { count: lines.length, first_paragraph: emptyDocument && a.kind === "body" ? 1 : firstIndexFor(pos, paragraph, ps.items.length) };
  });
}

export type InlinePosition = "replace_selection" | "after_selection" | "before_selection" | "start_of_paragraph" | "end_of_paragraph";

/** Inserts text inline (no new paragraph). */
export async function insertText(text: string, pos: InlinePosition, paragraph?: number): Promise<void> {
  return Word.run(async (ctx) => {
    let range: Word.Range;
    if (pos === "start_of_paragraph" || pos === "end_of_paragraph") {
      const ps = await loadParagraphs(ctx);
      range = paragraphAt(ps, paragraph).insertText(text, pos === "start_of_paragraph" ? "Start" : "End");
    } else {
      const loc = pos === "replace_selection" ? "Replace" : pos === "after_selection" ? "After" : "Before";
      range = ctx.document.getSelection().insertText(text, loc);
    }
    await ctx.sync();
    await trackRange(ctx, range);
  });
}

export interface ReplaceSpec {
  find: string;
  replace: string;
  match_case?: boolean;
  whole_word?: boolean;
  wildcards?: boolean;
  /** Limits the replacement to these paragraphs; default is the whole document. */
  paragraph?: number;
  to_paragraph?: number;
  selection?: boolean;
  first_only?: boolean;
}

export async function replaceText(spec: ReplaceSpec): Promise<number> {
  if (!spec.find) throw new Error("No text to find.");
  if (spec.find.length > 255) throw new Error("Search text is limited to 255 characters.");
  return Word.run(async (ctx) => {
    let scope: Word.Range | Word.Body = ctx.document.body;
    if (spec.paragraph != null) {
      const ps = await loadParagraphs(ctx);
      const span = paragraphSpan(ps, spec.paragraph, spec.to_paragraph);
      scope = ps.items[span.from - 1].getRange("Content").expandTo(ps.items[span.to - 1].getRange("Content"));
    } else if (spec.selection) {
      scope = ctx.document.getSelection();
    }
    const hits = scope.search(spec.find, {
      matchCase: Boolean(spec.match_case),
      matchWholeWord: Boolean(spec.whole_word),
      matchWildcards: Boolean(spec.wildcards),
    });
    hits.load("items");
    await ctx.sync();
    const targets = spec.first_only ? hits.items.slice(0, 1) : hits.items;
    targets.forEach((r) => r.insertText(spec.replace ?? "", "Replace"));
    await ctx.sync();
    return targets.length;
  });
}

export async function editParagraph(index: number, text: string, style?: string): Promise<void> {
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const p = paragraphAt(ps, index);
    p.getRange("Content").insertText(String(text ?? "").replace(/\r?\n/g, " "), "Replace");
    applyStyle(p, style);
    await ctx.sync();
  });
}

export async function deleteParagraphs(from: number, to?: number): Promise<{ deleted: number }> {
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const span = paragraphSpan(ps, from, to);
    for (let i = span.from; i <= span.to; i++) {
      if (ps.items[i - 1].tableNestingLevel > 0) throw new Error(`Paragraph ${i} is inside a table; use update_table to delete rows or the whole table.`);
    }
    for (let i = span.to; i >= span.from; i--) ps.items[i - 1].delete();
    await ctx.sync();
    return { deleted: span.to - span.from + 1 };
  });
}

/** Number of paragraphs a delete would remove (for the confirmation dialog). */
export function spanSize(from: number, to?: number): number {
  return (to == null ? from : to) - from + 1;
}

// ---------------------------------------------------------------------------
// Writing: formatting
// ---------------------------------------------------------------------------

export interface FontSpec {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  superscript?: boolean;
  subscript?: boolean;
  color?: string;
  highlight_color?: string;
  size?: number;
  font_name?: string;
}

function applyFont(font: Word.Font, spec: FontSpec): string[] {
  const done: string[] = [];
  const set = (key: string, apply: () => void) => {
    apply();
    done.push(key);
  };
  if (spec.bold !== undefined) set("bold", () => (font.bold = spec.bold!));
  if (spec.italic !== undefined) set("italic", () => (font.italic = spec.italic!));
  if (spec.underline !== undefined) set("underline", () => (font.underline = spec.underline ? "Single" : "None"));
  if (spec.strikethrough !== undefined) set("strikethrough", () => (font.strikeThrough = spec.strikethrough!));
  if (spec.superscript !== undefined) set("superscript", () => (font.superscript = spec.superscript!));
  if (spec.subscript !== undefined) set("subscript", () => (font.subscript = spec.subscript!));
  if (spec.color) set("color", () => (font.color = spec.color!));
  if (spec.highlight_color) set("highlight", () => ((font as any).highlightColor = spec.highlight_color === "none" ? null : spec.highlight_color));
  if (spec.size) set("size", () => (font.size = spec.size!));
  if (spec.font_name) set("font", () => (font.name = spec.font_name!));
  return done;
}

export async function formatText(target: Target, spec: FontSpec): Promise<{ ranges: number; applied: string[] }> {
  return Word.run(async (ctx) => {
    const ps = target.paragraph != null ? await loadParagraphs(ctx) : ctx.document.body.paragraphs;
    const ranges = await resolveRanges(ctx, ps, target, "all");
    let applied: string[] = [];
    for (const r of ranges) applied = applyFont(r.font, spec);
    await ctx.sync();
    return { ranges: ranges.length, applied };
  });
}

export interface ParagraphFormatSpec {
  style?: string;
  alignment?: "Left" | "Centered" | "Right" | "Justified";
  space_before?: number;
  space_after?: number;
  line_spacing_multiple?: number;
  first_line_indent?: number;
  left_indent?: number;
  right_indent?: number;
  list?: "bullet" | "number" | "none";
}

function applyParagraphFormat(p: Word.Paragraph, spec: ParagraphFormatSpec): void {
  applyStyle(p, spec.style);
  if (spec.alignment) p.alignment = spec.alignment;
  if (spec.space_before !== undefined) p.spaceBefore = spec.space_before;
  if (spec.space_after !== undefined) p.spaceAfter = spec.space_after;
  if (spec.line_spacing_multiple !== undefined) p.lineSpacing = spec.line_spacing_multiple * 12;
  if (spec.first_line_indent !== undefined) p.firstLineIndent = spec.first_line_indent;
  if (spec.left_indent !== undefined) p.leftIndent = spec.left_indent;
  if (spec.right_indent !== undefined) p.rightIndent = spec.right_indent;
}

/**
 * Makes the paragraphs one bullet / numbered list, or removes list formatting. Tries the built-in "List Bullet" /
 * "List Number" styles first; if Word rejects those, builds a real list with the list API.
 */
async function applyList(ctx: Word.RequestContext, items: Word.Paragraph[], kind: "bullet" | "number" | "none"): Promise<void> {
  if (!items.length) return;
  if (kind === "none") {
    items.forEach((p) => p.load("isListItem"));
    await ctx.sync();
    items.filter((p) => p.isListItem).forEach((p) => p.detachFromList()); // throws on paragraphs that are not list items
    items.forEach((p) => applyStyle(p, "Normal"));
    await ctx.sync();
    return;
  }
  try {
    items.forEach((p) => applyStyle(p, kind === "bullet" ? "ListBullet" : "ListNumber"));
    await ctx.sync();
    return;
  } catch {
    // fall through to the list API
  }
  items.forEach((p) => applyStyle(p, "ListParagraph"));
  const list = items[0].startNewList();
  list.load("id");
  await ctx.sync();
  if (kind === "bullet") list.setLevelBullet(0, "Solid" as Word.ListBullet);
  else list.setLevelNumbering(0, "Arabic" as Word.ListNumbering, [0, "."]);
  items.slice(1).forEach((p) => p.attachToList(list.id, 0));
  await ctx.sync();
}

/** Applies a style and/or paragraph formatting to a paragraph range, or to the selected paragraphs. */
export async function formatParagraphs(from: number | undefined, to: number | undefined, spec: ParagraphFormatSpec): Promise<number> {
  return Word.run(async (ctx) => {
    let items: Word.Paragraph[];
    if (from != null) {
      const ps = await loadParagraphs(ctx);
      const span = paragraphSpan(ps, from, to);
      items = ps.items.slice(span.from - 1, span.to);
    } else {
      const sel = ctx.document.getSelection().paragraphs;
      sel.load("items");
      await ctx.sync();
      items = sel.items;
    }
    items.forEach((p) => applyParagraphFormat(p, spec));
    await ctx.sync();
    if (spec.list) await applyList(ctx, items, spec.list);
    return items.length;
  });
}

export interface StyleSpec extends FontSpec {
  style: string;
  create?: boolean;
  base_style?: string;
  alignment?: ParagraphFormatSpec["alignment"];
  space_before?: number;
  space_after?: number;
  line_spacing_multiple?: number;
  first_line_indent?: number;
  left_indent?: number;
  keep_with_next?: boolean;
}

/** Changes (or creates) a style, so all paragraphs using it change together. */
export async function modifyStyle(spec: StyleSpec): Promise<string> {
  requireApi("1.5", "Editing styles");
  return Word.run(async (ctx) => {
    const styles = ctx.document.getStyles();
    let style = styles.getByNameOrNullObject(spec.style);
    style.load("isNullObject");
    await ctx.sync();
    let created = false;
    if (style.isNullObject) {
      if (!spec.create) throw new Error(`Style "${spec.style}" does not exist. Use list_styles, or set create to true.`);
      style = ctx.document.addStyle(spec.style, "Paragraph");
      created = true;
    }
    if (spec.base_style) style.baseStyle = spec.base_style;
    applyFont(style.font, spec);
    const pf = style.paragraphFormat;
    if (spec.alignment) pf.alignment = spec.alignment;
    if (spec.space_before !== undefined) pf.spaceBefore = spec.space_before;
    if (spec.space_after !== undefined) pf.spaceAfter = spec.space_after;
    if (spec.line_spacing_multiple !== undefined) pf.lineSpacing = spec.line_spacing_multiple * 12;
    if (spec.first_line_indent !== undefined) pf.firstLineIndent = spec.first_line_indent;
    if (spec.left_indent !== undefined) pf.leftIndent = spec.left_indent;
    if (spec.keep_with_next !== undefined) pf.keepWithNext = spec.keep_with_next;
    await ctx.sync();
    return created ? `Created style "${spec.style}".` : `Updated style "${spec.style}".`;
  });
}

// ---------------------------------------------------------------------------
// Writing: tables
// ---------------------------------------------------------------------------

type Cell = string | number | boolean | null | undefined;
const cellText = (c: Cell) => (c == null ? "" : String(c));

export interface TableSpec {
  values: Cell[][];
  position?: Position;
  paragraph?: number;
  style?: string;
  header_row?: boolean;
}

export async function insertTable(spec: TableSpec): Promise<{ table: number }> {
  const rows = (spec.values ?? []).map((r) => (Array.isArray(r) ? r : [r]).map(cellText));
  if (!rows.length) throw new Error("No table values given.");
  const cols = Math.max(...rows.map((r) => r.length));
  if (cols < 1) throw new Error("The table needs at least one column.");
  rows.forEach((r) => {
    while (r.length < cols) r.push("");
  });
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const a = anchorFor(ctx, ps, spec.position, spec.paragraph);
    const table: Word.Table = a.obj.insertTable(rows.length, cols, noReplace(a.loc), rows);
    const header = spec.header_row !== false;
    const style = tableStyleId(spec.style ?? "GridTable4_Accent1");
    if (style) table.styleBuiltIn = style as Word.BuiltInStyleName;
    else if (spec.style) table.style = spec.style;
    table.headerRowCount = header ? 1 : 0;
    table.styleFirstColumn = false;
    table.styleBandedRows = true;
    if (header) table.rows.getFirst().font.bold = true;
    await ctx.sync();
    await trackRange(ctx, table.getRange("Whole"));
    const tables = ctx.document.body.tables;
    tables.load("items");
    await ctx.sync();
    // Table number: the new table's position among all tables.
    const checks = tables.items.map((t) => t.getRange("Whole").compareLocationWith(table.getRange("Whole")));
    await ctx.sync();
    return { table: Math.max(1, checks.findIndex((c) => c.value === "Equal") + 1) };
  });
}

export interface TableUpdate {
  table: number;
  action: "set_cells" | "add_rows" | "add_columns" | "delete_rows" | "delete_columns" | "delete_table" | "style";
  cells?: { row: number; column: number; value: Cell }[];
  /** add_rows / add_columns: new content, one array per new row (or per row of the table for columns). */
  values?: Cell[][];
  /** add_rows: insert after this row (1-based); default end. add_columns: "start" or "end". */
  after_row?: number;
  at?: "start" | "end";
  /** delete_rows / delete_columns: first row/column (1-based) and how many. */
  index?: number;
  count?: number;
  style?: string;
  header_row?: boolean;
  banded_rows?: boolean;
  shading_color?: string;
  alignment?: "Left" | "Centered" | "Right";
  font_size?: number;
  autofit?: boolean;
}

export async function updateTable(u: TableUpdate): Promise<string> {
  return Word.run(async (ctx) => {
    const tables = ctx.document.body.tables;
    tables.load("items/rowCount");
    await ctx.sync();
    if (!Number.isInteger(u.table) || u.table < 1 || u.table > tables.items.length) {
      throw new Error(`Table ${u.table} does not exist; the document has ${tables.items.length} tables (numbered from 1).`);
    }
    const table = tables.items[u.table - 1];
    const rowCount = table.rowCount;
    const grid = (v?: Cell[][]) => v?.map((r) => r.map(cellText));

    switch (u.action) {
      case "set_cells": {
        if (!u.cells?.length) throw new Error("No cells given.");
        for (const c of u.cells) {
          if (c.row < 1 || c.row > rowCount || c.column < 1) throw new Error(`Cell ${c.row},${c.column} is outside table ${u.table}.`);
          table.getCell(c.row - 1, c.column - 1).value = cellText(c.value);
        }
        await ctx.sync();
        return `Set ${u.cells.length} cells in table ${u.table}.`;
      }
      case "add_rows": {
        const values = grid(u.values);
        if (!values?.length) throw new Error("No row values given.");
        if (u.after_row != null) {
          if (u.after_row < 1 || u.after_row > rowCount) throw new Error(`Row ${u.after_row} does not exist (the table has ${rowCount} rows).`);
          table.rows.load("items");
          await ctx.sync();
          table.rows.items[u.after_row - 1].insertRows("After", values.length, values);
        } else {
          table.addRows("End", values.length, values);
        }
        await ctx.sync();
        return `Added ${values.length} rows to table ${u.table}.`;
      }
      case "add_columns": {
        const values = grid(u.values);
        const count = values?.[0]?.length ?? Math.max(1, Number(u.count) || 1);
        table.addColumns(u.at === "start" ? "Start" : "End", count, values);
        await ctx.sync();
        return `Added ${count} columns to table ${u.table}.`;
      }
      case "delete_rows": {
        const index = Number(u.index);
        const count = Math.max(1, Number(u.count) || 1);
        if (!index || index < 1 || index + count - 1 > rowCount) throw new Error(`Rows ${index}-${index + count - 1} are outside table ${u.table} (${rowCount} rows).`);
        table.deleteRows(index - 1, count);
        await ctx.sync();
        return `Deleted ${count} rows from table ${u.table}.`;
      }
      case "delete_columns": {
        const index = Number(u.index);
        const count = Math.max(1, Number(u.count) || 1);
        if (!index || index < 1) throw new Error("Give the first column to delete as index (1-based).");
        table.deleteColumns(index - 1, count);
        await ctx.sync();
        return `Deleted ${count} columns from table ${u.table}.`;
      }
      case "delete_table":
        table.delete();
        await ctx.sync();
        return `Deleted table ${u.table}.`;
      case "style": {
        const done: string[] = [];
        if (u.style) {
          const id = tableStyleId(u.style);
          if (id) table.styleBuiltIn = id as Word.BuiltInStyleName;
          else table.style = u.style;
          done.push("style");
        }
        if (u.header_row !== undefined) {
          table.headerRowCount = u.header_row ? 1 : 0;
          if (u.header_row) table.rows.getFirst().font.bold = true;
          done.push("header row");
        }
        if (u.banded_rows !== undefined) {
          table.styleBandedRows = u.banded_rows;
          done.push("banded rows");
        }
        if (u.shading_color) {
          table.shadingColor = u.shading_color;
          done.push("shading");
        }
        if (u.alignment) {
          table.alignment = u.alignment;
          done.push("alignment");
        }
        if (u.font_size) {
          table.font.size = u.font_size;
          done.push("font size");
        }
        if (u.autofit) {
          table.autoFitWindow();
          done.push("autofit");
        }
        await ctx.sync();
        return done.length ? `Formatted table ${u.table}: ${done.join(", ")}.` : "Nothing to change.";
      }
      default:
        throw new Error(`Unknown table action "${u.action}".`);
    }
  });
}

// ---------------------------------------------------------------------------
// Writing: rich content, breaks, links, notes, headers/footers, fields
// ---------------------------------------------------------------------------

export async function insertHtml(html: string, pos: Position | undefined, paragraph?: number): Promise<void> {
  if (!html?.trim()) throw new Error("No HTML given.");
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const a = anchorFor(ctx, ps, pos, paragraph);
    const target: Word.Range | Word.Body = a.kind === "paragraph" ? (a.obj as Word.Paragraph).getRange("Whole") : a.obj;
    const range: Word.Range = (target as any).insertHtml(html, a.loc);
    await ctx.sync();
    await trackRange(ctx, range);
  });
}

export type BreakKind = "page" | "section_next_page" | "section_continuous" | "line";

export async function insertBreak(kind: BreakKind, pos: Position | undefined, paragraph?: number): Promise<void> {
  const type = { page: "Page", section_next_page: "SectionNext", section_continuous: "SectionContinuous", line: "Line" }[kind];
  if (!type) throw new Error(`Unknown break type "${kind}".`);
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const a = anchorFor(ctx, ps, pos, paragraph);
    a.obj.insertBreak(type, noReplace(a.loc));
    await ctx.sync();
  });
}

export async function addHyperlink(target: Target, url: string, displayText?: string): Promise<number> {
  if (!/^(https?:\/\/|mailto:|#)/i.test(url)) throw new Error('The link must start with "https://", "http://", "mailto:" or "#" (bookmark).');
  return Word.run(async (ctx) => {
    const ps = target.paragraph != null ? await loadParagraphs(ctx) : ctx.document.body.paragraphs;
    const ranges = await resolveRanges(ctx, ps, target, "first");
    for (const r of ranges) {
      const linked = displayText ? r.insertText(displayText, "Replace") : r;
      linked.hyperlink = url;
    }
    await ctx.sync();
    return ranges.length;
  });
}

export async function insertNote(target: Target, text: string, kind: "footnote" | "endnote"): Promise<void> {
  requireApi("1.5", kind === "footnote" ? "Footnotes" : "Endnotes");
  return Word.run(async (ctx) => {
    const ps = target.paragraph != null ? await loadParagraphs(ctx) : ctx.document.body.paragraphs;
    const [range] = await resolveRanges(ctx, ps, target, "first");
    if (kind === "footnote") range.insertFootnote(text);
    else range.insertEndnote(text);
    await ctx.sync();
  });
}

export interface HeaderFooterSpec {
  kind: "header" | "footer";
  text: string;
  /** Which section; default all sections. */
  section?: number;
  type?: "primary" | "first_page" | "even_pages";
  alignment?: "Left" | "Centered" | "Right";
  /** Append a PAGE field ("Page 3" if text is "Page "). */
  page_number?: boolean;
}

export async function setHeaderFooter(spec: HeaderFooterSpec): Promise<number> {
  const type = { primary: "Primary", first_page: "FirstPage", even_pages: "EvenPages" }[spec.type ?? "primary"] as Word.HeaderFooterType;
  if (spec.page_number) requireApi("1.5", "Page number fields");
  return Word.run(async (ctx) => {
    const sections = ctx.document.sections;
    sections.load("items");
    await ctx.sync();
    const chosen = spec.section ? [sections.items[spec.section - 1]] : sections.items;
    if (chosen.some((s) => !s)) throw new Error(`Section ${spec.section} does not exist (the document has ${sections.items.length}).`);
    for (const s of chosen) {
      const body = spec.kind === "header" ? s.getHeader(type) : s.getFooter(type);
      body.clear();
      const p = body.paragraphs.getFirst();
      if (spec.text) p.insertText(spec.text, "Start");
      if (spec.page_number) p.getRange("End").insertField("End", "Page" as Word.FieldType);
      if (spec.alignment) p.alignment = spec.alignment;
    }
    await ctx.sync();
    return chosen.length;
  });
}

export async function insertTableOfContents(pos: Position | undefined, paragraph: number | undefined, levels: number): Promise<void> {
  requireApi("1.5", "Table of contents fields");
  const upper = Math.min(9, Math.max(1, Math.floor(levels) || 3));
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const a = anchorFor(ctx, ps, pos ?? "start", paragraph);
    const holder: Word.Paragraph = a.obj.insertParagraph("", noReplace(a.loc));
    holder.styleBuiltIn = "Normal" as Word.BuiltInStyleName;
    const field = holder.getRange("Start").insertField("Start", "TOC" as Word.FieldType, `\\o "1-${upper}" \\h \\z \\u`, true);
    await ctx.sync();
    await optional(async () => {
      field.updateResult();
      await ctx.sync();
    });
    await trackRange(ctx, holder.getRange("Whole"));
  });
}

// ---------------------------------------------------------------------------
// Review: comments and tracked changes
// ---------------------------------------------------------------------------

export interface CommentSpec {
  action: "add" | "reply" | "resolve" | "reopen" | "delete";
  id?: string;
  text?: string;
  target?: Target;
}

export async function commentAction(spec: CommentSpec): Promise<string> {
  requireApi("1.4", "Comments");
  return Word.run(async (ctx) => {
    if (spec.action === "add") {
      if (!spec.text) throw new Error("No comment text given.");
      const ps = spec.target?.paragraph != null ? await loadParagraphs(ctx) : ctx.document.body.paragraphs;
      const [range] = await resolveRanges(ctx, ps, spec.target ?? { selection: true }, "first");
      range.insertComment(spec.text);
      await ctx.sync();
      return "Added a comment.";
    }
    const comments = ctx.document.body.getComments();
    comments.load("items/id");
    await ctx.sync();
    const comment = comments.items.find((c) => c.id === spec.id);
    if (!comment) throw new Error(`Comment "${spec.id}" not found. Use read_comments to get the ids.`);
    switch (spec.action) {
      case "reply":
        if (!spec.text) throw new Error("No reply text given.");
        comment.reply(spec.text);
        break;
      case "resolve":
        comment.resolved = true;
        break;
      case "reopen":
        comment.resolved = false;
        break;
      case "delete":
        comment.delete();
        break;
    }
    await ctx.sync();
    return `Comment ${spec.action === "reply" ? "replied to" : spec.action === "delete" ? "deleted" : spec.action === "resolve" ? "resolved" : "reopened"}.`;
  });
}

export async function setTrackChanges(mode: "Off" | "TrackAll" | "TrackMineOnly"): Promise<void> {
  requireApi("1.4", "Track changes");
  return Word.run(async (ctx) => {
    ctx.document.changeTrackingMode = mode as Word.ChangeTrackingMode;
    await ctx.sync();
  });
}

export async function countTrackedChanges(): Promise<number> {
  requireApi("1.6", "Tracked changes");
  return Word.run(async (ctx) => {
    const t = ctx.document.body.getTrackedChanges();
    t.load("items");
    await ctx.sync();
    return t.items.length;
  });
}

export async function resolveTrackedChanges(action: "accept_all" | "reject_all"): Promise<number> {
  requireApi("1.6", "Tracked changes");
  return Word.run(async (ctx) => {
    const t = ctx.document.body.getTrackedChanges();
    t.load("items");
    await ctx.sync();
    const n = t.items.length;
    if (action === "accept_all") t.acceptAll();
    else t.rejectAll();
    await ctx.sync();
    return n;
  });
}

export async function selectText(target: Target): Promise<string> {
  return Word.run(async (ctx) => {
    const ps = target.paragraph != null ? await loadParagraphs(ctx) : ctx.document.body.paragraphs;
    const [range] = await resolveRanges(ctx, ps, { ...target, selection: target.text ? target.selection : false }, "first");
    range.select();
    await ctx.sync();
    return target.text ? `"${clip(target.text, 40)}"` : `paragraph ${target.paragraph}${target.to_paragraph ? `-${target.to_paragraph}` : ""}`;
  });
}

// ---------------------------------------------------------------------------
// Images and files
// ---------------------------------------------------------------------------

export interface ImageSpec {
  base64: string;
  position?: Position;
  paragraph?: number;
  width?: number;
  altText?: string;
  name?: string;
}

export async function insertImage(spec: ImageSpec): Promise<void> {
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const a = anchorFor(ctx, ps, spec.position, spec.paragraph);
    let picture: Word.InlinePicture;
    let wrap: Word.Range;
    if (a.kind === "selection" && a.loc === "Replace") {
      picture = (a.obj as Word.Range).insertInlinePictureFromBase64(spec.base64, "Replace");
      wrap = picture.getRange("Whole");
    } else {
      // Pictures go into a paragraph of their own.
      const holder: Word.Paragraph = a.obj.insertParagraph("", noReplace(a.loc));
      holder.styleBuiltIn = "Normal" as Word.BuiltInStyleName;
      picture = holder.insertInlinePictureFromBase64(spec.base64, "Start");
      wrap = holder.getRange("Whole");
    }
    picture.lockAspectRatio = true;
    if (spec.width) picture.width = spec.width;
    if (spec.altText) picture.altTextDescription = spec.altText;
    if (spec.name) picture.altTextTitle = spec.name;
    await ctx.sync();
    await trackRange(ctx, wrap);
  });
}

export interface FileInsertSpec {
  base64: string;
  position?: Position;
  paragraph?: number;
  /** Keep the source document's styles, theme and page layout instead of adopting the destination's. */
  keepSourceFormatting?: boolean;
}

export async function insertFile(spec: FileInsertSpec): Promise<void> {
  return Word.run(async (ctx) => {
    const ps = await loadParagraphs(ctx);
    const a = anchorFor(ctx, ps, spec.position, spec.paragraph);
    const keep = Boolean(spec.keepSourceFormatting);
    const options = isApiSupported("1.5")
      ? { importTheme: keep, importStyles: keep, importParagraphSpacing: keep, importPageColor: keep, importDifferentOddEvenPages: keep }
      : undefined;
    const target: any = a.kind === "paragraph" ? (a.obj as Word.Paragraph).getRange("Whole") : a.obj;
    const range: Word.Range = options ? target.insertFileFromBase64(spec.base64, a.loc, options) : target.insertFileFromBase64(spec.base64, a.loc);
    await ctx.sync();
    await trackRange(ctx, range);
  });
}

// ---------------------------------------------------------------------------
// AI-content tracking
// ---------------------------------------------------------------------------

export interface AiContentCount {
  blocks: number;
  characters: number;
}

/** Finds (dryRun) or removes everything the assistant inserted, i.e. the content of all content controls tagged by it. */
export async function deleteAiContent(dryRun = false): Promise<AiContentCount> {
  return Word.run(async (ctx) => {
    const controls = ctx.document.contentControls.getByTag(AI_TAG);
    controls.load("items/text");
    await ctx.sync();
    const count = { blocks: controls.items.length, characters: controls.items.reduce((n, c) => n + c.text.length, 0) };
    if (dryRun || !count.blocks) return count;
    for (let i = controls.items.length - 1; i >= 0; i--) controls.items[i].delete(false);
    await ctx.sync();
    return count;
  });
}
