/**
 * Minimal .docx text extraction: a .docx is a ZIP file, and the text lives in word/document.xml.
 * Uses the browser's DecompressionStream, so no dependencies are needed.
 */

const u16 = (v: DataView, o: number) => v.getUint16(o, true);
const u32 = (v: DataView, o: number) => v.getUint32(o, true);

function base64ToBytes(base64: string): Uint8Array {
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

async function inflateRaw(data: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([data as BlobPart]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/** Reads one file from a ZIP archive using its central directory. Returns null when the file is not in the archive. */
async function readZipEntry(zip: Uint8Array, name: string): Promise<Uint8Array | null> {
  const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  // End of central directory record: signature 0x06054b50, within the last 64 KB.
  let eocd = -1;
  for (let i = zip.length - 22; i >= Math.max(0, zip.length - 22 - 65_535); i--) {
    if (u32(view, i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("Not a valid .docx file (no ZIP directory).");
  const entries = u16(view, eocd + 10);
  let p = u32(view, eocd + 16);
  const decoder = new TextDecoder();
  for (let n = 0; n < entries; n++) {
    if (u32(view, p) !== 0x02014b50) break;
    const method = u16(view, p + 10);
    const compressedSize = u32(view, p + 20);
    const nameLen = u16(view, p + 28);
    const extraLen = u16(view, p + 30);
    const commentLen = u16(view, p + 32);
    const localOffset = u32(view, p + 42);
    const entryName = decoder.decode(zip.subarray(p + 46, p + 46 + nameLen));
    if (entryName === name) {
      const dataStart = localOffset + 30 + u16(view, localOffset + 26) + u16(view, localOffset + 28);
      const raw = zip.subarray(dataStart, dataStart + compressedSize);
      if (method === 0) return raw;
      if (method === 8) return inflateRaw(raw);
      throw new Error(`Unsupported ZIP compression method ${method}.`);
    }
    p += 46 + nameLen + extraLen + commentLen;
  }
  return null;
}

const decodeEntities = (s: string) =>
  s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&amp;/g, "&");

export interface DocxParagraph {
  text: string;
  style?: string;
}

/** Extracts the paragraphs (text and style id, e.g. "Heading1") of a .docx given as base64. */
export async function extractDocxParagraphs(base64: string): Promise<DocxParagraph[]> {
  const xml = await readZipEntry(base64ToBytes(base64), "word/document.xml");
  if (!xml) throw new Error("Not a Word document (word/document.xml is missing).");
  const doc = new TextDecoder().decode(xml);
  const paragraphs: DocxParagraph[] = [];
  for (const m of doc.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)) {
    const p = m[0];
    const style = /<w:pStyle w:val="([^"]+)"/.exec(p)?.[1];
    let text = "";
    for (const t of p.matchAll(/<w:t(?: [^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\/>|<w:br\/>/g)) {
      text += t[0] === "<w:tab/>" ? "\t" : t[0] === "<w:br/>" ? "\n" : decodeEntities(t[1] ?? "");
    }
    paragraphs.push({ text, style });
  }
  return paragraphs;
}
