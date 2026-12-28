import { crc32, readZipEntries, readZipEntry } from 'ranuts/utils';
import type { ZipEntry } from 'ranuts/utils';

const STORED = 0;
const DEFLATE = 8;
const UTF8_FLAG = 0x0800;

type Part = { nameBytes: Uint8Array; method: number; crc: number; size: number; data: Uint8Array };

const encoder = new TextEncoder();
const decoder = new TextDecoder();

async function deflateRaw(data: Uint8Array): Promise<Uint8Array | null> {
  if (typeof CompressionStream === 'undefined') return null;
  const stream = new Blob([data as BlobPart]).stream().pipeThrough(new CompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/**
 * An OOXML package opened for a handful of edits.
 *
 * ranuts' `rewriteZip` writes changed entries uncompressed, which is right for
 * bytes handed straight to x2t and wrong for a file the user keeps: a long
 * document.xml would add megabytes to every save. Changed parts are deflated
 * here; untouched ones are copied in their original compressed form.
 */
export class OfficePackage {
  private readonly changes = new Map<string, Uint8Array | null>();

  private constructor(
    private readonly bytes: Uint8Array,
    private readonly entries: Map<string, ZipEntry>,
  ) {}

  static open(bytes: Uint8Array): OfficePackage | null {
    const entries = readZipEntries(bytes).filter((entry) => !entry.directory);
    return entries.length ? new OfficePackage(bytes, new Map(entries.map((entry) => [entry.name, entry]))) : null;
  }

  names(): string[] {
    const names = new Set(this.entries.keys());
    for (const [name, data] of this.changes) {
      if (data) names.add(name);
      else names.delete(name);
    }
    return [...names];
  }

  async read(name: string): Promise<Uint8Array | null> {
    const changed = this.changes.get(name);
    if (changed !== undefined) return changed;
    const entry = this.entries.get(name);
    return entry ? readZipEntry(this.bytes, entry) : null;
  }

  async text(name: string): Promise<string | null> {
    const data = await this.read(name);
    return data && decoder.decode(data);
  }

  write(name: string, data: Uint8Array | string): void {
    this.changes.set(name, typeof data === 'string' ? encoder.encode(data) : data);
  }

  remove(name: string): void {
    this.changes.set(name, null);
  }

  /** Rewrite one XML part, recording a change only when the text actually differs. */
  async edit(name: string, transform: (xml: string) => string): Promise<void> {
    const before = await this.text(name);
    if (before === null) return;
    const after = transform(before);
    if (after !== before) this.write(name, after);
  }

  /** The package as bytes: the original array itself when nothing changed. */
  async save(): Promise<Uint8Array> {
    if (!this.changes.size) return this.bytes;
    const parts: Part[] = [];
    for (const name of this.names()) {
      const changed = this.changes.get(name);
      const entry = this.entries.get(name);
      if (changed) {
        const packed = await deflateRaw(changed);
        const smaller = packed && packed.length < changed.length;
        parts.push({
          nameBytes: encoder.encode(name),
          method: smaller ? DEFLATE : STORED,
          crc: crc32(changed),
          size: changed.length,
          data: smaller ? packed : changed,
        });
      } else if (entry) {
        parts.push({
          nameBytes: entry.nameBytes,
          method: entry.compression,
          crc: entry.crc,
          size: entry.uncompressedSize,
          data: this.bytes.subarray(entry.dataStart, entry.dataStart + entry.compressedSize),
        });
      }
    }
    return writeZip(parts);
  }
}

function writeZip(parts: Part[]): Uint8Array {
  const total = parts.reduce((sum, part) => sum + 76 + part.nameBytes.length * 2 + part.data.length, 22);
  const out = new Uint8Array(total);
  const view = new DataView(out.buffer);
  const offsets: number[] = [];
  let at = 0;

  // The fields local and central headers share, from "version needed" to "name length".
  const common = (offset: number, part: Part): void => {
    view.setUint16(offset, 20, true);
    view.setUint16(offset + 2, UTF8_FLAG, true);
    view.setUint16(offset + 4, part.method, true);
    view.setUint32(offset + 6, 0x00210000, true); // 1980-01-01, as Office itself writes
    view.setUint32(offset + 10, part.crc, true);
    view.setUint32(offset + 14, part.data.length, true);
    view.setUint32(offset + 18, part.size, true);
    view.setUint16(offset + 22, part.nameBytes.length, true);
  };

  for (const part of parts) {
    offsets.push(at);
    view.setUint32(at, 0x04034b50, true);
    common(at + 4, part);
    out.set(part.nameBytes, at + 30);
    out.set(part.data, at + 30 + part.nameBytes.length);
    at += 30 + part.nameBytes.length + part.data.length;
  }
  const directory = at;
  parts.forEach((part, index) => {
    view.setUint32(at, 0x02014b50, true);
    view.setUint16(at + 4, 20, true);
    common(at + 6, part);
    view.setUint32(at + 42, offsets[index], true);
    out.set(part.nameBytes, at + 46);
    at += 46 + part.nameBytes.length;
  });
  view.setUint32(at, 0x06054b50, true);
  view.setUint16(at + 8, parts.length, true);
  view.setUint16(at + 10, parts.length, true);
  view.setUint32(at + 12, at - directory, true);
  view.setUint32(at + 16, directory, true);
  return out;
}
