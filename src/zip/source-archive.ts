import { crc32 } from "./crc32";
import { inflateRaw } from "./inflate";
import { ArchiveRefused } from "../exceptions";
import { checkTags } from "./tag-limit";
import { XmlBudget } from "./xml-budget";
export interface ArchiveLimits {
  maxArchiveBytes?: number;
  maxEntries?: number;
  maxPartBytes?: number;
  maxExpandedBytes?: number;
  maxCompressionRatio?: number;
  /** Attributes of one XML element, namespace declarations included. Default 256. */
  maxAttributes?: number;
  /** The namespace declarations in scope, added up over the elements and attributes of a file. Default 250,000,000. */
  maxNamespaceLookups?: number;
  /** XML elements outside style metadata, across unique parts. Default 2,000,000. */
  maxStructureElements?: number;
  /** Style, numbering, font and theme elements. Default 100,000. */
  maxStyles?: number;
  /** Attributes across unique XML parts, namespaces included. Default 2,500,000. */
  maxTotalAttributes?: number;
  /** Model-bearing XML elements (paragraphs, runs, cells and ODF equivalents). Default 400,000. */
  maxModelElements?: number;
}
export const DEFAULT_ARCHIVE_LIMITS: Readonly<Required<ArchiveLimits>> = Object.freeze({
  maxArchiveBytes: 67108864, maxEntries: 16384, maxPartBytes: 67108864,
  maxExpandedBytes: 268435456, maxCompressionRatio: 1000,
  maxAttributes: 256, maxNamespaceLookups: 250000000,
  maxStructureElements: 2000000, maxStyles: 100000, maxTotalAttributes: 2500000, maxModelElements: 400000,
});
/** The limits on the XML of a package that `read()`, `toBytes()` and `convertTemplate()` take. */
export type XmlLimits = Pick<ArchiveLimits, "maxAttributes" | "maxNamespaceLookups" | "maxStructureElements" | "maxStyles" | "maxTotalAttributes" | "maxModelElements">;
/** Those among a caller's options. */
export function xmlLimits(options: XmlLimits = {}): XmlLimits {
  const limits: XmlLimits = {};
  for (const key of ["maxAttributes", "maxNamespaceLookups", "maxStructureElements", "maxStyles", "maxTotalAttributes", "maxModelElements"] as const) {
    if (options[key] !== undefined) limits[key] = options[key];
  }
  return limits;
}

/** Only archive settings, without the reader's other options. */
export function archiveLimits(options: ArchiveLimits = {}): ArchiveLimits {
  const limits: ArchiveLimits = {};
  for (const key of Object.keys(DEFAULT_ARCHIVE_LIMITS) as Array<keyof ArchiveLimits>) {
    if (options[key] !== undefined) limits[key] = options[key];
  }
  return limits;
}

type Part = { name: string; method: number; crc: number; size: number; compressed: number; start: number } & ArchiveEntry;

/**
 * A verified member: where its local record starts and ends in `toBytes()`
 * (data descriptor included) and where its central record sits. Lets a caller
 * copy a member as raw bytes, which keeps it byte-identical without re-encoding.
 */
export interface ArchiveEntry {
  name: string;
  size: number;
  crc: number;
  local: number;
  finish: number;
  central: number;
  centralLength: number;
  flags: number;
  method: number;
  localExtra: number;
}
const corrupt = (): never => { throw new ArchiveRefused("archive_corrupt"); };

/** @internal Bounded, immutable reader source. No extraction or network. */
export class SourceArchive {
  private constructor(
    private readonly original: Uint8Array,
    private readonly parts: Map<string, Uint8Array>,
    private readonly records: ArchiveEntry[] = [],
    private readonly archiveComment: Uint8Array = new Uint8Array(),
    private readonly limits: Readonly<Required<ArchiveLimits>> = DEFAULT_ARCHIVE_LIMITS,
  ) {}

  /** The parts `read()` has checked. */
  private readonly checked = new Set<string>();
  /** Their namespace lookups together. */
  private lookups = 0;
  private budget?: XmlBudget;

  static open(input: Uint8Array, options: ArchiveLimits = {}): SourceArchive {
    for (const [key, value] of Object.entries(options)) {
      if (!Object.prototype.hasOwnProperty.call(DEFAULT_ARCHIVE_LIMITS, key) || !Number.isSafeInteger(value) || value < 1) throw new ArchiveRefused("archive_limits");
    }
    const limits = { ...DEFAULT_ARCHIVE_LIMITS, ...options };
    if (input.length > limits.maxArchiveBytes) throw new ArchiveRefused("archive_limit", "maxArchiveBytes", limits.maxArchiveBytes, input.length);
    const bytes = input.slice();
    const [records, comment] = index(bytes, limits);
    const parts = new Map<string, Uint8Array>();
    for (const record of records) {
      const compressed = bytes.subarray(record.start, record.start + record.compressed);
      let payload: Uint8Array;
      try {
        // A forged declared size cannot induce an unbounded inflater allocation.
        payload = record.method === 0 ? compressed.slice() : inflateRaw(compressed, record.size + 1);
      } catch { throw new ArchiveRefused("archive_corrupt"); }
      if (payload.length !== record.size || crc32(payload) !== record.crc) corrupt();
      parts.set(record.name, payload);
    }
    const entries: ArchiveEntry[] = records.map(({ name, size, crc, local, finish, central, centralLength, flags, method, localExtra }) =>
      ({ name, size, crc, local, finish, central, centralLength, flags, method, localExtra }));
    return new SourceArchive(bytes, parts, entries, comment, limits);
  }

  names(): string[] { return [...this.parts.keys()]; }
  /** A part to be parsed as XML, or null when there is none. Refused past `maxAttributes` or `maxNamespaceLookups`. */
  read(name: string): Uint8Array | null {
    const part = this.parts.get(name);
    if (part !== undefined && !this.checked.has(name)) {
      this.lookups = checkTags(part, this.limits.maxAttributes, this.limits.maxNamespaceLookups, this.lookups);
      (this.budget ??= new XmlBudget(this.limits)).check(part, name);
      this.checked.add(name);
    }
    return this.raw(name);
  }
  /** A part that nothing parses, such as a picture. */
  raw(name: string): Uint8Array | null { return this.parts.get(name)?.slice() ?? null; }
  toBytes(): Uint8Array { return this.original.slice(); }
  /** Verified member records in central-directory order. */
  entries(): ArchiveEntry[] { return this.records.map((entry) => ({ ...entry })); }
  /** The archive comment, verbatim. */
  comment(): Uint8Array { return this.archiveComment.slice(); }
}

function index(bytes: Uint8Array, limits: Required<ArchiveLimits>): [Part[], Uint8Array] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const bounds = (at: number, size: number, end = bytes.length): void => {
    if (!Number.isSafeInteger(at) || !Number.isSafeInteger(size) || at < 0 || size < 0 || at + size > end || at + size > bytes.length) corrupt();
  };
  const u16 = (at: number): number => { bounds(at, 2); return view.getUint16(at, true); };
  const u32 = (at: number): number => { bounds(at, 4); return view.getUint32(at, true); };
  const u64 = (at: number): number => {
    const low = u32(at), high = u32(at + 4);
    if (high > 0x1fffff) corrupt(); // Never round a wide value into a small offset or size.
    return low + high * 4294967296;
  };
  const same64 = (at: number, value: number): boolean =>
    u32(at) === value % 4294967296 && u32(at + 4) === Math.floor(value / 4294967296);
  let end = -1;
  for (let at = bytes.length - 22; at >= Math.max(0, bytes.length - 65557); at--) {
    if (u32(at) === 0x06054b50 && at + 22 + u16(at + 20) === bytes.length
      && (u32(at + 16) + u32(at + 12) === at || (at >= 20 && u32(at - 20) === 0x07064b50))) {
      end = at; break;
    }
  }
  if (end === -1) corrupt();
  let count = u16(end + 10), directorySize = u32(end + 12), directory = u32(end + 16), directoryEnd = end;
  if (u16(end + 4) !== 0 || u16(end + 6) !== 0) throw new ArchiveRefused("archive_unsupported");
  if (end >= 20 && u32(end - 20) === 0x07064b50) {
    const locator = end - 20;
    if (u32(locator + 4) !== 0 || u32(locator + 16) !== 1) throw new ArchiveRefused("archive_unsupported");
    const record = u64(locator + 8);
    bounds(record, 56, locator);
    const length = u64(record + 4);
    if (u32(record) !== 0x06064b50 || length < 44 || record + 12 + length !== locator) corrupt();
    if (u16(record + 14) > 45 || u32(record + 16) !== 0 || u32(record + 20) !== 0) throw new ArchiveRefused("archive_unsupported");
    const actual = [u64(record + 24), u64(record + 32), u64(record + 40), u64(record + 48)];
    [u16(end + 8), count, directorySize, directory].forEach((value, i) => {
      if (value !== (i < 2 ? 0xffff : 0xffffffff) && value !== actual[i]) corrupt();
    });
    if (actual[0] !== actual[1] || actual[3]! + actual[2]! !== record) corrupt();
    count = actual[1]!; directorySize = actual[2]!; directory = actual[3]!; directoryEnd = record;
  } else if (u16(end + 8) !== count || count === 0xffff || directorySize === 0xffffffff
    || directory === 0xffffffff || directory + directorySize !== end) corrupt();
  if (count > limits.maxEntries) throw new ArchiveRefused("archive_limit", "maxEntries", limits.maxEntries, count);
  if (directoryEnd - directory < count * 46) corrupt();
  const records: Part[] = [], seen = new Set<string>(), regions: [number, number][] = [];
  let at = directory, expanded = 0;
  const extra = (start: number, length: number): [number, number] | null => {
    const finish = start + length;
    let zip64: [number, number] | null = null;
    while (start < finish) {
      bounds(start, 4, finish);
      const id = u16(start), size = u16(start + 2);
      bounds(start + 4, size, finish);
      if (id === 0x9901) throw new ArchiveRefused("archive_unsupported");
      if (id === 1) {
        if (zip64 !== null) corrupt();
        zip64 = [start + 4, size];
      }
      start += 4 + size;
    }
    return zip64;
  };
  for (let i = 0; i < count; i++) {
    bounds(at, 46, directoryEnd);
    if (u32(at) !== 0x02014b50) corrupt();
    const version = u16(at + 6), flags = u16(at + 8), method = u16(at + 10), crc = u32(at + 16);
    const nameLength = u16(at + 28), extraLength = u16(at + 30), commentLength = u16(at + 32);
    if ((flags & ~0x080e) !== 0 || ![0, 8].includes(method) || (method === 0 && (flags & 6) !== 0) || version > 45) throw new ArchiveRefused("archive_unsupported");
    bounds(at + 46, nameLength + extraLength + commentLength, directoryEnd);
    const name = partName(bytes.subarray(at + 46, at + 46 + nameLength), flags);
    if (seen.has(name)) throw new ArchiveRefused("archive_duplicate");
    seen.add(name);
    const central64 = extra(at + 46 + nameLength, extraLength);
    const values = [u32(at + 24), u32(at + 20), u32(at + 42), u16(at + 34)];
    let offset = 0;
    for (let key = 0; key < values.length; key++) {
      if (values[key] === (key === 3 ? 0xffff : 0xffffffff)) {
        if (central64 === null || version < 45) corrupt();
        const width = key === 3 ? 4 : 8;
        bounds(central64![0] + offset, width, central64![0] + central64![1]);
        values[key] = width === 4 ? u32(central64![0] + offset) : u64(central64![0] + offset);
        offset += width;
      }
    }
    if (central64 !== null && offset !== central64[1]) corrupt();
    const [size, compressed, local, disk] = values as [number, number, number, number];
    if (disk !== 0) throw new ArchiveRefused("archive_unsupported");
    expanded += size;
    if (!Number.isSafeInteger(expanded)) corrupt();
    if (size > limits.maxPartBytes) throw new ArchiveRefused("archive_limit", "maxPartBytes", limits.maxPartBytes, size);
    if (expanded > limits.maxExpandedBytes) throw new ArchiveRefused("archive_limit", "maxExpandedBytes", limits.maxExpandedBytes, expanded);
    if (size > Math.max(1, compressed) * limits.maxCompressionRatio) throw new ArchiveRefused("archive_limit", "maxCompressionRatio", limits.maxCompressionRatio, Math.ceil(size / Math.max(1, compressed)));
    if (method === 0 && compressed !== size) corrupt();
    bounds(local, 30, directory);
    if (u32(local) !== 0x04034b50 || u16(local + 4) !== version || u16(local + 6) !== flags || u16(local + 8) !== method) corrupt();
    const localName = u16(local + 26), localExtra = u16(local + 28);
    const start = local + 30 + localName + localExtra;
    bounds(local + 30, localName + localExtra + compressed, directory);
    const rawName = bytes.subarray(local + 30, local + 30 + localName);
    const centralName = bytes.subarray(at + 46, at + 46 + nameLength);
    if (rawName.length !== centralName.length || !rawName.every((byte, pos) => byte === centralName[pos])) corrupt();
    const local64 = extra(local + 30 + localName, localExtra);
    if (local64 !== null && (local64[1] !== 16 || version < 45)) corrupt();
    const streamed = (flags & 8) !== 0;
    for (const [field, expected] of [[14, crc], [18, compressed], [22, size]] as const) {
      let value = u32(local + field);
      if (field !== 14 && value === 0xffffffff) {
        if (local64 === null) corrupt();
        value = u64(local64![0] + (field === 22 ? 0 : 8));
      }
      if (value !== expected && !(streamed && value === 0)) corrupt();
    }
    if (local64 !== null) {
      for (const [field, expected] of [[0, size], [8, compressed]] as const) {
        const value = u64(local64[0] + field);
        if (value !== expected && !(streamed && value === 0)) corrupt();
      }
    }
    let finish = start + compressed;
    if (streamed) {
      const wide = local64 !== null || central64 !== null, length = wide ? 20 : 12;
      let found = false;
      for (const prefix of [0, 4]) {
        if (finish + prefix + length <= directory && (prefix === 0 || u32(finish) === 0x08074b50)
          && u32(finish + prefix) === crc
          && (wide ? same64(finish + prefix + 4, compressed) : u32(finish + prefix + 4) === compressed)
          && (wide ? same64(finish + prefix + 12, size) : u32(finish + prefix + 8) === size)) {
          finish += prefix + length; found = true; break;
        }
      }
      if (!found) corrupt();
    }
    records.push({ name, method, crc, size, compressed, start, local, finish, central: at,
      centralLength: 46 + nameLength + extraLength + commentLength, flags, localExtra });
    regions.push([local, finish]);
    at += 46 + nameLength + extraLength + commentLength;
  }
  if (at !== directoryEnd) corrupt();
  regions.sort((a, b) => a[0] - b[0]);
  let previous = 0;
  for (const [start, finish] of regions) { if (start < previous) corrupt(); previous = finish; }
  return [records, bytes.slice(end + 22, end + 22 + u16(end + 20))];
}

function partName(bytes: Uint8Array, flags: number): string {
  let name: string;
  try { name = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(bytes); }
  catch { throw new ArchiveRefused("archive_path"); }
  if (name === "" || name.startsWith("/") || name.includes(String.fromCharCode(92)) || name.includes(":")) throw new ArchiveRefused("archive_path");
  for (const byte of bytes) {
    if (byte < 32 || byte === 127) throw new ArchiveRefused("archive_path");
    if (byte > 127 && (flags & 0x0800) === 0) throw new ArchiveRefused("archive_unsupported");
  }
  const parts = (name.endsWith("/") ? name.slice(0, -1) : name).split("/");
  if (parts.some(part => part === "" || part === "." || part === "..")) throw new ArchiveRefused("archive_path");
  return name;
}
