import * as fs from "fs";
import * as path from "path";
import * as zlib from "zlib";

export type XmlNode = Record<string, any>;
export type OfficeZipEntry = {
  entryName: string;
  isDirectory: boolean;
  compressedSize: number;
  uncompressedSize: number;
  compressionMethod: number;
  crc32: number;
  localHeaderOffset: number;
};

const MAX_PACKAGE_BYTES = 100 * 1024 * 1024;
const MAX_ZIP_ENTRIES = 5000;
const MAX_ENTRY_BYTES = 50 * 1024 * 1024;
const MAX_XML_ENTRY_BYTES = 20 * 1024 * 1024;
const MAX_IMAGE_BYTES = 25 * 1024 * 1024;
const ZIP_EOCD_SIGNATURE = 0x06054b50;
const ZIP_CENTRAL_DIRECTORY_SIGNATURE = 0x02014b50;
const ZIP_LOCAL_FILE_SIGNATURE = 0x04034b50;
const ZIP_MAX_COMMENT_BYTES = 0xffff;
const ZIP_ENCRYPTED_FLAG = 0x0001;

const IMAGE_MIME_BY_EXT: Record<string, string> = {
  ".gif": "image/gif",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".png": "image/png",
  ".webp": "image/webp"
};

export class OfficeZip {
  private readonly data: Buffer;
  private readonly zipEntries: OfficeZipEntry[];
  private readonly entryByName: Map<string, OfficeZipEntry>;

  constructor(filePath: string) {
    this.data = fs.readFileSync(filePath);
    this.zipEntries = parseCentralDirectory(this.data);
    this.entryByName = new Map(this.zipEntries.map((entry) => [entry.entryName, entry]));
  }

  getEntries(): OfficeZipEntry[] {
    return [...this.zipEntries];
  }

  getEntry(name: string): OfficeZipEntry | undefined {
    return this.entryByName.get(name);
  }

  readEntry(entry: OfficeZipEntry, maxBytes: number): Buffer {
    if (entry.uncompressedSize > maxBytes) {
      throw new Error(`Office package entry exceeds size limit: ${entry.entryName}`);
    }
    if (entry.isDirectory) {
      return Buffer.alloc(0);
    }
    assertRange(entry.localHeaderOffset, 30, this.data.length, `Office ZIP local header: ${entry.entryName}`);
    if (this.data.readUInt32LE(entry.localHeaderOffset) !== ZIP_LOCAL_FILE_SIGNATURE) {
      throw new Error(`Invalid Office ZIP local header: ${entry.entryName}`);
    }
    const flags = this.data.readUInt16LE(entry.localHeaderOffset + 6);
    if ((flags & ZIP_ENCRYPTED_FLAG) !== 0) {
      throw new Error(`Encrypted Office ZIP entries are not supported: ${entry.entryName}`);
    }
    const method = this.data.readUInt16LE(entry.localHeaderOffset + 8);
    if (method !== entry.compressionMethod) {
      throw new Error(`Office ZIP entry metadata mismatch: ${entry.entryName}`);
    }
    const nameLength = this.data.readUInt16LE(entry.localHeaderOffset + 26);
    const extraLength = this.data.readUInt16LE(entry.localHeaderOffset + 28);
    const dataOffset = entry.localHeaderOffset + 30 + nameLength + extraLength;
    assertRange(dataOffset, entry.compressedSize, this.data.length, `Office ZIP entry data: ${entry.entryName}`);

    const compressed = this.data.subarray(dataOffset, dataOffset + entry.compressedSize);
    let data: Buffer;
    if (entry.compressionMethod === 0) {
      data = Buffer.from(compressed);
    } else if (entry.compressionMethod === 8) {
      data = zlib.inflateRawSync(compressed, { maxOutputLength: maxBytes + 1 });
    } else {
      throw new Error(`Unsupported Office ZIP compression method: ${entry.entryName}`);
    }

    if (data.length > maxBytes || data.length !== entry.uncompressedSize) {
      throw new Error(`Office package entry exceeds size limit: ${entry.entryName}`);
    }
    if (crc32(data) !== entry.crc32) {
      throw new Error(`Office ZIP entry checksum mismatch: ${entry.entryName}`);
    }
    return data;
  }
}

export function parseXml(text: string): XmlNode {
  return new SimpleXmlParser(text).parse();
}

export function openOfficeZip(filePath: string): OfficeZip {
  const stat = fs.statSync(filePath);
  if (stat.size > MAX_PACKAGE_BYTES) {
    throw new Error(`Office file is too large. Max ${Math.round(MAX_PACKAGE_BYTES / 1024 / 1024)} MB is supported.`);
  }

  const zip = new OfficeZip(filePath);
  const zipEntries = zip.getEntries();
  if (zipEntries.length > MAX_ZIP_ENTRIES) {
    throw new Error(`Office package has too many entries. Max ${MAX_ZIP_ENTRIES} entries are supported.`);
  }

  for (const entry of zipEntries) {
    normalizePackageEntryPath(entry.entryName);
    if (!entry.isDirectory && entry.uncompressedSize > MAX_ENTRY_BYTES) {
      throw new Error(`Office package entry is too large: ${entry.entryName}`);
    }
  }
  return zip;
}

function parseCentralDirectory(data: Buffer): OfficeZipEntry[] {
  const eocdOffset = findEndOfCentralDirectory(data);
  const diskNumber = data.readUInt16LE(eocdOffset + 4);
  const centralDirectoryDisk = data.readUInt16LE(eocdOffset + 6);
  const entriesOnDisk = data.readUInt16LE(eocdOffset + 8);
  const totalEntries = data.readUInt16LE(eocdOffset + 10);
  const centralDirectorySize = data.readUInt32LE(eocdOffset + 12);
  const centralDirectoryOffset = data.readUInt32LE(eocdOffset + 16);

  if (diskNumber !== 0 || centralDirectoryDisk !== 0 || entriesOnDisk !== totalEntries) {
    throw new Error("Multi-disk Office ZIP packages are not supported.");
  }
  if (totalEntries === 0xffff || centralDirectorySize === 0xffffffff || centralDirectoryOffset === 0xffffffff) {
    throw new Error("Zip64 Office packages are not supported.");
  }
  assertRange(centralDirectoryOffset, centralDirectorySize, data.length, "Office ZIP central directory");

  const entries: OfficeZipEntry[] = [];
  let offset = centralDirectoryOffset;
  for (let index = 0; index < totalEntries; index += 1) {
    assertRange(offset, 46, data.length, "Office ZIP central directory entry");
    if (data.readUInt32LE(offset) !== ZIP_CENTRAL_DIRECTORY_SIGNATURE) {
      throw new Error("Invalid Office ZIP central directory.");
    }

    const flags = data.readUInt16LE(offset + 8);
    const compressionMethod = data.readUInt16LE(offset + 10);
    const crc = data.readUInt32LE(offset + 16);
    const compressedSize = data.readUInt32LE(offset + 20);
    const uncompressedSize = data.readUInt32LE(offset + 24);
    const nameLength = data.readUInt16LE(offset + 28);
    const extraLength = data.readUInt16LE(offset + 30);
    const commentLength = data.readUInt16LE(offset + 32);
    const diskStart = data.readUInt16LE(offset + 34);
    const localHeaderOffset = data.readUInt32LE(offset + 42);
    const nextOffset = offset + 46 + nameLength + extraLength + commentLength;
    assertRange(offset + 46, nameLength + extraLength + commentLength, data.length, "Office ZIP central directory entry");

    if ((flags & ZIP_ENCRYPTED_FLAG) !== 0) {
      throw new Error("Encrypted Office ZIP entries are not supported.");
    }
    if (diskStart !== 0) {
      throw new Error("Multi-disk Office ZIP packages are not supported.");
    }
    if (compressionMethod !== 0 && compressionMethod !== 8) {
      throw new Error("Unsupported Office ZIP compression method.");
    }
    if (compressedSize === 0xffffffff || uncompressedSize === 0xffffffff || localHeaderOffset === 0xffffffff) {
      throw new Error("Zip64 Office packages are not supported.");
    }

    const rawName = data.subarray(offset + 46, offset + 46 + nameLength);
    const entryName = decodeZipEntryName(rawName);
    entries.push({
      entryName,
      isDirectory: entryName.endsWith("/"),
      compressedSize,
      uncompressedSize,
      compressionMethod,
      crc32: crc,
      localHeaderOffset
    });
    offset = nextOffset;
  }

  if (offset !== centralDirectoryOffset + centralDirectorySize) {
    throw new Error("Invalid Office ZIP central directory size.");
  }
  return entries;
}

function findEndOfCentralDirectory(data: Buffer): number {
  const minOffset = Math.max(0, data.length - ZIP_MAX_COMMENT_BYTES - 22);
  for (let offset = data.length - 22; offset >= minOffset; offset -= 1) {
    if (data.readUInt32LE(offset) !== ZIP_EOCD_SIGNATURE) {
      continue;
    }
    const commentLength = data.readUInt16LE(offset + 20);
    if (offset + 22 + commentLength === data.length) {
      return offset;
    }
  }
  throw new Error("Invalid Office ZIP package.");
}

function assertRange(offset: number, length: number, total: number, label: string): void {
  if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0 || offset + length > total) {
    throw new Error(`${label} is outside the Office ZIP package.`);
  }
}

function decodeZipEntryName(rawName: Buffer): string {
  return rawName.toString("utf8");
}

const CRC32_TABLE = makeCrc32Table();

function makeCrc32Table(): number[] {
  const table: number[] = [];
  for (let i = 0; i < 256; i += 1) {
    let value = i;
    for (let bit = 0; bit < 8; bit += 1) {
      value = (value & 1) !== 0 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    }
    table[i] = value >>> 0;
  }
  return table;
}

function crc32(data: Buffer): number {
  let crc = 0xffffffff;
  for (const byte of data) {
    crc = CRC32_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

type ParsedXmlElement = {
  name: string;
  attributes: Record<string, string>;
  children: Record<string, any>;
  text: string;
};

class SimpleXmlParser {
  private readonly source: string;
  private index = 0;
  private readonly root: Record<string, any> = {};
  private readonly stack: ParsedXmlElement[] = [];

  constructor(source: string) {
    this.source = source;
  }

  parse(): XmlNode {
    if (/<!\s*(DOCTYPE|ENTITY)\b/i.test(this.source)) {
      throw new Error("Unsupported XML declaration in Office package.");
    }
    while (this.index < this.source.length) {
      if (this.source.startsWith("<!--", this.index)) {
        this.skipUntil("-->");
      } else if (this.source.startsWith("<![CDATA[", this.index)) {
        this.readCdata();
      } else if (this.source.startsWith("<?", this.index)) {
        this.skipUntil("?>");
      } else if (this.source[this.index] === "<") {
        this.readTag();
      } else {
        this.readText();
      }
    }
    if (this.stack.length) {
      throw new Error("Invalid XML: unclosed element.");
    }
    return this.root;
  }

  private skipUntil(marker: string): void {
    const end = this.source.indexOf(marker, this.index + marker.length);
    if (end < 0) {
      throw new Error("Invalid XML package entry.");
    }
    this.index = end + marker.length;
  }

  private readCdata(): void {
    const start = this.index + "<![CDATA[".length;
    const end = this.source.indexOf("]]>", start);
    if (end < 0) {
      throw new Error("Invalid XML CDATA section.");
    }
    this.appendText(this.source.slice(start, end));
    this.index = end + 3;
  }

  private readTag(): void {
    if (this.source.startsWith("</", this.index)) {
      this.readClosingTag();
      return;
    }
    if (this.source.startsWith("<!", this.index)) {
      throw new Error("Unsupported XML declaration in Office package.");
    }
    const end = this.findTagEnd();
    const raw = this.source.slice(this.index + 1, end);
    const tag = parseOpenTag(raw);
    const element: ParsedXmlElement = {
      name: tag.name,
      attributes: tag.attributes,
      children: {},
      text: ""
    };
    this.index = end + 1;
    if (tag.selfClosing) {
      this.addElement(element);
      return;
    }
    this.stack.push(element);
  }

  private readClosingTag(): void {
    const end = this.source.indexOf(">", this.index + 2);
    if (end < 0) {
      throw new Error("Invalid XML closing tag.");
    }
    const name = localName(this.source.slice(this.index + 2, end).trim());
    const element = this.stack.pop();
    if (!element || element.name !== name) {
      throw new Error("Invalid XML: mismatched closing tag.");
    }
    this.index = end + 1;
    this.addElement(element);
  }

  private readText(): void {
    const nextTag = this.source.indexOf("<", this.index);
    const end = nextTag < 0 ? this.source.length : nextTag;
    this.appendText(decodeXmlEntities(this.source.slice(this.index, end)));
    this.index = end;
  }

  private appendText(text: string): void {
    if (!this.stack.length || (!text.trim() && !shouldPreserveWhitespace(this.stack[this.stack.length - 1]))) {
      return;
    }
    this.stack[this.stack.length - 1].text += text;
  }

  private addElement(element: ParsedXmlElement): void {
    const value = elementToValue(element);
    const parent = this.stack[this.stack.length - 1];
    if (parent) {
      addChild(parent.children, element.name, value);
    } else {
      addChild(this.root, element.name, value);
    }
  }

  private findTagEnd(): number {
    let quote: string | undefined;
    for (let i = this.index + 1; i < this.source.length; i += 1) {
      const char = this.source[i];
      if (quote) {
        if (char === quote) {
          quote = undefined;
        }
      } else if (char === "\"" || char === "'") {
        quote = char;
      } else if (char === ">") {
        return i;
      }
    }
    throw new Error("Invalid XML opening tag.");
  }
}

function parseOpenTag(rawTag: string): { name: string; attributes: Record<string, string>; selfClosing: boolean } {
  let raw = rawTag.trim();
  const selfClosing = raw.endsWith("/");
  if (selfClosing) {
    raw = raw.slice(0, -1).trimEnd();
  }
  const nameMatch = raw.match(/^([^\s/>]+)/);
  if (!nameMatch) {
    throw new Error("Invalid XML opening tag.");
  }
  const name = localName(nameMatch[1]);
  const attributes: Record<string, string> = {};
  const attrText = raw.slice(nameMatch[0].length);
  const attrPattern = /([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g;
  let match: RegExpExecArray | null;
  while ((match = attrPattern.exec(attrText)) !== null) {
    const rawName = match[1];
    if (rawName === "xmlns" || rawName.startsWith("xmlns:")) {
      continue;
    }
    attributes[localName(rawName)] = decodeXmlEntities(match[3] ?? match[4] ?? "");
  }
  return { name, attributes, selfClosing };
}

function shouldPreserveWhitespace(element: ParsedXmlElement): boolean {
  return element.name === "t" || element.attributes.space === "preserve";
}

function elementToValue(element: ParsedXmlElement): any {
  const node: Record<string, any> = {
    ...element.children,
    ...element.attributes
  };
  const hasNodeValues = Object.keys(node).length > 0;
  if (element.text.length && hasNodeValues) {
    node["#text"] = element.text;
  }
  if (hasNodeValues) {
    return node;
  }
  return element.text;
}

function addChild(target: Record<string, any>, key: string, value: any): void {
  const existing = target[key];
  if (existing === undefined) {
    target[key] = value;
  } else if (Array.isArray(existing)) {
    existing.push(value);
  } else {
    target[key] = [existing, value];
  }
}

function decodeXmlEntities(value: string): string {
  return value.replace(/&(#x[0-9A-Fa-f]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (match, entity: string) => {
    if (entity === "amp") {
      return "&";
    }
    if (entity === "lt") {
      return "<";
    }
    if (entity === "gt") {
      return ">";
    }
    if (entity === "quot") {
      return "\"";
    }
    if (entity === "apos") {
      return "'";
    }
    if (entity.startsWith("#x")) {
      return String.fromCodePoint(Number.parseInt(entity.slice(2), 16));
    }
    if (entity.startsWith("#")) {
      return String.fromCodePoint(Number.parseInt(entity.slice(1), 10));
    }
    return match;
  });
}

function hiddenTempName(finalPath: string, suffix: string): string {
  const safeName = path.basename(finalPath).replace(/[^A-Za-z0-9._-]/g, "_") || "output";
  return path.join(
    path.dirname(finalPath),
    `.${safeName}.${process.pid}.${Date.now()}.${Math.random().toString(36).slice(2)}.${suffix}`
  );
}

function assertExistingOutputKind(finalPath: string, expectedKind: "file" | "directory"): void {
  if (!fs.existsSync(finalPath)) {
    return;
  }
  const stat = fs.lstatSync(finalPath);
  if (stat.isSymbolicLink()) {
    throw new Error(`Refusing to overwrite symbolic link: ${path.basename(finalPath)}`);
  }
  if (expectedKind === "file" && !stat.isFile()) {
    throw new Error(`Output path exists and is not a file: ${path.basename(finalPath)}`);
  }
  if (expectedKind === "directory" && !stat.isDirectory()) {
    throw new Error(`Output path exists and is not a directory: ${path.basename(finalPath)}`);
  }
}

export function createTempOutputDirectory(finalDir: string): string {
  assertExistingOutputKind(finalDir, "directory");
  return fs.mkdtempSync(hiddenTempName(finalDir, "tmpdir-"));
}

export function replaceOutputPath(tempPath: string, finalPath: string, expectedKind: "file" | "directory"): void {
  assertExistingOutputKind(finalPath, expectedKind);
  const backupPath = fs.existsSync(finalPath) ? hiddenTempName(finalPath, "backup") : undefined;
  if (backupPath) {
    fs.renameSync(finalPath, backupPath);
  }

  try {
    fs.renameSync(tempPath, finalPath);
  } catch (error) {
    if (backupPath && fs.existsSync(backupPath) && !fs.existsSync(finalPath)) {
      fs.renameSync(backupPath, finalPath);
    }
    throw error;
  }

  if (backupPath && fs.existsSync(backupPath)) {
    fs.rmSync(backupPath, { recursive: true, force: true });
  }
}

export function discardTempOutput(tempPath: string): void {
  if (fs.existsSync(tempPath)) {
    fs.rmSync(tempPath, { recursive: true, force: true });
  }
}

export function writeFileAtomically(finalPath: string, data: string | Buffer, encoding?: BufferEncoding): void {
  assertExistingOutputKind(finalPath, "file");
  const tempPath = hiddenTempName(finalPath, "tmpfile");
  if (typeof data === "string") {
    fs.writeFileSync(tempPath, data, encoding || "utf8");
  } else {
    fs.writeFileSync(tempPath, data);
  }
  replaceOutputPath(tempPath, finalPath, "file");
}

function hasUriScheme(value: string): boolean {
  return /^[A-Za-z][A-Za-z0-9+.-]*:/.test(value);
}

function pathSegments(value: string): string[] {
  return value.split("/").filter((segment) => segment.length > 0);
}

export function isExternalRelationshipTarget(target: string | undefined, targetMode?: string): boolean {
  const mode = String(targetMode || "").toLowerCase();
  const value = String(target || "").trim();
  return mode === "external" || hasUriScheme(value);
}

export function normalizePackageEntryPath(name: string): string {
  const normalizedSlashes = String(name || "").replace(/\\/g, "/");
  if (!normalizedSlashes || normalizedSlashes.includes("\0") || normalizedSlashes.startsWith("/") || hasUriScheme(normalizedSlashes)) {
    throw new Error(`Unsafe Office package path: ${name}`);
  }
  if (pathSegments(normalizedSlashes).some((segment) => segment === "." || segment === "..")) {
    throw new Error(`Unsafe Office package path: ${name}`);
  }
  const normalized = path.posix.normalize(normalizedSlashes);
  if (!normalized || normalized === "." || normalized.startsWith("../") || normalized === ".." || path.posix.isAbsolute(normalized)) {
    throw new Error(`Unsafe Office package path: ${name}`);
  }
  return normalized;
}

function assertPackagePathInRoot(name: string, allowedRoot: string | undefined): void {
  if (!allowedRoot) {
    return;
  }
  const root = normalizePackageEntryPath(allowedRoot).replace(/\/?$/, "/");
  if (name !== root.slice(0, -1) && !name.startsWith(root)) {
    throw new Error(`Office package path escapes expected root: ${name}`);
  }
}

export function resolvePackagePath(baseFile: string, target: string, allowedRoot?: string): string {
  const base = normalizePackageEntryPath(baseFile);
  const normalizedTarget = String(target || "").replace(/\\/g, "/");
  if (!normalizedTarget || normalizedTarget.includes("\0") || hasUriScheme(normalizedTarget)) {
    throw new Error(`Unsafe Office relationship target: ${target}`);
  }

  const joined = normalizedTarget.startsWith("/")
    ? normalizedTarget.replace(/^\/+/, "")
    : path.posix.join(path.posix.dirname(base), normalizedTarget);
  const resolved = path.posix.normalize(joined);
  if (!resolved || resolved === "." || resolved.startsWith("../") || resolved === ".." || path.posix.isAbsolute(resolved)) {
    throw new Error(`Office relationship target escapes package root: ${target}`);
  }
  assertPackagePathInRoot(resolved, allowedRoot);
  return resolved;
}

function entryData(zip: OfficeZip, entry: OfficeZipEntry, maxBytes: number): Buffer {
  return zip.readEntry(entry, maxBytes);
}

export function readXml(zip: OfficeZip, name: string): XmlNode {
  const entryName = normalizePackageEntryPath(name);
  const entry = zip.getEntry(entryName);
  if (!entry) {
    throw new Error(`Office package entry not found: ${entryName}`);
  }
  return parseXml(entryData(zip, entry, MAX_XML_ENTRY_BYTES).toString("utf8"));
}

export function readText(zip: OfficeZip, name: string): string {
  const entryName = normalizePackageEntryPath(name);
  const entry = zip.getEntry(entryName);
  if (!entry) {
    throw new Error(`Office package entry not found: ${entryName}`);
  }
  return entryData(zip, entry, MAX_XML_ENTRY_BYTES).toString("utf8");
}

export function readBuffer(zip: OfficeZip, name: string, maxBytes = MAX_ENTRY_BYTES): Buffer {
  const entryName = normalizePackageEntryPath(name);
  const entry = zip.getEntry(entryName);
  if (!entry) {
    throw new Error(`Office package entry not found: ${entryName}`);
  }
  return entryData(zip, entry, maxBytes);
}

export function hasEntry(zip: OfficeZip, name: string): boolean {
  try {
    return Boolean(zip.getEntry(normalizePackageEntryPath(name)));
  } catch {
    return false;
  }
}

export function entries(zip: OfficeZip): string[] {
  return zip.getEntries().map((entry) => normalizePackageEntryPath(entry.entryName));
}

export function asArray<T>(value: T | T[] | undefined | null): T[] {
  if (value === undefined || value === null) {
    return [];
  }
  return Array.isArray(value) ? value : [value];
}

export function first<T = any>(node: XmlNode | undefined, key: string): T | undefined {
  if (!node) {
    return undefined;
  }
  return asArray<T>(node[key])[0];
}

export function localName(tag: string): string {
  return tag.includes(":") ? tag.split(":").pop() || tag : tag;
}

export function childEntries(node: any): Array<[string, any]> {
  if (!node || typeof node !== "object") {
    return [];
  }
  const attributeKeys = new Set([
    "val",
    "space",
    "id",
    "embed",
    "link",
    "name",
    "descr",
    "cx",
    "cy",
    "Target",
    "TargetMode",
    "Type",
    "Id",
    "idx",
    "uri",
    "styleId",
    "styleID",
    "ilvl",
    "abstractNumId",
    "numId",
    "ascii",
    "eastAsia",
    "hAnsi",
    "cs",
    "hint",
    "type",
    "rsidR",
    "rsidRPr",
    "rsidRDefault",
    "rsidP",
    "paraId",
    "textId"
  ]);
  return Object.entries(node).filter(([key]) => !key.startsWith("#") && key !== ":@" && !attributeKeys.has(key));
}

export function findAll(node: any, key: string): any[] {
  const found: any[] = [];
  const visit = (current: any) => {
    if (!current || typeof current !== "object") {
      return;
    }
    for (const [childKey, value] of childEntries(current)) {
      if (childKey === key) {
        found.push(...asArray(value));
      }
      for (const item of asArray(value)) {
        visit(item);
      }
    }
  };
  visit(node);
  return found;
}

export function textContent(node: any): string {
  if (node === undefined || node === null) {
    return "";
  }
  if (typeof node === "string" || typeof node === "number" || typeof node === "boolean") {
    return String(node);
  }
  if (Array.isArray(node)) {
    return node.map(textContent).join("");
  }
  let text = typeof node["#text"] === "string" ? node["#text"] : "";
  for (const [, value] of childEntries(node)) {
    text += textContent(value);
  }
  return text;
}

export function xmlEscape(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

export function quoteAttr(value: string): string {
  return `"${xmlEscape(value).replace(/"/g, "&quot;")}"`;
}

export function imageMimeType(packagePath: string): string | undefined {
  return IMAGE_MIME_BY_EXT[path.posix.extname(packagePath).toLowerCase()];
}

export function readImage(zip: OfficeZip, packagePath: string): { data: Buffer; mime: string } | undefined {
  const entryName = normalizePackageEntryPath(packagePath);
  const mime = imageMimeType(entryName);
  if (!mime) {
    return undefined;
  }
  return {
    data: readBuffer(zip, entryName, MAX_IMAGE_BYTES),
    mime
  };
}

export function sanitizeMermaidText(value: string, fallback = "message"): string {
  const sanitized = String(value || "")
    .replace(/[\r\n\t]+/g, " ")
    .replace(/[`$]/g, "'")
    .replace(/[%{}[\]<>|]/g, " ")
    .replace(/-{2,}|={2,}|-{1,}>|<-{1,}/g, " ")
    .replace(/:/g, "：")
    .replace(/;/g, "；")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 120);
  return sanitized || fallback;
}

export function round(value: number, digits = 2): number {
  const factor = 10 ** digits;
  return Math.round(value * factor) / factor;
}
