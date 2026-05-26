const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");
const { convertDocxToMarkdown } = require("../out/converters/docxToMarkdown");
const {
  createTempOutputDirectory,
  imageMimeType,
  normalizePackageEntryPath,
  openOfficeZip,
  parseXml,
  readXml,
  resolvePackagePath,
  sanitizeMermaidText,
  writeFileAtomically
} = require("../out/converters/shared");
const { writeZipFile } = require("./helpers");

test("UT-F05-001: Office relationship targetをパッケージ内の許可rootへ制限する", () => {
  assert.equal(resolvePackagePath("ppt/slides/slide1.xml", "../media/image1.png", "ppt/"), "ppt/media/image1.png");
  assert.equal(resolvePackagePath("xl/workbook.xml", "worksheets/sheet1.xml", "xl/"), "xl/worksheets/sheet1.xml");

  assert.throws(() => resolvePackagePath("xl/workbook.xml", "../../evil.xml", "xl/"), /escapes/);
  assert.throws(() => resolvePackagePath("word/document.xml", "http://example.test/image.png", "word/"), /Unsafe/);
  assert.throws(() => resolvePackagePath("word/document.xml", "/customXml/item1.xml", "word/"), /escapes/);
});

test("UT-F05-002: Office ZIP内の危険なentry名を拒否する", () => {
  assert.throws(() => normalizePackageEntryPath("../evil.txt"), /Unsafe Office package path/);
  assert.throws(() => normalizePackageEntryPath("word/../evil.txt"), /Unsafe Office package path/);

  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "office-to-mdrow-security-"));
  const zipPath = path.join(dir, "safe.docx");
  writeZipFile(zipPath, { "word/document.xml": "<w:document/>" });

  assert.doesNotThrow(() => openOfficeZip(zipPath));
});

test("UT-F05-007: Office ZIP parserは危険なentryと未対応形式を拒否する", () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "office-to-mdrow-security-"));

  const traversalZip = path.join(dir, "traversal.docx");
  writeZipFile(traversalZip, { "../evil.txt": "evil" });
  assert.throws(() => openOfficeZip(traversalZip), /Unsafe Office package path/);

  const unsupportedZip = path.join(dir, "unsupported.docx");
  writeZipFile(unsupportedZip, [{ name: "word/document.xml", content: "", compressionMethod: 99 }]);
  assert.throws(() => openOfficeZip(unsupportedZip), /Unsupported Office ZIP compression method/);

  const encryptedZip = path.join(dir, "encrypted.docx");
  writeZipFile(encryptedZip, [{ name: "word/document.xml", content: "", flags: 0x0801 }]);
  assert.throws(() => openOfficeZip(encryptedZip), /Encrypted Office ZIP entries/);

  const zip64Zip = path.join(dir, "zip64.docx");
  writeZipFile(zip64Zip, [{ name: "word/document.xml", content: "", uncompressedSize: 0xffffffff }]);
  assert.throws(() => openOfficeZip(zip64Zip), /Zip64 Office packages/);
});

test("UT-F05-008: Office ZIP parserはentry数・entry size・XML size上限を拒否する", () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "office-to-mdrow-security-"));

  const tooManyZip = path.join(dir, "too-many.docx");
  writeZipFile(
    tooManyZip,
    Array.from({ length: 5001 }, (_, index) => ({ name: `word/item${index}.xml`, content: "" }))
  );
  assert.throws(() => openOfficeZip(tooManyZip), /too many entries/);

  const hugeEntryZip = path.join(dir, "huge-entry.docx");
  writeZipFile(hugeEntryZip, [{ name: "word/document.xml", content: "", uncompressedSize: 51 * 1024 * 1024 }]);
  assert.throws(() => openOfficeZip(hugeEntryZip), /entry is too large/);

  const hugeXmlZip = path.join(dir, "huge-xml.docx");
  writeZipFile(hugeXmlZip, [{ name: "word/document.xml", content: "", uncompressedSize: 21 * 1024 * 1024 }]);
  const zip = openOfficeZip(hugeXmlZip);
  assert.throws(() => readXml(zip, "word/document.xml"), /entry exceeds size limit/);
});

test("UT-F05-009: XML parserは属性・namespace・CDATA・entityを処理し、DOCTYPEを拒否する", () => {
  const parsed = parseXml(`<?xml version="1.0"?>
<w:document xmlns:w="urn:w" xmlns:r="urn:r">
  <w:p w:rsidR="abc">
    <w:r><w:t xml:space="preserve"> A &amp; B </w:t></w:r>
    <w:r><w:t><![CDATA[C<D]]></w:t></w:r>
    <w:br w:type="page"/>
  </w:p>
</w:document>`);

  const paragraph = parsed.document.p;
  assert.equal(paragraph.rsidR, "abc");
  assert.equal(paragraph.r[0].t["#text"], " A & B ");
  assert.equal(paragraph.r[0].t.space, "preserve");
  assert.equal(paragraph.r[1].t, "C<D");
  assert.equal(paragraph.br.type, "page");
  assert.throws(() => parseXml(`<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><foo/>`), /Unsupported XML/);
});

test("UT-F05-003: 埋め込み画像は安全なraster形式だけを許可する", () => {
  assert.equal(imageMimeType("word/media/image1.png"), "image/png");
  assert.equal(imageMimeType("word/media/image1.jpg"), "image/jpeg");
  assert.equal(imageMimeType("word/media/image1.webp"), "image/webp");
  assert.equal(imageMimeType("word/media/image1.svg"), undefined);
  assert.equal(imageMimeType("word/media/image1.emf"), undefined);
});

test("UT-F05-004: Mermaidテキストは改行・コードフェンス・構文文字を無害化する", () => {
  const sanitized = sanitizeMermaidText("A```\\n%%{init: {}}\\nB-->C: done");

  assert.doesNotMatch(sanitized, /```/);
  assert.doesNotMatch(sanitized, /\n/);
  assert.doesNotMatch(sanitized, /%%/);
  assert.doesNotMatch(sanitized, /-->/);
  assert.match(sanitized, /：/);
});

test("UT-F05-005: シンボリックリンクの出力先を拒否する", () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "office-to-mdrow-security-"));
  const targetDir = path.join(dir, "target-dir");
  const linkedDir = path.join(dir, "linked-dir");
  fs.mkdirSync(targetDir);
  fs.symlinkSync(targetDir, linkedDir, "dir");

  assert.throws(() => createTempOutputDirectory(linkedDir), /symbolic link/);

  const targetFile = path.join(dir, "target.txt");
  const linkedFile = path.join(dir, "linked.txt");
  fs.writeFileSync(targetFile, "keep", "utf8");
  fs.symlinkSync(targetFile, linkedFile);

  assert.throws(() => writeFileAtomically(linkedFile, "overwrite", "utf8"), /symbolic link/);
  assert.equal(fs.readFileSync(targetFile, "utf8"), "keep");
});

test("UT-F05-006: 変換失敗時に既存出力ディレクトリを保持する", async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "office-to-mdrow-security-"));
  const docxPath = path.join(dir, "broken.docx");
  const outputDir = path.join(dir, "broken");
  fs.writeFileSync(docxPath, "not a zip", "utf8");
  fs.mkdirSync(outputDir);
  fs.writeFileSync(path.join(outputDir, "sentinel.txt"), "keep", "utf8");

  await assert.rejects(() => convertDocxToMarkdown(docxPath));
  assert.equal(fs.readFileSync(path.join(outputDir, "sentinel.txt"), "utf8"), "keep");
});
