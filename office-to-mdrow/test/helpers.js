const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");

const projectRoot = path.resolve(__dirname, "..");
const repoRoot = path.resolve(projectRoot, "..");

function unitTestDataDir(featureDirName) {
  return path.join(
    repoRoot,
    "doc",
    "30.developAndTest",
    "01.unitTest",
    featureDirName,
    "testData"
  );
}

function copyFixture(testDataDir, fixtureName, tempPrefix) {
  const source = path.join(testDataDir, fixtureName);
  const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), tempPrefix));
  const copied = path.join(tempDir, fixtureName);
  fs.copyFileSync(source, copied);
  return copied;
}

function asArray(value) {
  if (value === undefined || value === null) {
    return [];
  }
  return Array.isArray(value) ? value : [value];
}

const CRC32_TABLE = makeCrc32Table();

function makeCrc32Table() {
  const table = [];
  for (let i = 0; i < 256; i += 1) {
    let value = i;
    for (let bit = 0; bit < 8; bit += 1) {
      value = (value & 1) !== 0 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    }
    table[i] = value >>> 0;
  }
  return table;
}

function crc32(data) {
  let crc = 0xffffffff;
  for (const byte of data) {
    crc = CRC32_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function u32(value) {
  return Math.min(Number(value), 0xffffffff) >>> 0;
}

function zipEntrySpecs(entries) {
  if (Array.isArray(entries)) {
    return entries;
  }
  return Object.entries(entries).map(([name, content]) => ({ name, content }));
}

function createZipBuffer(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const spec of zipEntrySpecs(entries)) {
    const name = String(spec.name);
    const content = Buffer.isBuffer(spec.content) ? spec.content : Buffer.from(String(spec.content ?? ""));
    const nameBytes = Buffer.from(name, "utf8");
    const flags = spec.flags ?? 0x0800;
    const method = spec.compressionMethod ?? 0;
    const checksum = spec.crc32 ?? crc32(content);
    const compressedSize = spec.compressedSize ?? content.length;
    const uncompressedSize = spec.uncompressedSize ?? content.length;

    const localHeader = Buffer.alloc(30);
    localHeader.writeUInt32LE(0x04034b50, 0);
    localHeader.writeUInt16LE(20, 4);
    localHeader.writeUInt16LE(flags, 6);
    localHeader.writeUInt16LE(method, 8);
    localHeader.writeUInt32LE(0, 10);
    localHeader.writeUInt32LE(checksum, 14);
    localHeader.writeUInt32LE(u32(compressedSize), 18);
    localHeader.writeUInt32LE(u32(uncompressedSize), 22);
    localHeader.writeUInt16LE(nameBytes.length, 26);
    localHeader.writeUInt16LE(0, 28);
    localParts.push(localHeader, nameBytes, content);

    const centralHeader = Buffer.alloc(46);
    centralHeader.writeUInt32LE(0x02014b50, 0);
    centralHeader.writeUInt16LE(20, 4);
    centralHeader.writeUInt16LE(20, 6);
    centralHeader.writeUInt16LE(flags, 8);
    centralHeader.writeUInt16LE(method, 10);
    centralHeader.writeUInt32LE(0, 12);
    centralHeader.writeUInt32LE(checksum, 16);
    centralHeader.writeUInt32LE(u32(compressedSize), 20);
    centralHeader.writeUInt32LE(u32(uncompressedSize), 24);
    centralHeader.writeUInt16LE(nameBytes.length, 28);
    centralHeader.writeUInt16LE(0, 30);
    centralHeader.writeUInt16LE(0, 32);
    centralHeader.writeUInt16LE(0, 34);
    centralHeader.writeUInt16LE(0, 36);
    centralHeader.writeUInt32LE(0, 38);
    centralHeader.writeUInt32LE(u32(spec.localHeaderOffset ?? offset), 42);
    centralParts.push(centralHeader, nameBytes);

    offset += localHeader.length + nameBytes.length + content.length;
  }

  const centralDirectory = Buffer.concat(centralParts);
  const localFiles = Buffer.concat(localParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(zipEntrySpecs(entries).length, 8);
  eocd.writeUInt16LE(zipEntrySpecs(entries).length, 10);
  eocd.writeUInt32LE(centralDirectory.length, 12);
  eocd.writeUInt32LE(localFiles.length, 16);
  eocd.writeUInt16LE(0, 20);
  return Buffer.concat([localFiles, centralDirectory, eocd]);
}

function writeZipFile(filePath, entries) {
  fs.writeFileSync(filePath, createZipBuffer(entries));
}

module.exports = {
  asArray,
  createZipBuffer,
  copyFixture,
  projectRoot,
  repoRoot,
  unitTestDataDir,
  writeZipFile
};
