const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const AdmZip = require("adm-zip");
const { XMLParser } = require("fast-xml-parser");
const { convertXlsxToDrawio, convertXlsxToDrawioSplit } = require("../out/converters/xlsxToDrawio");
const { asArray, copyFixture, unitTestDataDir } = require("./helpers");

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "",
  removeNSPrefix: true
});

const testDataDir = unitTestDataDir("UT_F01_excel→drowio変換機能");

function copyTestWorkbook(name) {
  return copyFixture(testDataDir, name, "office-to-mdrow-f01-");
}

async function convertFixture(name) {
  const workbookPath = copyTestWorkbook(name);
  const drawioPath = await convertXlsxToDrawio(workbookPath);
  const xml = fs.readFileSync(drawioPath, "utf8");
  const parsed = parser.parse(xml);
  return { workbookPath, drawioPath, xml, parsed };
}

async function convertFixtureSplit(name) {
  const workbookPath = copyTestWorkbook(name);
  const indexPath = await convertXlsxToDrawioSplit(workbookPath);
  const workbookName = path.parse(workbookPath).name;
  const outputDir = path.join(path.dirname(workbookPath), `${workbookName}_drawio_split`);
  const drawioDir = path.join(outputDir, "drawio");
  const indexMarkdown = fs.readFileSync(indexPath, "utf8");
  const drawioEntries = fs.readdirSync(drawioDir);
  const drawioFiles = fs.readdirSync(drawioDir).filter((entry) => entry.endsWith(".drawio"));
  const drawioSvgFiles = fs.readdirSync(drawioDir).filter((entry) => entry.endsWith(".drawio.svg"));
  return { workbookPath, indexPath, outputDir, drawioDir, indexMarkdown, drawioEntries, drawioFiles, drawioSvgFiles };
}

function workbookSheetNames(workbookPath) {
  const zip = new AdmZip(workbookPath);
  const workbook = parser.parse(zip.readAsText("xl/workbook.xml"));
  return asArray(workbook.workbook?.sheets?.sheet).map((sheet) => String(sheet.name));
}

function diagramNames(parsedDrawio) {
  return asArray(parsedDrawio.mxfile?.diagram).map((diagram) => String(diagram.name));
}

test("UT-F01-001: Draw.io XMLを生成し、XML parseできる", async () => {
  const { drawioPath, parsed } = await convertFixture("UT-F01-001_012.xlsx");

  assert.equal(path.extname(drawioPath), ".drawio");
  assert.equal(fs.existsSync(drawioPath), true);
  assert.equal(parsed.mxfile.host, "app.diagrams.net");
});

test("UT-F01-007: 図形がvertexとして出力される", async () => {
  const { xml } = await convertFixture("UT-F01-007.xlsx");

  const shapeVertices = xml.match(/<mxCell id="shape-[^"]+"[^>]*vertex="1"/g) || [];
  const shapeValues = xml.match(/<mxCell id="shape-[^"]+"[^>]*value="[^"]+"/g) || [];

  assert.ok(shapeVertices.length >= 3, `図形vertex数: ${shapeVertices.length}`);
  assert.ok(shapeValues.length >= 1, "テキスト付き図形が1件以上出力されること");
  assert.ok(xml.length < 5 * 1024 * 1024, `Draw.io XMLサイズ: ${xml.length} bytes`);
});

test("UT-F01-008: 矢印がedgeとして出力され、終端矢印を持つ", async () => {
  const { xml } = await convertFixture("UT-F01-007_008.xlsx");

  const edges = xml.match(/<mxCell id="edge-[^"]+"[^>]*edge="1"/g) || [];

  assert.ok(edges.length >= 1, `edge数: ${edges.length}`);
  assert.match(xml, /endArrow=classic/);
});

test("UT-F01-009: 画像がDraw.io XMLへbase64埋め込みされる", async () => {
  const { xml } = await convertFixture("UT-F01-009.xlsx");

  const imageShapes = xml.match(/shape=image/g) || [];
  const embeddedImages = xml.match(/data:image\//g) || [];

  assert.ok(imageShapes.length >= 2, `画像shape数: ${imageShapes.length}`);
  assert.ok(embeddedImages.length >= 2, `base64画像数: ${embeddedImages.length}`);
});

test("UT-F01-012: 入力シートと同数のdiagramを出力し、diagram名がシート名と一致する", async () => {
  const { workbookPath, parsed } = await convertFixture("UT-F01-001_012.xlsx");

  assert.deepEqual(diagramNames(parsed), workbookSheetNames(workbookPath));
});

test("UT-F01-013: Draw.io splitはリンクMarkdownと表示・編集用.drawio.svgを出力する", async () => {
  const { workbookPath, indexPath, outputDir, drawioDir, indexMarkdown, drawioEntries, drawioFiles, drawioSvgFiles } = await convertFixtureSplit("UT-F01-009.xlsx");

  assert.equal(path.basename(outputDir), `${path.parse(workbookPath).name}_drawio_split`);
  assert.equal(path.basename(indexPath), `${path.parse(workbookPath).name}.drawio.md`);
  assert.equal(fs.existsSync(drawioDir), true);
  assert.deepEqual(drawioEntries.sort(), ["01_オブジェクト.drawio.svg", "02_画像あり.drawio.svg"]);
  assert.deepEqual(drawioFiles.sort(), []);
  assert.deepEqual(drawioSvgFiles.sort(), ["01_オブジェクト.drawio.svg", "02_画像あり.drawio.svg"]);
  assert.match(indexMarkdown, /\[オブジェクト\]\(drawio\/01_%E3%82%AA%E3%83%96%E3%82%B8%E3%82%A7%E3%82%AF%E3%83%88\.drawio\.svg\)/);
  assert.match(indexMarkdown, /!\[オブジェクト\]\(drawio\/01_%E3%82%AA%E3%83%96%E3%82%B8%E3%82%A7%E3%82%AF%E3%83%88\.drawio\.svg\)/);
  assert.match(indexMarkdown, /\[画像あり\]\(drawio\/02_%E7%94%BB%E5%83%8F%E3%81%82%E3%82%8A\.drawio\.svg\)/);
  assert.match(indexMarkdown, /!\[画像あり\]\(drawio\/02_%E7%94%BB%E5%83%8F%E3%81%82%E3%82%8A\.drawio\.svg\)/);

  for (const drawioSvgFile of drawioSvgFiles) {
    const svg = fs.readFileSync(path.join(drawioDir, drawioSvgFile), "utf8");
    const parsed = parser.parse(svg);
    assert.match(parsed.svg.content, /<mxfile host="app.diagrams.net">/);
    const parsedContent = parser.parse(parsed.svg.content);
    assert.equal(asArray(parsedContent.mxfile?.diagram).length, 1);
    assert.match(svg, /<foreignObject|<image|<rect/);
  }
});
