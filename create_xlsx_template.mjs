import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outPath = path.resolve("C:/Users/user/Desktop/vrew-image-automation/scenes.template.xlsx");

const workbook = Workbook.create();
const sheet = workbook.worksheets.add("Scenes");

sheet.getRange("A1:D4").values = [
  ["dialog_start", "image_path", "start_clip", "end_clip"],
  ["숙종대왕 재위 말년", "scene1.png", 2, 8],
  ["건너면 초가집 서너 채가", "scene2.png", 9, 32],
  ["봄이라 하기엔 바람이", "scene3.png", 33, 43],
];

sheet.getRange("A1:D1").format = {
  fill: { color: "#DCE6F1" },
  font: { bold: true },
  horizontalAlignment: "center",
};

sheet.getRange("A:A").columnWidthPx = 300;
sheet.getRange("B:B").columnWidthPx = 240;
sheet.getRange("C:D").columnWidthPx = 120;
sheet.getRange("A:D").format = {
  verticalAlignment: "middle",
  wrapText: false,
};

sheet.freezePanes.freezeRows(1);

await fs.mkdir(path.dirname(outPath), { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outPath);

console.log(outPath);
