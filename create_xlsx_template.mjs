import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outPath = path.resolve("C:/Users/user/Desktop/vrew/scenes.template.xlsx");

const workbook = Workbook.create();
const sheet = workbook.worksheets.add("Scenes");

sheet.getRange("A1:B4").values = [
  ["dialog_start", "image_path"],
  ["숙종대왕 재위 말년, 한양 마포나루 어귀에서 강을 하나", "scene1.png"],
  ["건너면 초가집 서너 채가 옹기종기 모여 있는 작은 마을이 있었습니다", "scene2.png"],
  ["봄이라 하기엔 바람이 아직 매섭고, 겨울이라 하기엔 차마 끝", "scene3.png"],
];

sheet.getRange("A1:B1").format = {
  fill: { color: "#DCE6F1" },
  font: { bold: true },
  horizontalAlignment: "center",
};

sheet.getRange("A:A").columnWidthPx = 380;
sheet.getRange("B:B").columnWidthPx = 420;
sheet.getRange("A:B").format = {
  verticalAlignment: "middle",
  wrapText: false,
};

sheet.freezePanes.freezeRows(1);

await fs.mkdir(path.dirname(outPath), { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outPath);

console.log(outPath);
