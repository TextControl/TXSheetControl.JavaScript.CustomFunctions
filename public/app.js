import { commission, freezeReport } from "./models.mjs";
const { Spreadsheet, StreamType } = TXTextControl.TXSheetControl;
const status = document.getElementById("status");
const response = await fetch("/license");
if (!response.ok) throw new Error("Provide your browser license.");
const editor = new Spreadsheet(document.getElementById("sheet"), {
  license: await response.text(),
  fontCatalogURL: "/sheet/fonts/catalog.json",
  fontBaseURL: "/sheet/fonts/",
  locale: "en-US",
  ribbon: { layout: "compact" },
});
await editor.ready;
const sheet = commission(editor.workbook);
function report() {
  status.textContent =
    "Alex: " +
    sheet.cell("D4").displayText +
    " · Total: " +
    sheet.cell("D8").displayText;
}
editor.workbook.onChange(report);
document.getElementById("update").onclick = () =>
  sheet.cell("B4").setValue(16000);
document.getElementById("invalid").onclick = () =>
  sheet.cell("C4").setValue(1.5);
document.getElementById("restore").onclick = () =>
  sheet.cell("C4").setValue(0.05);
report();
document.getElementById("export").onclick = async () => {
  try {
    const bytes = await editor.save(StreamType.SpreadsheetML);
    const url = URL.createObjectURL(new Blob([bytes]));
    Object.assign(document.createElement("a"), {
      href: url,
      download: "custom-functions.xlsx",
    }).click();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    status.textContent = "Workbook exported.";
  } catch (error) {
    status.textContent = error.message;
  }
};
