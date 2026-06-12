import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const sourcePath = "/Users/renatooliveira/Library/CloudStorage/OneDrive-Pessoal/Ventresqui Consultoria em Bioprocessos/P&D - Ventresqui/Velocidade agitação.xlsx";
const input = await FileBlob.load(sourcePath);
const workbook = await SpreadsheetFile.importXlsx(input);

const overview = await workbook.inspect({
  kind: "workbook,sheet,table,region",
  maxChars: 12000,
  tableMaxRows: 12,
  tableMaxCols: 12,
  tableMaxCellChars: 120,
});
console.log(overview.ndjson);

const formulas = await workbook.inspect({
  kind: "formula",
  options: { maxResults: 80 },
  maxChars: 8000,
});
console.log(formulas.ndjson);
