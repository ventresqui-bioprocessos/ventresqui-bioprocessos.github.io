import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "../outputs";
const outputPath = `${outputDir}/modelo_scaleup_biorreator_STR.xlsx`;

const wb = Workbook.create();

const colors = {
  navy: "#17324D",
  teal: "#0E6F72",
  green: "#5B8C5A",
  amber: "#D9A441",
  paleBlue: "#EAF3F7",
  paleGreen: "#EAF4EA",
  paleAmber: "#FFF5DB",
  light: "#F7FAFC",
  grid: "#D7E0E7",
  text: "#1F2933",
  white: "#FFFFFF",
};

function styleTitle(sheet, range, title) {
  const r = sheet.getRange(range);
  const cols = countCols(range);
  r.values = [Array.from({ length: cols }, (_, i) => (i === 0 ? title : ""))];
  r.format.fill = { color: colors.paleBlue };
  r.format.font = { bold: true, color: colors.text, size: 16 };
  r.format.horizontalAlignment = "Left";
  r.format.verticalAlignment = "Center";
  r.format.rowHeightPx = 34;
}

function section(sheet, range, label, fill = colors.teal) {
  const r = sheet.getRange(range);
  const cols = countCols(range);
  r.values = [Array.from({ length: cols }, (_, i) => (i === 0 ? label : ""))];
  r.format.fill = { color: colors.paleGreen };
  r.format.font = { bold: true, color: colors.text };
  r.format.horizontalAlignment = "Left";
  r.format.borders = { preset: "outside", style: "thin", color: colors.grid };
}

function colToNum(col) {
  return [...col].reduce((acc, ch) => acc * 26 + ch.charCodeAt(0) - 64, 0);
}

function countCols(range) {
  const [start, end = start] = range.split(":");
  const startCol = start.match(/[A-Z]+/i)[0].toUpperCase();
  const endCol = end.match(/[A-Z]+/i)[0].toUpperCase();
  return colToNum(endCol) - colToNum(startCol) + 1;
}

function header(range) {
  range.format.fill = { color: colors.paleBlue };
  range.format.font = { bold: true, color: colors.text };
  range.format.borders = { preset: "all", style: "thin", color: colors.grid };
  range.format.wrapText = true;
  range.format.horizontalAlignment = "Center";
  range.format.verticalAlignment = "Center";
}

function body(range, fill = colors.white) {
  range.format.fill = { color: fill };
  range.format.font = { color: colors.text };
  range.format.borders = { preset: "all", style: "thin", color: colors.grid };
  range.format.verticalAlignment = "Center";
}

function setColWidths(sheet, widths) {
  widths.forEach((width, i) => {
    sheet.getRangeByIndexes(0, i, 1, 1).format.columnWidthPx = width;
  });
}

function freezeTop(sheet, rows = 1) {
  try {
    sheet.freezePanes.freezeRows(rows);
  } catch {
    // Rendering/export still works if a viewer ignores panes.
  }
}

const resumo = wb.worksheets.add("Resumo");
const inputs = wb.worksheets.add("Inputs");
const modelo = wb.worksheets.add("Modelo");
const sens = wb.worksheets.add("Sensibilidade");
const checks = wb.worksheets.add("Checks");
const fontes = wb.worksheets.add("Fontes");

for (const sheet of [resumo, inputs, modelo, sens, checks, fontes]) {
  sheet.showGridLines = false;
}

// Inputs
styleTitle(inputs, "A1:F1", "Modelo de scale-up STR para cultivo agitado de microrganismos");
section(inputs, "A3:F3", "Premissas editaveis");
inputs.getRange("A4:D29").values = [
  ["Parametro", "Valor", "Unidade", "Fonte / uso"],
  ["Aeracao especifica constante", 1.1, "VVM", "Tabela 4 da tese; altere se desejar outro setpoint"],
  ["KLa alvo", 0.00707, "s^-1", "Tabela 8 / resumo RIUT"],
  ["Vtip alvo", 374.88, "cm/s", "Tabela 8; proxy para cisalhamento"],
  ["Densidade do caldo", 995.61, "kg/m3", "Agua a 30 C, Tabela 6"],
  ["Viscosidade dinamica", 0.0007879, "kg/(m.s)", "Agua a 30 C, Tabela 6"],
  ["O2 saturacao C*", 7.57, "mg/L", "Tabela 7"],
  ["O2 dissolvido C", 2.27, "mg/L", "30% de C*, Tabela 7"],
  ["Tempo de mistura ref.", 0.06, "s", "Tabela 8"],
  ["HL/HT", 0.8, "-", "Tabela 5"],
  ["HT/DT", 1.83, "-", "Tabela 5"],
  ["Da/DT", 0.33, "-", "Tabela 5"],
  ["Db/DT", 0.1, "-", "Tabela 5"],
  ["Np impelidor Rushton", 5, "-", "Secao 4.2.2"],
  ["Np impelidor orelha de elefante", 2.25, "-", "Secao 4.2.2"],
  ["Np total", null, "-", "Soma dos impelidores"],
  ["RPM bancada", 265, "rpm", "Tabela 4"],
  ["N bancada, modo tese", null, "rad/s usado como RPS", "N = 2*PI()*rpm/60"],
  ["Volume util bancada", 2, "L", "Tabela 4"],
  ["DT bancada", 0.127, "m", "Tabela 4"],
  ["HT bancada", 0.233, "m", "Tabela 4"],
  ["HL bancada", 0.187, "m", "Tabela 4"],
  ["Da bancada", 0.043, "m", "Tabela 4"],
  ["Db bancada", 0.0129, "m", "Tabela 4"],
  ["Nota de unidades", "N segue a convencao da tese", "", "A planilha tambem reporta rpm operacional"],
  ["Interpretacao do ultimo estagio", "10.000 L", "", "Altere a tabela de escalas caso o alvo fosse repetir 1.000 L"],
];
inputs.getRange("B19").formulas = [["=B17+B18"]];
inputs.getRange("B21").formulas = [["=2*PI()*B20/60"]];
header(inputs.getRange("A4:D4"));
body(inputs.getRange("A5:D29"), colors.white);
inputs.getRange("B5:B29").format.fill = { color: colors.paleAmber };
inputs.getRange("B5:B29").format.font = { color: colors.text };
inputs.getRange("B5:B29").format.borders = { preset: "all", style: "thin", color: colors.grid };
inputs.getRange("B5:B8").format.numberFormat = [["0.000"], ["0.00000"], ["0.00"], ["0.00"]];
inputs.getRange("B9:B19").format.numberFormat = [
  ["0.0000"],
  ["0.0000000"],
  ["0.00"],
  ["0.00"],
  ["0.00"],
  ["0.00"],
  ["0.00"],
  ["0.00"],
  ["0.00"],
  ["0.00"],
  ["0.00"],
];
inputs.getRange("B20:B28").format.numberFormat = [
  ["0"],
  ["0.00"],
  ["0.000"],
  ["0.000"],
  ["0.000"],
  ["0.000"],
  ["0.0000"],
  ["@"],
  ["@"],
];

section(inputs, "A31:F31", "Escalas simuladas");
inputs.getRange("A32:E36").values = [
  ["Ordem", "Escala", "Volume util", "Unidade", "Observacao"],
  [1, "Bancada", 2, "L", "Parametros originais da tese"],
  [2, "Industrial 100 L", 100, "L", "Geometria por similaridade"],
  [3, "Industrial 1.000 L", 1000, "L", "Geometria por similaridade"],
  [4, "Industrial 10.000 L", 10000, "L", "Editavel; incluido para resolver duplicidade textual"],
];
header(inputs.getRange("A32:E32"));
body(inputs.getRange("A33:E36"), colors.white);
inputs.getRange("C33:C36").format.fill = { color: colors.paleAmber };
inputs.getRange("C33:C36").format.numberFormat = [["0"], ["0"], ["0"], ["0"]];
setColWidths(inputs, [170, 190, 105, 85, 330, 120]);
freezeTop(inputs, 4);

// Modelo
styleTitle(modelo, "A1:AJ1", "Calculos de scale-up: Vtip constante vs KLa constante");
modelo.getRange("A3:AJ3").values = [[
  "Escala",
  "V util L",
  "V util m3",
  "DT m",
  "HT m",
  "HL m",
  "Da m",
  "Db m",
  "Q ar m3/s",
  "Q ar L/min",
  "Vs m/s",
  "N Vtip",
  "rpm Vtip",
  "Vtip cm/s",
  "Nre Vtip",
  "P Vtip W",
  "P/V Vtip W/m3",
  "Pg/V tese",
  "KLa Vtip s^-1",
  "KLa Vtip h^-1",
  "OTR Vtip mg/L/s",
  "Tm Vtip",
  "N KLa",
  "rpm KLa",
  "Vtip KLa cm/s",
  "Nre KLa",
  "P KLa W",
  "P/V KLa W/m3",
  "Pg/V KLa",
  "KLa KLa s^-1",
  "KLa KLa h^-1",
  "OTR KLa mg/L/s",
  "Tm KLa",
  "Status Vtip",
  "Status KLa",
  "P KLa kW",
]];
header(modelo.getRange("A3:AJ3"));

const modelRows = [4, 5, 6, 7];
for (let i = 0; i < modelRows.length; i++) {
  const r = modelRows[i];
  const inputRow = 33 + i;
  modelo.getRange(`A${r}:B${r}`).formulas = [[`=Inputs!B${inputRow}`, `=Inputs!C${inputRow}`]];
  modelo.getRange(`C${r}`).formulas = [[`=B${r}/1000`]];
  if (i === 0) {
    modelo.getRange(`D${r}:H${r}`).formulas = [[
      "=Inputs!$B$23",
      "=Inputs!$B$24",
      "=Inputs!$B$25",
      "=Inputs!$B$26",
      "=Inputs!$B$27",
    ]];
  } else {
    modelo.getRange(`D${r}:H${r}`).formulas = [[
      `=POWER((4*C${r})/(PI()*Inputs!$B$13*Inputs!$B$14),1/3)`,
      `=Inputs!$B$14*D${r}`,
      `=Inputs!$B$13*E${r}`,
      `=Inputs!$B$15*D${r}`,
      `=Inputs!$B$16*D${r}`,
    ]];
  }
  modelo.getRange(`I${r}:K${r}`).formulas = [[
    `=C${r}*Inputs!$B$5/60`,
    `=I${r}*60000`,
    `=4*I${r}/(PI()*D${r}^2)`,
  ]];
  modelo.getRange(`L${r}:V${r}`).formulas = [[
    `=(Inputs!$B$7/100)/(PI()*G${r})`,
    `=L${r}*60/(2*PI())`,
    `=PI()*G${r}*L${r}*100`,
    `=Inputs!$B$8*L${r}*G${r}^2/Inputs!$B$9`,
    `=Inputs!$B$19*Inputs!$B$8*POWER(L${r},3)*POWER(G${r},5)`,
    `=P${r}/C${r}`,
    `=POWER(L${r},3.15)*POWER(G${r},2.85)/POWER(I${r},0.25)`,
    `=0.026*POWER(R${r},0.4)*POWER(K${r},0.5)`,
    `=S${r}*3600`,
    `=S${r}*(Inputs!$B$10-Inputs!$B$11)`,
    `=Inputs!$B$12*POWER((G${r}/POWER(L${r},4))/(Inputs!$B$26/POWER(Inputs!$B$21,4)),1/6)`,
  ]];
  modelo.getRange(`W${r}:AJ${r}`).formulas = [[
    `=POWER((POWER(Inputs!$B$6/(0.026*POWER(K${r},0.5)),1/0.4)*POWER(I${r},0.25))/POWER(G${r},2.85),1/3.15)`,
    `=W${r}*60/(2*PI())`,
    `=PI()*G${r}*W${r}*100`,
    `=Inputs!$B$8*W${r}*G${r}^2/Inputs!$B$9`,
    `=Inputs!$B$19*Inputs!$B$8*POWER(W${r},3)*POWER(G${r},5)`,
    `=AA${r}/C${r}`,
    `=POWER(W${r},3.15)*POWER(G${r},2.85)/POWER(I${r},0.25)`,
    `=0.026*POWER(AC${r},0.4)*POWER(K${r},0.5)`,
    `=AD${r}*3600`,
    `=AD${r}*(Inputs!$B$10-Inputs!$B$11)`,
    `=Inputs!$B$12*POWER((G${r}/POWER(W${r},4))/(Inputs!$B$26/POWER(Inputs!$B$21,4)),1/6)`,
    `=IF(AND(Y${r}>=250,Y${r}<=500),"OK 250-500","rever Vtip")`,
    `=IF(AND(AE${r}>=18,AE${r}<=35),"OK 18-35","rever KLa")`,
    `=AA${r}/1000`,
  ]];
}
body(modelo.getRange("A4:AJ7"), colors.white);
modelo.getRange("A4:AJ7").format.numberFormat = [[
  "@", "0", "0.0000", "0.000", "0.000", "0.000", "0.000", "0.000",
  "0.00E+00", "0.0", "0.000E+00", "0.00", "0.0", "0.0", "0.00E+00",
  "0.0", "0.00E+00", "0.00", "0.000E+00", "0.0", "0.0000", "0.00",
  "0.00", "0.0", "0.0", "0.00E+00", "0.0", "0.00E+00", "0.00",
  "0.000E+00", "0.0", "0.0000", "0.00", "@", "@", "0.00"
]];
modelo.getRange("A4:A7").format.font = { bold: true, color: colors.text };
modelo.getRange("L3:V7").format.fill = { color: colors.paleGreen };
modelo.getRange("W3:AJ7").format.fill = { color: colors.paleAmber };
modelo.getRange("A3:AJ7").format.borders = { preset: "all", style: "thin", color: colors.grid };
setColWidths(modelo, [
  160, 85, 85, 75, 75, 75, 75, 75, 95, 95, 85, 75, 85, 95, 105, 95, 115, 90,
  105, 105, 110, 80, 75, 85, 105, 105, 95, 115, 90, 105, 105, 110, 80, 105, 105, 85,
]);
freezeTop(modelo, 3);

// Resumo
styleTitle(resumo, "A1:H1", "Resumo executivo do modelo de aumento de escala STR");
resumo.getRange("A3:H8").values = [
  ["Premissa", "Valor", "Unidade", "Comentario", "", "", "", ""],
  ["Aeracao constante", null, "VVM", "Assumida como aeracao especifica constante", "", "", "", ""],
  ["Criterio de cisalhamento", null, "cm/s", "Vtip constante = mesmo proxy de cisalhamento de bolhas", "", "", "", ""],
  ["Criterio recomendado pela tese", null, "s^-1", "KLa constante preserva oxigenacao", "", "", "", ""],
  ["Modo de rotacao", "N = 2*PI()*rpm/60", "", "Convencao usada na tese", "", "", "", ""],
  ["Faixa desejavel de Vtip", "250 a 500", "cm/s", "Schmidell, citado na tese", "", "", "", ""],
];
resumo.getRange("B4").formulas = [["=Inputs!B5"]];
resumo.getRange("B5").formulas = [["=Inputs!B7"]];
resumo.getRange("B6").formulas = [["=Inputs!B6"]];
header(resumo.getRange("A3:D3"));
body(resumo.getRange("A4:D8"), colors.white);

section(resumo, "A10:H10", "Setpoints por escala");
resumo.getRange("A11:H15").values = [
  ["Escala", "V util L", "Q ar L/min", "rpm p/ Vtip cte", "KLa obtido h^-1", "rpm p/ KLa cte", "Vtip obtido cm/s", "P motor KLa kW"],
  [null, null, null, null, null, null, null, null],
  [null, null, null, null, null, null, null, null],
  [null, null, null, null, null, null, null, null],
  [null, null, null, null, null, null, null, null],
];
for (let i = 0; i < 4; i++) {
  const sr = 12 + i;
  const mr = 4 + i;
  resumo.getRange(`A${sr}:H${sr}`).formulas = [[
    `=Modelo!A${mr}`,
    `=Modelo!B${mr}`,
    `=Modelo!J${mr}`,
    `=Modelo!M${mr}`,
    `=Modelo!T${mr}`,
    `=Modelo!X${mr}`,
    `=Modelo!Y${mr}`,
    `=Modelo!AJ${mr}`,
  ]];
}
header(resumo.getRange("A11:H11"));
body(resumo.getRange("A12:H15"), colors.white);
resumo.getRange("B12:H15").format.numberFormat = [[
  "0", "0.0", "0.0", "0.0", "0.0", "0.0", "0.00"
]];

resumo.getRange("J3:M7").values = [
  ["Escala", "rpm Vtip cte", "rpm KLa cte", "KLa h^-1 em Vtip cte"],
  [null, null, null, null],
  [null, null, null, null],
  [null, null, null, null],
  [null, null, null, null],
];
for (let i = 0; i < 4; i++) {
  const rr = 4 + i;
  const mr = 4 + i;
  resumo.getRange(`J${rr}:M${rr}`).formulas = [[`=Modelo!A${mr}`, `=Modelo!M${mr}`, `=Modelo!X${mr}`, `=Modelo!T${mr}`]];
}
header(resumo.getRange("J3:M3"));
body(resumo.getRange("J4:M7"), colors.white);

resumo.getRange("J10:L14").values = [
  ["Escala", "P Vtip kW", "P KLa kW"],
  [null, null, null],
  [null, null, null],
  [null, null, null],
  [null, null, null],
];
for (let i = 0; i < 4; i++) {
  const rr = 11 + i;
  const mr = 4 + i;
  resumo.getRange(`J${rr}:L${rr}`).formulas = [[`=Modelo!A${mr}`, `=Modelo!P${mr}/1000`, `=Modelo!AJ${mr}`]];
}
header(resumo.getRange("J10:L10"));
body(resumo.getRange("J11:L14"), colors.white);

const rpmChart = resumo.charts.add("line", resumo.getRange("J3:L7"));
rpmChart.title.text = "Rotacao requerida por criterio";
rpmChart.setPosition(resumo.getRange("A18:H32"));
rpmChart.width = 640;
rpmChart.height = 300;

const powerChart = resumo.charts.add("ColumnClustered", resumo.getRange("J10:L14"));
powerChart.title.text = "Potencia estimada por escala";
powerChart.setPosition(resumo.getRange("I18:P32"));
powerChart.width = 560;
powerChart.height = 300;

resumo.getRange("A4:D8").format.wrapText = true;
setColWidths(resumo, [190, 85, 105, 330, 115, 120, 120, 110, 30, 150, 120, 120, 130, 30, 30, 30]);
freezeTop(resumo, 3);

// Sensibilidade
styleTitle(sens, "A1:I1", "Sensibilidade: aeracao especifica vs rpm");
sens.getRange("A3:C4").values = [
  ["Parametro", "Valor", "Unidade"],
  ["Volume util analisado", 1000, "L"],
];
header(sens.getRange("A3:C3"));
body(sens.getRange("A4:C4"), colors.white);
sens.getRange("B4").format.fill = { color: colors.paleAmber };
section(sens, "A6:I6", "Variação de VVM para manter KLa alvo");
sens.getRange("A7:I13").values = [
  ["VVM", "Q ar L/min", "DT m", "Da m", "rpm KLa cte", "Vtip KLa cm/s", "P KLa W", "KLa h^-1 em Vtip cte", "rpm Vtip cte"],
  [0.3, null, null, null, null, null, null, null, null],
  [0.5, null, null, null, null, null, null, null, null],
  [0.8, null, null, null, null, null, null, null, null],
  [1.1, null, null, null, null, null, null, null, null],
  [1.5, null, null, null, null, null, null, null, null],
  [2.0, null, null, null, null, null, null, null, null],
];
for (let r = 8; r <= 13; r++) {
  sens.getRange(`B${r}:I${r}`).formulas = [[
    `=$B$4*A${r}`,
    `=POWER((4*($B$4/1000))/(PI()*Inputs!$B$13*Inputs!$B$14),1/3)`,
    `=Inputs!$B$15*C${r}`,
    `=POWER((POWER(Inputs!$B$6/(0.026*POWER(4*(B${r}/60000)/(PI()*C${r}^2),0.5)),1/0.4)*POWER(B${r}/60000,0.25))/POWER(D${r},2.85),1/3.15)*60/(2*PI())`,
    `=PI()*D${r}*(E${r}*2*PI()/60)*100`,
    `=Inputs!$B$19*Inputs!$B$8*POWER(E${r}*2*PI()/60,3)*POWER(D${r},5)`,
    `=0.026*POWER(POWER((Inputs!$B$7/100)/(PI()*D${r}),3.15)*POWER(D${r},2.85)/POWER(B${r}/60000,0.25),0.4)*POWER(4*(B${r}/60000)/(PI()*C${r}^2),0.5)*3600`,
    `=(Inputs!$B$7/100)/(PI()*D${r})*60/(2*PI())`,
  ]];
}
header(sens.getRange("A7:I7"));
body(sens.getRange("A8:I13"), colors.white);
sens.getRange("A8:A13").format.fill = { color: colors.paleAmber };
sens.getRange("A8:I13").format.numberFormat = [[
  "0.0", "0", "0.000", "0.000", "0.0", "0.0", "0.0", "0.0", "0.0"
]];
sens.getRange("K7:M13").values = [
  ["VVM", "rpm KLa cte", "rpm Vtip cte"],
  [null, null, null],
  [null, null, null],
  [null, null, null],
  [null, null, null],
  [null, null, null],
  [null, null, null],
];
for (let r = 8; r <= 13; r++) {
  sens.getRange(`K${r}:M${r}`).formulas = [[`=A${r}`, `=E${r}`, `=I${r}`]];
}
header(sens.getRange("K7:M7"));
body(sens.getRange("K8:M13"), colors.white);
const sensChart = sens.charts.add("line", sens.getRange("K7:M13"));
sensChart.title.text = "Impacto de VVM na rotacao";
sensChart.setPosition(sens.getRange("A16:I30"));
sensChart.width = 700;
sensChart.height = 300;
setColWidths(sens, [90, 105, 80, 80, 105, 115, 105, 135, 110, 30, 90, 105, 105]);
freezeTop(sens, 7);

// Checks
styleTitle(checks, "A1:F1", "Checagens do modelo");
checks.getRange("A3:F10").values = [
  ["Item", "Calculado", "Referencia", "Tolerancia", "Diferenca abs.", "Status"],
  ["Vtip bancada", null, 374.88, 0.05, null, null],
  ["KLa bancada", null, 0.00707, 0.00001, null, null],
  ["P bancada", null, 22.68, 0.08, null, null],
  ["P/V bancada", null, 11340, 60, null, null],
  ["rpm por Vtip bancada", null, 265, 0.2, null, null],
  ["rpm por KLa bancada", null, 265, 0.4, null, null],
  ["KLa criterio constante industrial", null, 25.452, 0.05, null, null],
];
checks.getRange("B4:B10").formulas = [
  ["=Modelo!N4"],
  ["=Modelo!S4"],
  ["=Modelo!P4"],
  ["=Modelo!Q4"],
  ["=Modelo!M4"],
  ["=Modelo!X4"],
  ["=Modelo!AE7"],
];
for (let r = 4; r <= 10; r++) {
  checks.getRange(`E${r}:F${r}`).formulas = [[`=ABS(B${r}-C${r})`, `=IF(E${r}<=D${r},"OK","Revisar")`]];
}
header(checks.getRange("A3:F3"));
body(checks.getRange("A4:F10"), colors.white);
checks.getRange("B4:E10").format.numberFormat = [["0.000E+00", "0.000E+00", "0.000E+00", "0.000E+00"]];
setColWidths(checks, [190, 110, 110, 110, 120, 90]);
freezeTop(checks, 3);

// Fontes
styleTitle(fontes, "A1:F1", "Fontes, equacoes e limites de uso");
fontes.getRange("A3:F18").values = [
  ["Tema", "Conteudo", "Fonte / link", "Observacao", "", ""],
  ["Tese", "Projeto de dimensionamento de biorreator em escala piloto para producao de Bradyrhizobium sp.", "https://repositorio.utfpr.edu.br/jspui/handle/1/31417", "Almeida, UTFPR, 2022", "", ""],
  ["PDF", "Arquivo usado na leitura", "https://repositorio.utfpr.edu.br/jspui/bitstream/1/31417/1/dimensionamentobiorreatorproducaobradyrhizobium.pdf", "Baixado para extracao local", "", ""],
  ["Bancada", "Volume util 0,002 m3; DT 0,127 m; Da 0,043 m; 265 rpm; 1,1 VVM", "Tabela 4", "Base do modelo", "", ""],
  ["Geometria", "HL/HT=0,8; HT/DT=1,83; Da/DT=0,33; Db/DT=0,1", "Tabela 5", "Usado para escalas industriais", "", ""],
  ["KLa alvo", "7,07E-03 s^-1", "Tabela 8 e resumo RIUT", "Equivale a 25,45 h^-1", "", ""],
  ["Vtip alvo", "374,88 cm/s", "Tabela 8", "Proxy simples de cisalhamento", "", ""],
  ["Equacao N", "N = 2*PI()*rpm/60", "Eq. 8", "Convencao da tese; reportado como RPS no texto", "", ""],
  ["Equacao Vtip", "Vtip = PI()*Da*N", "Eq. 11", "Usada para cenario de cisalhamento constante", "", ""],
  ["Equacao Pg/V", "Pg/V = N^3,15 * Da^2,85 / Q^0,25", "Eq. 16", "Forma reproduzida da tese", "", ""],
  ["Equacao KLa", "KLa = 0,026*(Pg/V)^0,4*(Vs)^0,5", "Eq. 15", "Vs = 4Q/(PI()*DT^2)", "", ""],
  ["Equacao OTR", "OTR = KLa*(C* - C)", "Eq. 20", "C*=7,57 mg/L; C=2,27 mg/L", "", ""],
  ["Aereacao constante", "Foi assumida como VVM constante, nao vazao absoluta constante.", "Premissa deste modelo", "Se desejar Q absoluto fixo, substitua Q na aba Modelo", "", ""],
  ["Limite tecnico", "Vtip e um proxy; cisalhamento real de bolhas depende de sparger, coalescencia, tensao superficial, viscosidade, pressao e antiespumante.", "Premissa de engenharia", "Validar em teste piloto", "", ""],
  ["Escala final", "O pedido repetia 1.000 L/mil litros; a planilha inclui 10.000 L como estagio editavel.", "Interpretacao operacional", "Troque em Inputs se necessario", "", ""],
  ["Uso recomendado", "Use Vtip constante quando o objetivo principal for limitar cisalhamento; use KLa constante quando o gargalo for oxigenacao.", "Conclusao coerente com a tese", "Comparar potencia instalada", "", ""],
];
header(fontes.getRange("A3:D3"));
body(fontes.getRange("A4:D18"), colors.white);
fontes.getRange("A4:A18").format.font = { bold: true, color: colors.text };
fontes.getRange("B4:D18").format.wrapText = true;
setColWidths(fontes, [150, 430, 520, 360, 40, 40]);
freezeTop(fontes, 3);

await fs.mkdir(outputDir, { recursive: true });

// Compact verification renders are saved only as build artifacts in work/.
const sheetsToRender = ["Resumo", "Inputs", "Modelo", "Sensibilidade", "Checks", "Fontes"];
for (const sheetName of sheetsToRender) {
  const blob = await wb.render({ sheetName, autoCrop: "all", scale: 1, format: "png" });
  const bytes = new Uint8Array(await blob.arrayBuffer());
  await fs.writeFile(`render_${sheetName}.png`, bytes);
}

const inspectResumo = await wb.inspect({
  kind: "table",
  range: "Resumo!A10:H15",
  include: "values,formulas",
  tableMaxRows: 8,
  tableMaxCols: 8,
});
console.log(inspectResumo.ndjson);

const errors = await wb.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "final formula error scan",
});
console.log(errors.ndjson);

const output = await SpreadsheetFile.exportXlsx(wb);
await output.save(outputPath);
console.log(`saved ${outputPath}`);
