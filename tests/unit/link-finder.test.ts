/**
 * The Read-Only Phantom Links Finder (src/core/link-finder.ts): every link to another workbook, and every place that
 * uses it. Three workbooks with planted references, written part by part (support/raw-package.ts), must report exactly
 * what was planted, plus the Try Demo workbook's own link.
 */
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { externalReferences, findExternalLinks, type LinkReport } from "../../src/core/link-finder";
import { Session } from "../../src/worker/session";
import { rawPackage } from "./support/raw-package";

/** Every place as one line: file, kind, where, formula, cells, hidden. */
function placesOf(report: LinkReport): string[] {
  return report.links.flatMap((link) =>
    link.places.map((place) => `${link.fileName} | ${place.kind} | ${place.where} | ${place.text} | ${place.cells}${place.hidden === true ? " | hidden" : ""}`),
  );
}

const f = (address: string, formula: string, attributes = ""): string => `<c r="${address}"><f${attributes}>${formula}</f><v>1</v></c>`;
const row = (n: number, cells: string): string => `<row r="${n}">${cells}</row>`;

describe("phantom links, fixture 1: cell formulas and defined names", () => {
  const bytes = rawPackage({
    links: [{ target: "FX%20Rates%202024.xlsx" }, { target: "file:///C:\\Plans\\Budget%20&amp;%20Plan.xlsx" }],
    sheets: [
      {
        name: "Summary",
        rows:
          row(1, f("A1", "[1]Rates!$B$2") + f("B1", "'[2]Plan 2025'!C4*2") + f("C1", "[1]!FX_Total") + f("D1", "SUM([2]Jan:Mar!B2)+[1]Übersicht!B2")) +
          // A shared formula: the file stores its text once, in B2.
          row(2, f("B2", "A2*[1]Rates!B2", ' t="shared" ref="B2:B4" si="0"')) +
          row(3, '<c r="B3"><f t="shared" si="0"/><v>1</v></c>') +
          row(4, '<c r="B4"><f t="shared" si="0"/><v>1</v></c>') +
          // The same relative formula written out in every row: one place of three cells.
          row(5, f("C5", "[1]Rates!A5")) +
          row(6, f("C6", "[1]Rates!A6")) +
          row(7, f("C7", "[1]Rates!A7") + f("D7", "[1]Rates!A6")) +
          row(8, f("E8", "SUM([2]Plan!A1:A9)", ' t="array" ref="E8:E10"')) +
          // Not links: text, this workbook, a table column, an error.
          row(9, f("A9", "&quot;[1]Rates!B2&quot;") + f("B9", "[0]!Own_Name") + f("C9", "SUM(Sales[Amount])") + f("D9", "Sales[[#This Row],[Net]]")) +
          row(10, f("A10", "IF(A1=&quot;it's&quot;,'[1]Bob''s Rates'!A1,0)")),
      },
      { name: "Old inputs", state: "veryHidden", rows: row(1, f("A1", "[2]Plan!A1")) },
    ],
    names:
      '<definedName name="FX_EUR">[1]Rates!$B$2</definedName>' +
      '<definedName name="Old_Base" hidden="1">[2]Plan!$A$1:$A$9</definedName>' +
      '<definedName name="Local" localSheetId="0">SUM([1]Rates!$A:$A)</definedName>' +
      '<definedName name="Clean">Summary!$A$1</definedName>',
  });

  it("finds every planted reference and nothing else", async () => {
    const report = await findExternalLinks(await bytes);
    expect(report.links.map(({ fileName, target, kind, listed }) => ({ fileName, target, kind, listed }))).toEqual([
      { fileName: "FX Rates 2024.xlsx", target: "FX Rates 2024.xlsx", kind: "workbook", listed: true },
      { fileName: "Budget & Plan.xlsx", target: "C:\\Plans\\Budget & Plan.xlsx", kind: "workbook", listed: true },
    ]);
    expect(placesOf(report)).toEqual([
      "FX Rates 2024.xlsx | formula | Summary!A1 | [1]Rates!$B$2 | 1",
      "FX Rates 2024.xlsx | formula | Summary!C1 | [1]!FX_Total | 1",
      "FX Rates 2024.xlsx | formula | Summary!D1 | SUM([2]Jan:Mar!B2)+[1]Übersicht!B2 | 1",
      "FX Rates 2024.xlsx | formula | Summary!B2:B4 | A2*[1]Rates!B2 | 3",
      "FX Rates 2024.xlsx | formula | Summary!C5:C7 | [1]Rates!A5 | 3",
      "FX Rates 2024.xlsx | formula | Summary!D7 | [1]Rates!A6 | 1",
      "FX Rates 2024.xlsx | formula | Summary!A10 | IF(A1=\"it's\",'[1]Bob''s Rates'!A1,0) | 1",
      "FX Rates 2024.xlsx | definedName | FX_EUR | [1]Rates!$B$2 | 1",
      "FX Rates 2024.xlsx | definedName | Local (on Summary) | SUM([1]Rates!$A:$A) | 1",
      "Budget & Plan.xlsx | formula | Summary!B1 | '[2]Plan 2025'!C4*2 | 1",
      "Budget & Plan.xlsx | formula | Summary!D1 | SUM([2]Jan:Mar!B2)+[1]Übersicht!B2 | 1",
      "Budget & Plan.xlsx | formula | Summary!E8:E10 | SUM([2]Plan!A1:A9) | 1",
      "Budget & Plan.xlsx | formula | Old inputs!A1 | [2]Plan!A1 | 1 | hidden",
      "Budget & Plan.xlsx | definedName | Old_Base | [2]Plan!$A$1:$A$9 | 1 | hidden",
    ]);
    expect(report.placeCount).toBe(14);
    // Every cell place can be shown in the grid.
    expect(report.links[0].places.filter((place) => place.kind === "formula").map((place) => place.cell)).toEqual([
      "Summary!A1",
      "Summary!C1",
      "Summary!D1",
      "Summary!B2",
      "Summary!C5",
      "Summary!D7",
      "Summary!A10",
    ]);
  });
});

describe("phantom links, fixture 2: charts, data validation, and conditional formatting", () => {
  const series = (...formulas: string[]) => `<c:ser>${formulas.map((formula) => `<c:val><c:numRef><c:f>${formula}</c:f></c:numRef></c:val>`).join("")}</c:ser>`;
  const bytes = rawPackage({
    links: [{ target: "Rates.xlsx" }],
    sheets: [
      {
        name: "Dashboard",
        rows: row(1, '<c r="A1"><v>1</v></c>'),
        charts: [
          {
            xml: `<c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Revenue </a:t></a:r><a:r><a:t>vs FX</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea>${series("[1]Rates!$B$2:$B$9", "Dashboard!$A$1", "'[1]Rates'!$C$2:$C$9")}</c:plotArea></c:chart>`,
          },
          // No title of its own (the axis has one), and a link to the file it was copied from.
          { xml: `<c:chart><c:plotArea>${series("Dashboard!$A$1")}<c:valAx><c:title><c:tx><c:rich><a:p><a:r><a:t>USD</a:t></a:r></a:p></c:rich></c:tx></c:title></c:valAx></c:plotArea></c:chart><c:externalData r:id="rId1"/>`, source: "file:///C:\\Old\\Board%20Deck.xlsx" },
        ],
        shapes: '<xdr:sp macro="[1]!Refresh" textlink="[1]Rates!$B$2"><xdr:txBody><a:p><a:r><a:t>see [1]Rates!A1</a:t></a:r></a:p></xdr:txBody></xdr:sp>',
      },
      {
        name: "Inputs",
        rows: row(1, '<c r="A1"><v>1</v></c>'),
        after:
          '<conditionalFormatting sqref="B2:B20 D2"><cfRule type="expression" dxfId="0" priority="1"><formula>B2&gt;[1]Rates!$B$2</formula></cfRule><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="formula" val="[1]Rates!$C$1"/></colorScale></cfRule></conditionalFormatting>' +
          '<conditionalFormatting sqref="C2"><cfRule type="cellIs" priority="3"><formula>5</formula></cfRule></conditionalFormatting>' +
          '<dataValidations count="3"><dataValidation type="list" sqref="C2:C50"><formula1>[1]Lists!$A$1:$A$9</formula1></dataValidation><dataValidation type="none" sqref="C60"/><dataValidation type="whole" sqref="C70"><formula1>1</formula1><formula2>[1]Rates!$D$1</formula2></dataValidation></dataValidations>' +
          "<extLst><ext><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type=\"expression\"><xm:f>'[1]Rates'!$E$1=1</xm:f></x14:cfRule><xm:sqref>E2:E9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings>" +
          '<x14:dataValidations><x14:dataValidation type="list"><x14:formula1><xm:f>[1]Lists!$B$1:$B$4</xm:f></x14:formula1><xm:sqref>F2</xm:sqref></x14:dataValidation></x14:dataValidations>' +
          "<x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>[1]Rates!A1:A9</xm:f><xm:sqref>G2</xm:sqref></x14:sparkline><x14:sparkline><xm:f>Inputs!A1:A9</xm:f><xm:sqref>G3</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>",
      },
    ],
  });

  it("finds every planted reference and nothing else", async () => {
    const report = await findExternalLinks(await bytes);
    expect(placesOf(report)).toEqual([
      "Rates.xlsx | other | Shape on Dashboard | [1]Rates!$B$2 | 1",
      "Rates.xlsx | other | Shape on Dashboard | [1]!Refresh | 1",
      "Rates.xlsx | chart | Chart “Revenue vs FX” on Dashboard | [1]Rates!$B$2:$B$9 | 1",
      "Rates.xlsx | chart | Chart “Revenue vs FX” on Dashboard | '[1]Rates'!$C$2:$C$9 | 1",
      "Rates.xlsx | dataValidation | Inputs!C2:C50 | [1]Lists!$A$1:$A$9 | 1",
      "Rates.xlsx | dataValidation | Inputs!C70 | [1]Rates!$D$1 | 1",
      "Rates.xlsx | dataValidation | Inputs!F2 | [1]Lists!$B$1:$B$4 | 1",
      "Rates.xlsx | conditionalFormat | Inputs!B2:B20 D2 | B2>[1]Rates!$B$2 | 1",
      "Rates.xlsx | conditionalFormat | Inputs!B2:B20 D2 | [1]Rates!$C$1 | 1",
      "Rates.xlsx | conditionalFormat | Inputs!E2:E9 | '[1]Rates'!$E$1=1 | 1",
      "Rates.xlsx | other | Sparkline in Inputs!G2 | [1]Rates!A1:A9 | 1",
      "Board Deck.xlsx | chart | Chart on Dashboard | Source file: C:\\Old\\Board Deck.xlsx | 1",
    ]);
    expect(report.links.map((link) => [link.fileName, link.listed])).toEqual([
      ["Rates.xlsx", true],
      ["Board Deck.xlsx", false],
    ]);
  });
});

describe("phantom links, fixture 3: links nothing uses, programs, and files the workbook does not list", () => {
  const bytes = rawPackage({
    links: [
      { target: "..\\Archive\\Unused 2019.xlsx" },
      { xml: '<ddeLink ddeService="Feed" ddeTopic="Prices"><ddeItems><ddeItem name="GBP"/></ddeItems></ddeLink>' },
      { target: "Leftover.xlsx", unlisted: true },
      {},
    ],
    pivotSource: "Sales%20Extract.xlsx",
    sheets: [
      {
        name: "Data",
        rows: row(1, f("A1", "[2]!'GBP USD'") + f("B1", "'C:\\Plans\\[Forecast.xlsx]Q1'!A1") + f("C1", "[FORECAST.xlsx]Q2!B2") + f("D1", "'C:\\Plans\\Forecast.xlsx'!Total") + f("E1", "[9]Gone!A1") + f("F1", "[3]X!A1")),
      },
    ],
    names: '<definedName name="_ghost" hidden="true">[9]Gone!$A$1</definedName>',
  });

  it("finds every planted reference and nothing else", async () => {
    const report = await findExternalLinks(await bytes);
    expect(report.links.map(({ fileName, kind, listed, places }) => ({ fileName, kind, listed, places: places.length }))).toEqual([
      { fileName: "Unused 2019.xlsx", kind: "workbook", listed: true, places: 0 },
      { fileName: "Feed|Prices", kind: "dde", listed: true, places: 1 },
      { fileName: "Unnamed file", kind: "workbook", listed: true, places: 1 },
      { fileName: "Leftover.xlsx", kind: "workbook", listed: false, places: 0 },
      { fileName: "Forecast.xlsx", kind: "workbook", listed: false, places: 3 },
      { fileName: "[9]", kind: "workbook", listed: false, places: 2 },
      { fileName: "Sales Extract.xlsx", kind: "workbook", listed: false, places: 1 },
    ]);
    expect(placesOf(report)).toEqual([
      "Feed|Prices | formula | Data!A1 | [2]!'GBP USD' | 1",
      "Unnamed file | formula | Data!F1 | [3]X!A1 | 1",
      "Forecast.xlsx | formula | Data!B1 | 'C:\\Plans\\[Forecast.xlsx]Q1'!A1 | 1",
      "Forecast.xlsx | formula | Data!C1 | [FORECAST.xlsx]Q2!B2 | 1",
      "Forecast.xlsx | formula | Data!D1 | 'C:\\Plans\\Forecast.xlsx'!Total | 1",
      "[9] | formula | Data!E1 | [9]Gone!A1 | 1",
      "[9] | definedName | _ghost | [9]Gone!$A$1 | 1 | hidden",
      "Sales Extract.xlsx | other | Pivot table source | Sales Extract.xlsx | 1",
    ]);
  });
});

describe("phantom links in real workbooks", () => {
  const demo = (): Uint8Array<ArrayBuffer> => new Uint8Array(readFileSync("demo/saas-operating-model.xlsx"));

  it("finds the demo workbook's one link", async () => {
    const report = await findExternalLinks(demo());
    expect(report.links.map((link) => link.fileName)).toEqual(["FX Rates 2024.xlsx"]);
    expect(report.links[0].places.map((place) => [place.kind, place.where, place.text])).toEqual([["definedName", "FX_EUR_USD", "[1]Rates!$B$2"]]);
  });

  it.each(["kiro-demo-excelsheet", "loan-irr", "saas-runway", "unit-margin"])("finds none in %s.xlsx", async (name) => {
    expect(await findExternalLinks(new Uint8Array(readFileSync(`fixtures/${name}.xlsx`)))).toEqual({ links: [], placeCount: 0 });
  });

  it("comes with the loaded workbook, and never stops a load", async () => {
    const session = new Session();
    try {
      const payload = await session.load("demo.xlsx", demo().buffer);
      expect(payload.links?.placeCount).toBe(1);
      expect(() => structuredClone(payload.links)).not.toThrow();
    } finally {
      session.dispose();
    }
  });
});

describe("references to other workbooks in one formula", () => {
  it.each([
    ["A1+B2", []],
    ["[1]Rates!B2+[2]Plan!C3", ["1", "2"]],
    ['IF(A1="[1]x!A1",1,2)', []],
    ["SUM(Table1[[#Headers],[Net]],Sheet2!A1)", []],
    ["[0]!Total", []],
    ["'[1]O''Brien'!A1", ["1"]],
    ["'Plain sheet'!A1", []],
    ["[1]Rates!#REF!", ["1"]],
  ] as const)("%s", (formula, books) => {
    expect(externalReferences(formula).map((reference) => reference.book)).toEqual(books);
  });
});
