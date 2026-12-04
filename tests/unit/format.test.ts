/** Display formatting in src/components/format.ts. */
import { describe, expect, it } from "vitest";
import { formatMonotonicDrop, formatNumber } from "../../src/components/format";

describe("formatNumber: percent formats keep the % sign", () => {
  it.each([
    [0.76, "0.0%", "76.0%"],
    [0.08, "0%", "8%"],
    [0.1234, "0.00%", "12.34%"],
    [-0.05, "0.0%;(0.0%)", "(5.0%)"],
    [-0.05, "0.0%", "-5.0%"],
    [1.5, "#,##0%", "150%"],
  ])("formatNumber(%d, %j) is %j", (value, format, expected) => {
    expect(formatNumber(value, format)).toBe(expected);
  });

  it("leaves non-percent formats unchanged", () => {
    expect(formatNumber(1234.5, "#,##0.00")).toBe("1,234.50");
    expect(formatNumber(-1234.5, "#,##0.00;(#,##0.00)")).toBe("(1,234.50)");
    expect(formatNumber(0.5, "General")).toBe("0.5");
  });
});

describe("formatMonotonicDrop", () => {
  const pair = {
    input: "Tax!B2" as const,
    inputBefore: 38_890,
    inputAfter: 50_001,
    subject: "Tax!B5" as const,
    subjectBefore: 35_001,
    subjectAfter: 35_000.7,
  };

  it("shows both comparison points of a never-drops failure", () => {
    expect(formatMonotonicDrop(pair)).toBe("Input: 38,890 → 50,001 · Output dropped: 35,001 → 35,000.70");
  });

  it("uses the cell names and number formats when given", () => {
    expect(
      formatMonotonicDrop(pair, { inputLabel: "Gross income", outputLabel: "Take-home", inputFormat: "#,##0", outputFormat: "#,##0.00" }),
    ).toBe("Gross income: 38,890 → 50,001 · Take-home dropped: 35,001.00 → 35,000.70");
  });

  it("shows an error output as its code", () => {
    expect(formatMonotonicDrop({ ...pair, subjectAfter: { kind: "error", code: "#DIV/0!" } })).toBe(
      "Input: 38,890 → 50,001 · Output dropped: 35,001 → #DIV/0!",
    );
  });
});
