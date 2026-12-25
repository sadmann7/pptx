import { describe, expect, it } from "vitest";

import {
  excelSerialToDateString,
  extractFormatCode,
  extractNumericValues,
  extractNumericValuesWithBlanks,
  extractStringValues,
  formatValue,
} from "../../../renderer/chart/format";
import { parseChartFragment } from "../../fixtures/chart-pptx";

describe("formatValue", () => {
  it("formats General/absent codes with up to 2 decimals", () => {
    expect(formatValue(3, undefined)).toBe("3");
    expect(formatValue(3, "General")).toBe("3");
    expect(formatValue(3.456, undefined)).toBe("3.46");
    expect(formatValue(3.4, "General")).toBe("3.4");
  });

  it("formats percentages by scaling ×100 with the coded decimals", () => {
    expect(formatValue(0.5, "0%")).toBe("50%");
    expect(formatValue(0.256, "0.0%")).toBe("25.6%");
    expect(formatValue(0.12345, "0.00%")).toBe("12.35%");
  });

  it("formats thousands-separated Office number codes", () => {
    expect(formatValue(1234567.891, "#,##0")).toBe("1,234,568");
    expect(formatValue(1234.5, "#,##0.00")).toBe("1,234.50");
  });

  it("uses the negative section with parentheses or minus signs", () => {
    expect(formatValue(-1234.5, "#,##0;(#,##0)")).toBe("(1,235)");
    expect(formatValue(-7, "0;-0")).toBe("-7");
  });

  it("keeps the zeros a code asks for", () => {
    expect(formatValue(2.5, "0.00")).toBe("2.50");
    expect(formatValue(2, "0.0#")).toBe("2.0");
    expect(formatValue(7, "000")).toBe("007");
    expect(formatValue(-2.5, "0.00")).toBe("-2.50");
  });

  it("keeps currency symbols and other literal text", () => {
    expect(formatValue(1234, '"$"#,##0')).toBe("$1,234");
    expect(formatValue(-1234, '"$"#,##0')).toBe("-$1,234");
    expect(formatValue(1234.5, "$#,##0.00")).toBe("$1,234.50");
    expect(formatValue(1234.5, "[$€-407]#,##0.00")).toBe("€1,234.50");
    expect(formatValue(1234.5, "\\$0.0")).toBe("$1234.5");
    expect(formatValue(12, '0" kg"')).toBe("12 kg");
    expect(formatValue(-1234.5, '"$"#,##0.00;[Red]("$"#,##0.00)')).toBe(
      "($1,234.50)",
    );
  });

  it("formats the accounting code Excel writes", () => {
    const code = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)';
    expect(formatValue(1234.5, code)).toBe("$1,234.50");
    expect(formatValue(-1234.5, code)).toBe("$(1,234.50)");
    expect(formatValue(0, code)).toBe("$-");
  });

  it("scales by a thousand for each comma after the digits", () => {
    expect(formatValue(1234567, '#,##0,"K"')).toBe("1,235K");
    expect(formatValue(1234567, '0.0,,"M"')).toBe("1.2M");
  });

  it("rounds on the decimal digits shown", () => {
    expect(formatValue(1.005, "0.00")).toBe("1.01");
    expect(formatValue(0.285, "0%")).toBe("29%");
  });

  it.each([
    [2500000, '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', "2.5M"],
    [1500, '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', "1.5K"],
    [950, '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', "950"],
    [42, '[>999999]#,,"M";[>999]#,"K";#', "42"],
    [42, '[>=1000]#,##0,"K";0', "42"],
    [-5, '[>=1000]0,"K";0', "-5"],
    [5, "[<10]0.0;0", "5.0"],
    [0, '0.0;[<0]-0.0;"zero"', "zero"],
  ])(
    "picks the section whose condition %s meets in %s",
    (value, code, text) => {
      expect(formatValue(value, code)).toBe(text);
    },
  );

  it.each([
    [-5, "[<0](0);0", "(5)"],
    [-5, "[>=0]0.0;(0.0)", "(5.0)"],
    [-0.05, "[>0]▲0.0%;[<0]▼0.0%;0.0%", "▼5.0%"],
    [-1500, '[>=1000]0.0,"K";[<=-1000]-0.0,"K";0', "-1.5K"],
    [-500, '[>=1000]0.0,"K";[<=-1000]-0.0,"K";0', "-500"],
    [-5, '#,##0;(#,##0);[=0]"-"', "(5)"],
  ])(
    "adds no minus to %s in a section of %s only negatives reach",
    (value, code, text) => {
      expect(formatValue(value, code)).toBe(text);
    },
  );

  it.each([
    [5, '[>=1000]0,"K"'],
    [50, "[<1]0.00;[>100]0"],
  ])(
    "formats %s like General when no section of %s takes it",
    (value, code) => {
      expect(formatValue(value, code)).toBe(formatValue(value, "General"));
    },
  );

  it("leaves the text section to text", () => {
    expect(formatValue(-5, '0" @";(0" @")')).toBe("(5 @)");
    expect(formatValue(-12, "0.00;@")).toBe("-12.00");
    expect(formatValue(12, "@")).toBe(formatValue(12, "General"));
    expect(formatValue(-12, "[$-409]mmm-yy;@")).toBe(
      formatValue(-12, "General"),
    );
  });

  it.each([
    [1234567, "000-0000"],
    [930, '0":"00'],
    [12, "GENERAL"],
  ])("formats %s like General for the code %s", (value, code) => {
    expect(formatValue(value, code)).toBe(formatValue(value, "General"));
  });

  it("rounds to integers for integer-only codes", () => {
    expect(formatValue(7.6, "0")).toBe("8");
  });
});

describe("excelSerialToDateString", () => {
  it("converts modern serials accounting for the fake 1900 leap day", () => {
    expect(excelSerialToDateString(45292)).toBe("2024/1/1");
  });

  it("converts serials before the 1900 leap-day cutoff without adjustment", () => {
    expect(excelSerialToDateString(59)).toBe("1900/2/28");
  });

  it("returns the raw value for non-date serials", () => {
    expect(excelSerialToDateString(0.5)).toBe("0.5");
    expect(excelSerialToDateString(Number.NaN)).toBe("NaN");
  });
});

describe("extractStringValues", () => {
  it("reads strRef caches preserving pt idx ordering and gaps", () => {
    const cat =
      parseChartFragment(`<c:cat><c:strRef><c:f>Sheet1!$A$1</c:f><c:strCache>
<c:ptCount val="3"/>
<c:pt idx="2"><c:v>C</c:v></c:pt>
<c:pt idx="0"><c:v>A</c:v></c:pt>
</c:strCache></c:strRef></c:cat>`).child("cat");
    expect(extractStringValues(cat)).toEqual(["A", "", "C"]);
  });

  it("falls back to numeric caches, converting date format codes", () => {
    const cat =
      parseChartFragment(`<c:cat><c:numRef><c:f>Sheet1!$A$1</c:f><c:numCache>
<c:formatCode>m/d/yyyy</c:formatCode>
<c:ptCount val="2"/>
<c:pt idx="0"><c:v>45292</c:v></c:pt>
<c:pt idx="1"><c:v>45323</c:v></c:pt>
</c:numCache></c:numRef></c:cat>`).child("cat");
    expect(extractStringValues(cat)).toEqual(["2024/1/1", "2024/2/1"]);
  });

  it("keeps raw numeric strings when the format code is not date-like", () => {
    const cat = parseChartFragment(`<c:cat><c:numRef><c:numCache>
<c:formatCode>#,##0</c:formatCode>
<c:ptCount val="2"/>
<c:pt idx="0"><c:v>1</c:v></c:pt>
<c:pt idx="1"><c:v>2</c:v></c:pt>
</c:numCache></c:numRef></c:cat>`).child("cat");
    expect(extractStringValues(cat)).toEqual(["1", "2"]);
  });

  it("returns an empty array when no cache exists", () => {
    const cat = parseChartFragment("<c:cat/>").child("cat");
    expect(extractStringValues(cat)).toEqual([]);
  });
});

describe("extractNumericValuesWithBlanks", () => {
  it("fills declared point count, zeroing and flagging missing points", () => {
    const val = parseChartFragment(`<c:val><c:numRef><c:numCache>
<c:ptCount val="3"/>
<c:pt idx="0"><c:v>10</c:v></c:pt>
<c:pt idx="2"><c:v>30</c:v></c:pt>
</c:numCache></c:numRef></c:val>`).child("val");
    const { values, blankIndices } = extractNumericValuesWithBlanks(val);
    expect(values).toEqual([10, 0, 30]);
    expect([...blankIndices]).toEqual([1]);
  });

  it("treats empty and non-numeric point values as blanks", () => {
    const val = parseChartFragment(`<c:val><c:numRef><c:numCache>
<c:ptCount val="2"/>
<c:pt idx="0"><c:v></c:v></c:pt>
<c:pt idx="1"><c:v>oops</c:v></c:pt>
</c:numCache></c:numRef></c:val>`).child("val");
    const { values, blankIndices } = extractNumericValuesWithBlanks(val);
    expect(values).toEqual([0, 0]);
    expect([...blankIndices].sort()).toEqual([0, 1]);
  });

  it("extends past the declared ptCount when higher indices are present", () => {
    const val = parseChartFragment(`<c:val><c:numRef><c:numCache>
<c:ptCount val="1"/>
<c:pt idx="0"><c:v>1</c:v></c:pt>
<c:pt idx="3"><c:v>4</c:v></c:pt>
</c:numCache></c:numRef></c:val>`).child("val");
    expect(extractNumericValues(val)).toEqual([1, 0, 0, 4]);
  });

  it("works on bare numCache containers (no numRef wrapper)", () => {
    const val = parseChartFragment(`<c:val><c:numCache>
<c:ptCount val="1"/>
<c:pt idx="0"><c:v>2.5</c:v></c:pt>
</c:numCache></c:val>`).child("val");
    expect(extractNumericValues(val)).toEqual([2.5]);
  });
});

describe("extractFormatCode", () => {
  it("reads the numCache formatCode", () => {
    const val = parseChartFragment(`<c:val><c:numRef><c:numCache>
<c:formatCode>0.0%</c:formatCode>
<c:ptCount val="0"/>
</c:numCache></c:numRef></c:val>`).child("val");
    expect(extractFormatCode(val)).toBe("0.0%");
  });

  it("returns undefined when the cache or code is missing", () => {
    expect(
      extractFormatCode(parseChartFragment("<c:val/>").child("val")),
    ).toBeUndefined();
    const noCode = parseChartFragment(
      `<c:val><c:numRef><c:numCache><c:ptCount val="0"/></c:numCache></c:numRef></c:val>`,
    ).child("val");
    expect(extractFormatCode(noCode)).toBeUndefined();
  });
});
