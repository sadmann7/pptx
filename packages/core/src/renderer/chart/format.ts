import { SafeXmlNode } from "../../ooxml/xml";

const MAX_CHART_CACHE_POINTS = 10_000;

function getCachePointLimit(cache: SafeXmlNode): number {
  const declared = cache.child("ptCount").numAttr("val");
  let maxPresentIndex = -1;

  for (const pt of cache.children("pt")) {
    const idx = pt.numAttr("idx");
    if (
      idx !== undefined &&
      Number.isInteger(idx) &&
      idx >= 0 &&
      idx < MAX_CHART_CACHE_POINTS
    ) {
      maxPresentIndex = Math.max(maxPresentIndex, idx);
    }
  }

  const presentCount = maxPresentIndex + 1;
  if (declared === undefined || !Number.isFinite(declared) || declared < 0) {
    return presentCount;
  }

  const declaredCount = Math.floor(declared);
  if (declaredCount > MAX_CHART_CACHE_POINTS) {
    return presentCount;
  }

  return Math.min(
    Math.max(declaredCount, presentCount),
    MAX_CHART_CACHE_POINTS,
  );
}

function isCachePointInRange(
  idx: number | undefined,
  pointLimit: number,
): idx is number {
  return (
    idx !== undefined &&
    Number.isInteger(idx) &&
    idx >= 0 &&
    idx < pointLimit &&
    idx < MAX_CHART_CACHE_POINTS
  );
}

// Literal forms (`strLit`, `numLit`) appear when the chart has no backing
// spreadsheet and share the cached forms' ptCount/pt structure.
function findStringCache(refNode: SafeXmlNode): SafeXmlNode {
  if (refNode.child("strRef").exists())
    return refNode.child("strRef").child("strCache");
  if (refNode.child("strCache").exists()) return refNode.child("strCache");
  return refNode.child("strLit");
}

function findNumericCache(refNode: SafeXmlNode): SafeXmlNode {
  if (refNode.child("numRef").exists())
    return refNode.child("numRef").child("numCache");
  if (refNode.child("numCache").exists()) return refNode.child("numCache");
  return refNode.child("numLit");
}

export function extractStringValues(refNode: SafeXmlNode): string[] {
  const cache = findStringCache(refNode);

  if (!cache.exists()) {
    const numCache = findNumericCache(refNode);
    if (numCache.exists()) {
      return extractNumericValuesAsStrings(numCache);
    }
    return [];
  }

  const pointLimit = getCachePointLimit(cache);
  const values: string[] = Array.from({ length: pointLimit }, () => "");

  for (const pt of cache.children("pt")) {
    const idx = pt.numAttr("idx");
    if (isCachePointInRange(idx, pointLimit)) {
      const v = pt.child("v").text();
      values[idx] = v;
    }
  }

  return values;
}

export function extractFormatCode(refNode: SafeXmlNode): string | undefined {
  const cache = findNumericCache(refNode);

  if (!cache.exists()) return undefined;

  const fc = cache.child("formatCode");
  if (!fc.exists()) return undefined;

  const text = fc.text();
  return text || undefined;
}

function splitFormatSections(formatCode: string): string[] {
  const sections: string[] = [];
  let current = "";
  let inQuote = false;

  for (let i = 0; i < formatCode.length; i++) {
    const ch = formatCode[i];
    if (ch === '"') {
      inQuote = !inQuote;
      current += ch;
      continue;
    }
    if (ch === ";" && !inQuote) {
      sections.push(current);
      current = "";
      continue;
    }
    current += ch;
  }

  sections.push(current);
  return sections;
}

interface NumberFormatSection {
  prefix: string;
  suffix: string;
  hasDigits: boolean;
  hasDecimalPoint: boolean;
  minIntegerDigits: number;
  minFractionDigits: number;
  maxFractionDigits: number;
  useGrouping: boolean;
  scale: number;
}

// Returns undefined for date, scientific, fraction, text and General sections.
function parseNumberFormatSection(
  section: string,
): NumberFormatSection | undefined {
  let prefix = "";
  let suffix = "";
  let pattern = "";
  let scale = 1;

  function addLiteral(text: string) {
    if (pattern) suffix += text;
    else prefix += text;
  }

  for (let i = 0; i < section.length; i++) {
    const ch = section[i];
    const next = section[i + 1];

    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      addLiteral(section.slice(i + 1, end < 0 ? section.length : end));
      i = end < 0 ? section.length : end;
    } else if (ch === "\\") {
      if (next !== undefined) addLiteral(next);
      i++;
    } else if (ch === "_") {
      addLiteral(" ");
      i++;
    } else if (ch === "*") {
      i++;
    } else if (ch === "[") {
      const end = section.indexOf("]", i + 1);
      if (end < 0) return undefined;
      const directive = section.slice(i + 1, end);
      if (directive.startsWith("$"))
        addLiteral(directive.slice(1).split("-")[0]);
      i = end;
    } else if (ch === "0" || ch === "#" || ch === "?") {
      if (suffix) return undefined;
      pattern += ch;
    } else if (ch === "." && !pattern.includes(".")) {
      pattern += ch;
    } else if (ch === "," && pattern) {
      pattern += ch;
    } else if (ch === "%") {
      addLiteral(ch);
      scale *= 100;
    } else if (
      ch === "@" ||
      /[dmyhs]/i.test(ch) ||
      /^general/i.test(section.slice(i))
    ) {
      return undefined;
    } else if ((ch === "E" || ch === "e") && (next === "+" || next === "-")) {
      return undefined;
    } else if (ch === "/" && /[0#?]$/.test(pattern) && /[0-9#?]/.test(next)) {
      return undefined;
    } else {
      addLiteral(ch);
    }
  }

  const [integerPart = "", fractionPart = ""] = pattern.split(".");
  const integerDigits = integerPart.replace(/,+$/, "");
  const fractionDigits = fractionPart.replace(/,/g, "");
  const scalingCommas =
    integerPart.length -
    integerDigits.length +
    (fractionPart.match(/,+$/)?.[0].length ?? 0);
  const integerPlaceholders = integerDigits.replace(/,/g, "");
  const firstZero = integerPlaceholders.indexOf("0");

  return {
    prefix,
    suffix,
    hasDigits: /[0#?]/.test(pattern),
    hasDecimalPoint: pattern.includes("."),
    minIntegerDigits:
      firstZero < 0 ? 0 : integerPlaceholders.length - firstZero,
    minFractionDigits: fractionDigits.lastIndexOf("0") + 1,
    maxFractionDigits: fractionDigits.length,
    useGrouping: integerDigits.includes(","),
    scale: scale / 1000 ** scalingCommas,
  };
}

// Office rounds half away from zero on the decimal digits it shows, so 1.005
// becomes 1.01 where binary rounding gives 1.00.
function roundToDecimalDigits(value: number, digits: number): number {
  const precise = Number(value.toPrecision(15));
  const rounded = Number(
    `${Math.round(Number(`${precise}e${digits}`))}e-${digits}`,
  );
  return Number.isNaN(rounded) ? precise : rounded;
}

interface FormatCondition {
  operator: string;
  limit: number;
}

function stripFormatLiterals(section: string): string {
  return section.replace(/"[^"]*"|\\./g, "");
}

function parseFormatCondition(
  section: string | undefined,
): FormatCondition | undefined {
  const match = /\[(<=|>=|<>|<|>|=)\s*(-?\d*\.?\d+)\]/.exec(
    stripFormatLiterals(section ?? ""),
  );
  return match ? { operator: match[1], limit: Number(match[2]) } : undefined;
}

function meetsFormatCondition(
  { operator, limit }: FormatCondition,
  value: number,
): boolean {
  switch (operator) {
    case "<":
      return value < limit;
    case "<=":
      return value <= limit;
    case ">":
      return value > limit;
    case ">=":
      return value >= limit;
    case "=":
      return value === limit;
    default:
      return value !== limit;
  }
}

// Only the first two sections take a condition. With none, the first is for
// positive values, the second for negative ones and the third for zero. A
// second section without one takes what a conditional first section rejects.
function chooseFormatSection(
  sections: string[],
  value: number,
): number | undefined {
  const first = parseFormatCondition(sections[0]);
  const second = parseFormatCondition(sections[1]);
  if (!first && !second) {
    if (value < 0 && sections.length > 1) return 1;
    return value === 0 && sections.length > 2 ? 2 : 0;
  }
  const isPositive = sections.length > 2 ? value > 0 : value >= 0;
  if (first ? meetsFormatCondition(first, value) : isPositive) return 0;
  if (sections.length < 2) return undefined;
  if (!second || meetsFormatCondition(second, value)) return 1;
  return sections.length > 2 ? 2 : undefined;
}

function isNegativeOnlySection(sections: string[], index: number): boolean {
  const limits = sections
    .slice(0, 2)
    .map((section) => parseFormatCondition(section)?.limit ?? 0)
    .filter((limit) => limit >= 0)
    .sort((a, b) => a - b);
  const edges = [0, ...limits, (limits.at(-1) ?? 0) + 2];
  return !edges.some(
    (edge, i) =>
      chooseFormatSection(sections, edge) === index ||
      chooseFormatSection(sections, (edge + (edges[i + 1] ?? edge)) / 2) ===
        index,
  );
}

function formatOfficeNumber(
  value: number,
  formatCode: string,
): string | undefined {
  const sections = splitFormatSections(formatCode);
  // A last section with @ formats text, so numbers never use it.
  if (
    sections.length > 1 &&
    stripFormatLiterals(sections[sections.length - 1]).includes("@")
  ) {
    sections.pop();
  }
  const index = chooseFormatSection(sections, value);
  if (index === undefined) return undefined;
  // A section only negative values reach shows them without a minus sign.
  const isNegativeOnly = value < 0 && isNegativeOnlySection(sections, index);
  const section = parseNumberFormatSection(sections[index]);
  if (!section) return undefined;
  if (!section.hasDigits) return (section.prefix + section.suffix).trim();

  const maxFractionDigits = Math.min(section.maxFractionDigits, 20);
  let digits = roundToDecimalDigits(
    Math.abs(value) * section.scale,
    maxFractionDigits,
  ).toLocaleString("en-US", {
    useGrouping: section.useGrouping,
    minimumIntegerDigits: Math.min(Math.max(section.minIntegerDigits, 1), 21),
    minimumFractionDigits: Math.min(section.minFractionDigits, 20),
    maximumFractionDigits: maxFractionDigits,
  });
  if (section.minIntegerDigits === 0) digits = digits.replace(/^0(?=\.|$)/, "");
  if (section.hasDecimalPoint && !digits.includes(".")) digits += ".";

  const sign = value < 0 && !isNegativeOnly ? "-" : "";
  return `${sign}${section.prefix}${digits}${section.suffix}`.trim();
}

export function formatValue(
  value: number,
  formatCode: string | undefined,
): string {
  if (!formatCode || formatCode === "General") {
    if (Number.isInteger(value)) return String(value);
    return parseFloat(value.toFixed(2)).toString();
  }

  const officeNumber = formatOfficeNumber(value, formatCode);
  if (officeNumber !== undefined) return officeNumber;

  const decMatch = formatCode.match(/\.(0+|#+)/);
  if (decMatch) {
    const decimals = decMatch[1].length;
    return parseFloat(value.toFixed(decimals)).toString();
  }

  if (/^[#0,]+$/.test(formatCode.replace(/[[\]"\\]/g, ""))) {
    return Math.round(value).toString();
  }

  if (Number.isInteger(value)) return String(value);
  return parseFloat(value.toFixed(2)).toString();
}

export function extractNumericValues(refNode: SafeXmlNode): number[] {
  return extractNumericValuesWithBlanks(refNode).values;
}

interface NumericValuesWithBlanks {
  values: number[];
  blankIndices: Set<number>;
}

export function extractNumericValuesWithBlanks(
  refNode: SafeXmlNode,
): NumericValuesWithBlanks {
  const cache = findNumericCache(refNode);

  if (!cache.exists()) return { values: [], blankIndices: new Set() };

  const pointLimit = getCachePointLimit(cache);
  const values: number[] = Array.from({ length: pointLimit }, () => 0);
  const blankIndices = new Set<number>();
  for (let i = 0; i < pointLimit; i++) blankIndices.add(i);

  for (const pt of cache.children("pt")) {
    const idx = pt.numAttr("idx");
    if (isCachePointInRange(idx, pointLimit)) {
      const raw = pt.child("v").text().trim();
      const v = parseFloat(raw);
      if (raw !== "" && !isNaN(v)) {
        values[idx] = v;
        blankIndices.delete(idx);
      }
    }
  }

  return { values, blankIndices };
}

function extractNumericValuesAsStrings(cache: SafeXmlNode): string[] {
  const pointLimit = getCachePointLimit(cache);
  const values: string[] = Array.from({ length: pointLimit }, () => "");

  const fc = cache.child("formatCode").text();
  const isDateFmt = fc && /[yYmMdD]/.test(fc) && !/[#0]/.test(fc);

  for (const pt of cache.children("pt")) {
    const idx = pt.numAttr("idx");
    if (isCachePointInRange(idx, pointLimit)) {
      const raw = pt.child("v").text();
      if (isDateFmt && raw) {
        values[idx] = excelSerialToDateString(parseFloat(raw));
      } else {
        values[idx] = raw;
      }
    }
  }

  return values;
}

export function excelSerialToDateString(serial: number): string {
  if (!Number.isFinite(serial) || serial < 1) return String(serial);
  const adjusted = serial > 59 ? serial - 1 : serial;
  const epochUtc = Date.UTC(1899, 11, 31);
  const date = new Date(epochUtc + adjusted * 86400000);
  return `${date.getUTCFullYear()}/${date.getUTCMonth() + 1}/${date.getUTCDate()}`;
}
