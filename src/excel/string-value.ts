import { quotedTextEnd } from '../model/formula-reference-token.js';

/** Protect literal _xHHHH_ sequences before escaping characters ExcelJS normalizes or drops. */
export function encodeSharedText(text: string): string {
  return text
    .replace(/_(?=x[\da-f]{4}_)/gi, '_x005F_')
    .replaceAll('\r', '_x000D_')
    .replaceAll('\u007f', '_x007F_');
}

/** XLSX text escapes decode once. An escaped underscore can introduce a literal escape spelling. */
export function decodeExcelText(text: string): string {
  return text.replace(/_x([\da-fA-F]{4})_/g, (_, hex: string) =>
    String.fromCharCode(Number.parseInt(hex, 16)),
  );
}

/** Excel delimits formula string literals with double quotes and doubles embedded double quotes. */
export const excelFormulaString = (value: string) => '"' + value.replaceAll('"', '""') + '"';

/** Translate editor single-quoted text, leaving Excel string literals and sheet qualifiers intact. */
export function excelFormulaQuotes(formula: string): string {
  if (!formula.includes("'")) return formula;
  let cursor = 0;
  const parts: string[] = [];
  for (let i = 0; i < formula.length; i++) {
    const quote = formula[i];
    if (quote !== "'" && quote !== '"') continue;
    const end = quotedTextEnd(formula, i);
    if (end === null) break;
    if (quote === "'" && formula[end] !== '!') {
      const value = formula.slice(i + 1, end - 1).replaceAll("''", "'");
      parts.push(formula.slice(cursor, i), excelFormulaString(value));
      cursor = end;
    }
    i = end - 1;
  }
  return parts.join('') + formula.slice(cursor);
}
