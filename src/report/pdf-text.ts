/**
 * Text for the PDF report. The report uses the fonts every PDF reader already
 * has (Helvetica and Courier), so nothing is embedded or downloaded. Those
 * fonts hold the Western European characters only ("WinAnsi"). Workbooks name
 * sheets and rows in every script, so a word the fonts cannot write is drawn
 * as a small picture by a `GlyphPainter` (the browser's own fonts, through a
 * canvas: canvas-glyphs.ts). Without a painter, in Node, accents are dropped
 * and anything else becomes "?".
 */

export interface PaintedText {
  readonly png: Uint8Array;
  /** In points. `descent` is how far the picture reaches below the baseline. */
  readonly width: number;
  readonly height: number;
  readonly descent: number;
}

export interface GlyphPainter {
  measure(text: string, size: number, bold: boolean): number;
  paint(text: string, size: number, bold: boolean, color: string): Promise<PaintedText>;
}

/** Characters with an everyday spelling the standard fonts do have. */
const SPELLED: Readonly<Record<string, string>> = {
  "→": "->",
  "←": "<-",
  "≤": "<=",
  "≥": ">=",
  "≠": "<>",
  "−": "-",
  "\u00a0": " ",
  "\u202f": " ",
  "\u2009": " ",
};

/** `text` on one line: line breaks and tabs become spaces, control characters go, symbols are spelled out. */
export function plainLine(text: string): string {
  return text
    .replace(/[\t\r\n\u2028\u2029]+/g, " ")
    .replace(/[\u0000-\u001f\u007f\u200b\ufeff]/g, "")
    .replace(/[→←≤≥≠−\u00a0\u202f\u2009]/g, (symbol) => SPELLED[symbol] ?? symbol);
}

/** Letters Unicode does not split into a base letter and an accent. */
const BASE_LETTERS: Readonly<Record<string, string>> = { Ł: "L", ł: "l", Đ: "D", đ: "d", ı: "i", Ħ: "H", ħ: "h", Ŧ: "T", ŧ: "t" };

/** `text` in characters `supports` accepts, for a report made without a painter. */
export function withoutForeign(text: string, supports: (codePoint: number) => boolean): string {
  let out = "";
  for (const ch of text) {
    if (supports(ch.codePointAt(0) ?? 0)) {
      out += ch;
      continue;
    }
    const base = [...(BASE_LETTERS[ch] ?? ch).normalize("NFD")].filter((part) => !/\p{M}/u.test(part)).join("");
    out += base !== "" && [...base].every((part) => supports(part.codePointAt(0) ?? 0)) ? base : /\p{M}/u.test(ch) ? "" : "?";
  }
  return out;
}

export interface TextPiece {
  readonly text: string;
  /** The standard fonts cannot write it. */
  readonly foreign: boolean;
}

/**
 * `text` cut at spaces into pieces the fonts can write and pieces they
 * cannot. Neighbouring foreign words stay together, spaces included, so the
 * painter shapes and orders a whole phrase (Arabic, Hindi) at once.
 */
export function pieces(text: string, supports: (codePoint: number) => boolean): TextPiece[] {
  const out: { text: string; foreign: boolean }[] = [];
  let spaces = "";
  for (const part of text.split(/( +)/)) {
    if (part === "") continue;
    if (/^ +$/.test(part)) {
      spaces = part;
      continue;
    }
    const foreign = [...part].some((ch) => !supports(ch.codePointAt(0) ?? 0));
    const last = out[out.length - 1];
    if (last !== undefined && last.foreign === foreign) {
      last.text += spaces + part;
    } else {
      // The space between the two kinds goes to the side the fonts can write.
      if (last !== undefined && !last.foreign) last.text += spaces;
      out.push({ text: foreign ? part : spaces + part, foreign });
    }
    spaces = "";
  }
  return out;
}

/** Places a formula may break: after a comma, an operator, or an opening bracket. */
function formulaParts(text: string): string[] {
  return text.match(/[^,(/*+\-=<>&;]*[,(/*+\-=<>&;]+|[^,(/*+\-=<>&;]+$/g) ?? [text];
}

/**
 * `text` in lines no wider than `width`. Breaks at spaces; a formula also
 * after its operators; a word longer than a line anywhere.
 */
export function wrap(text: string, width: number, measure: (text: string) => number, formula = false): string[] {
  const units: { readonly text: string; readonly glue: string }[] = [];
  for (const word of text.split(" ")) {
    const parts = formula ? formulaParts(word) : [word];
    parts.forEach((part, i) => units.push({ text: part, glue: i === 0 ? " " : "" }));
  }
  const lines: string[] = [];
  let line = "";
  const push = () => {
    if (line !== "") lines.push(line);
    line = "";
  };
  for (const unit of units) {
    const joined = line === "" ? unit.text : line + unit.glue + unit.text;
    if (measure(joined) <= width) {
      line = joined;
      continue;
    }
    push();
    if (measure(unit.text) <= width) {
      line = unit.text;
      continue;
    }
    for (const ch of unit.text) {
      if (line !== "" && measure(line + ch) > width) push();
      line += ch;
    }
  }
  push();
  return lines.length === 0 ? [""] : lines;
}
