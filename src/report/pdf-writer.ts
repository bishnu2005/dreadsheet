/**
 * Pages of text, boxes, and rules for the PDF report, filled from the top
 * down. Only pdf-report.ts uses it; both load with the report (make-report.ts).
 */
import { type PDFDocument, type PDFFont, type PDFImage, type PDFPage, type RGB, rgb, StandardFonts } from "pdf-lib";
import { type GlyphPainter, pieces, plainLine, withoutForeign, wrap } from "./pdf-text";
import type { ReportTone } from "./report-model";

/** A4, in points. */
export const PAGE = { width: 595.28, height: 841.89 } as const;
export const MARGIN = 46;
/** Nothing but the footer goes below this. */
export const BOTTOM = 58;
/** Room between the margins. */
export const WIDTH = PAGE.width - 2 * MARGIN;

const HEX = {
  ink: "#181a17",
  pencil: "#5e655a",
  grid: "#d4d9cc",
  lime: "#b7e479",
  red: "#b0141e",
  redWash: "#fcebec",
  cool: "#1d5d78",
  coolWash: "#e2eef3",
  wash: "#eef1e8",
  white: "#ffffff",
} as const;

export type Ink = keyof typeof HEX;

export function rgbOf(name: Ink): RGB {
  const value = Number.parseInt(HEX[name].slice(1), 16);
  return rgb(((value >> 16) & 255) / 255, ((value >> 8) & 255) / 255, (value & 255) / 255);
}

/** Red for what broke, steel blue for what is fixed or held, as in the app. */
export const TONE: Readonly<Record<ReportTone, { readonly text: Ink; readonly fill: Ink }>> = {
  good: { text: "cool", fill: "coolWash" },
  bad: { text: "red", fill: "redWash" },
  open: { text: "ink", fill: "wash" },
  plain: { text: "ink", fill: "white" },
};

type FontName = "regular" | "bold" | "mono";

export interface TextStyle {
  readonly font?: FontName;
  readonly size?: number;
  readonly color?: Ink;
  /** Breaks after operators too. */
  readonly formula?: boolean;
}

interface Picture {
  readonly image: PDFImage;
  readonly width: number;
  readonly height: number;
  readonly descent: number;
}

export class Writer {
  /** The next thing is drawn below this; every method moves it down past what it drew. */
  y = PAGE.height - MARGIN;
  page: PDFPage;
  private readonly widths = new Map<string, number>();
  private readonly pictures = new Map<string, Picture>();

  private constructor(
    readonly doc: PDFDocument,
    private readonly fonts: Readonly<Record<FontName, PDFFont>>,
    private readonly characters: ReadonlySet<number>,
    private readonly painter: GlyphPainter | undefined,
  ) {
    this.page = doc.addPage([PAGE.width, PAGE.height]);
  }

  static async create(doc: PDFDocument, painter: GlyphPainter | undefined): Promise<Writer> {
    const [regular, bold, mono] = await Promise.all([doc.embedFont(StandardFonts.Helvetica), doc.embedFont(StandardFonts.HelveticaBold), doc.embedFont(StandardFonts.Courier)]);
    return new Writer(doc, { regular, bold, mono }, new Set(regular.getCharacterSet()), painter);
  }

  private readonly supports = (codePoint: number): boolean => this.characters.has(codePoint);

  newPage(): void {
    this.page = this.doc.addPage([PAGE.width, PAGE.height]);
    this.y = PAGE.height - MARGIN;
  }

  /** Starts a new page when fewer than `height` points are left; says whether it did. */
  ensure(height: number): boolean {
    if (this.y - height >= BOTTOM) return false;
    this.newPage();
    return true;
  }

  gap(points: number): void {
    this.y -= points;
  }

  measure(text: string, font: FontName, size: number): number {
    const id = `${font}:${size}:${text}`;
    const known = this.widths.get(id);
    if (known !== undefined) return known;
    let width = 0;
    for (const piece of pieces(text, this.supports)) {
      width +=
        piece.foreign && this.painter !== undefined
          ? this.painter.measure(piece.text, size, font === "bold")
          : this.fonts[font].widthOfTextAtSize(withoutForeign(piece.text, this.supports), size);
    }
    this.widths.set(id, width);
    return width;
  }

  lines(text: string, width: number, style: TextStyle = {}): string[] {
    const { font = "regular", size = 9.5, formula = false } = style;
    return wrap(plainLine(text), width, (part) => this.measure(part, font, size), formula);
  }

  private async picture(painter: GlyphPainter, text: string, size: number, font: FontName, color: Ink): Promise<Picture> {
    const id = `${font}:${size}:${color}:${text}`;
    const known = this.pictures.get(id);
    if (known !== undefined) return known;
    const painted = await painter.paint(text, size, font === "bold", HEX[color]);
    const picture = { image: await this.doc.embedPng(painted.png), width: painted.width, height: painted.height, descent: painted.descent };
    this.pictures.set(id, picture);
    return picture;
  }

  /** One line of text with its baseline at `y`. Does not move `this.y`. */
  async line(text: string, x: number, y: number, style: TextStyle = {}): Promise<void> {
    const { font = "regular", size = 9.5, color = "ink" } = style;
    let at = x;
    for (const piece of pieces(plainLine(text), this.supports)) {
      if (piece.foreign && this.painter !== undefined) {
        const picture = await this.picture(this.painter, piece.text, size, font, color);
        this.page.drawImage(picture.image, { x: at, y: y - picture.descent, width: picture.width, height: picture.height });
        at += picture.width;
        continue;
      }
      const shown = withoutForeign(piece.text, this.supports);
      this.page.drawText(shown, { x: at, y, size, font: this.fonts[font], color: rgbOf(color) });
      at += this.fonts[font].widthOfTextAtSize(shown, size);
    }
  }

  /** A wrapped paragraph; each line may start a new page. */
  async paragraph(text: string, style: TextStyle & { readonly indent?: number; readonly bullet?: boolean } = {}): Promise<void> {
    const { size = 9.5, indent = 0, bullet = false } = style;
    const left = indent + (bullet ? 11 : 0);
    const height = size * 1.36;
    for (const [i, part] of this.lines(text, WIDTH - left, style).entries()) {
      this.ensure(height);
      this.y -= height;
      if (bullet && i === 0) this.box(MARGIN + indent + 1, this.y + size * 0.22, 3.4, 3.4, "ink");
      await this.line(part, MARGIN + left, this.y, style);
    }
  }

  box(x: number, y: number, width: number, height: number, fill: Ink, border?: { readonly color: Ink; readonly width: number }): void {
    this.page.drawRectangle({ x, y, width, height, color: rgbOf(fill), ...(border === undefined ? {} : { borderColor: rgbOf(border.color), borderWidth: border.width }) });
  }

  rule(thickness: number, color: Ink = "ink"): void {
    this.box(MARGIN, this.y - thickness, WIDTH, thickness, color);
    this.y -= thickness;
  }

  /** A section title over an ink rule, kept on one page with the next `follow` points. */
  async heading(text: string, follow = 46): Promise<void> {
    if (!this.ensure(38 + follow)) this.gap(12);
    this.gap(12);
    await this.line(text.toUpperCase(), MARGIN, this.y, { font: "bold", size: 11.5 });
    this.gap(5);
    this.rule(1.6);
    this.gap(4);
  }

  /** A label, and its value wrapped beside it. */
  async fact(label: string, value: string, style: TextStyle = {}): Promise<void> {
    const labelWidth = 128;
    const size = style.size ?? 9.5;
    const height = Math.max(size, 9) * 1.36;
    for (const [i, part] of this.lines(value, WIDTH - labelWidth, style).entries()) {
      this.ensure(height);
      this.y -= height;
      if (i === 0) await this.line(label, MARGIN, this.y, { size: 9, color: "pencil" });
      await this.line(part, MARGIN + labelWidth, this.y, { ...style, size });
    }
    this.gap(1.5);
  }

  /** A bordered label such as FIXED AND VERIFIED at the right margin, on the line at `this.y`. Returns its width. */
  async badge(text: string, tone: ReportTone): Promise<number> {
    const label = text.toUpperCase();
    const width = this.measure(label, "bold", 7.5) + 12;
    this.box(MARGIN + WIDTH - width, this.y - 4, width, 14, TONE[tone].fill, { color: TONE[tone].text, width: 1.2 });
    await this.line(label, MARGIN + WIDTH - width + 6, this.y, { font: "bold", size: 7.5, color: TONE[tone].text });
    return width;
  }
}
