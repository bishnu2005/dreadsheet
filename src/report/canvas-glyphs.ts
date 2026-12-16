/**
 * Draws words the PDF's standard fonts cannot write (pdf-text.ts) with the
 * browser's own fonts on a canvas, as PNG pictures. Nothing is downloaded:
 * the fonts are the ones the computer already shows the workbook with.
 */
import type { GlyphPainter } from "./pdf-text";

/** Canvas pixels per PDF point: sharp enough to print. */
const SCALE = 4;

function fontOf(size: number, bold: boolean): string {
  return `${bold ? "700" : "400"} ${size * SCALE}px sans-serif`;
}

/** The painter for this browser, or undefined where a canvas cannot draw. */
export function canvasPainter(): GlyphPainter | undefined {
  const probe = document.createElement("canvas").getContext("2d");
  if (probe === null) return undefined;
  return {
    measure(text, size, bold) {
      probe.font = fontOf(size, bold);
      return probe.measureText(text).width / SCALE;
    },
    async paint(text, size, bold, color) {
      probe.font = fontOf(size, bold);
      const metrics = probe.measureText(text);
      const ascent = Math.ceil(Math.max(metrics.actualBoundingBoxAscent, size * SCALE * 0.8)) + 2;
      const descent = Math.ceil(Math.max(metrics.actualBoundingBoxDescent, size * SCALE * 0.2)) + 2;
      const canvas = document.createElement("canvas");
      canvas.width = Math.max(1, Math.ceil(metrics.width));
      canvas.height = ascent + descent;
      const draw = canvas.getContext("2d");
      if (draw !== null) {
        draw.font = fontOf(size, bold);
        draw.fillStyle = color;
        draw.fillText(text, 0, ascent);
      }
      const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, "image/png"));
      if (draw === null || blob === null) throw new Error("This browser could not draw the text of the report.");
      return { png: new Uint8Array(await blob.arrayBuffer()), width: canvas.width / SCALE, height: canvas.height / SCALE, descent: descent / SCALE };
    },
  };
}
