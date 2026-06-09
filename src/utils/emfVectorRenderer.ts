/**
 * EMF (Enhanced Metafile) vector renderer.
 *
 * Many PPTX templates (especially WPS / Chinese "手绘" hand-drawn templates) embed
 * illustrations as genuine vector EMF metafiles built from GDI path records — filled
 * Bézier/polygon paths with solid brushes — rather than embedded PDFs or bitmaps.
 *
 * This module interprets the common GDI drawing-record subset and rasterises it to a
 * Canvas so those illustrations render instead of falling back to an "Unsupported"
 * placeholder. It is intentionally scoped to the records produced by PowerPoint/WPS
 * vector exports; unsupported records are skipped gracefully.
 *
 * EMF record format: each record is { type: u32, size: u32, ...data }.
 */

// EMF record types (MS-EMF)
const EMR_HEADER = 1;
const EMR_POLYBEZIER = 2;
const EMR_POLYGON = 3;
const EMR_POLYLINE = 4;
const EMR_POLYBEZIERTO = 5;
const EMR_POLYLINETO = 6;
const EMR_SETWINDOWEXTEX = 9;
const EMR_SETWINDOWORGEX = 10;
const EMR_SETVIEWPORTEXTEX = 11;
const EMR_SETVIEWPORTORGEX = 12;
const EMR_EOF = 14;
const EMR_SETMAPMODE = 17;
const EMR_SETPOLYFILLMODE = 19;
const EMR_SCALEVIEWPORTEXTEX = 31;
const EMR_SCALEWINDOWEXTEX = 32;
const EMR_MOVETOEX = 27;
const EMR_SETWORLDTRANSFORM = 35;
const EMR_MODIFYWORLDTRANSFORM = 36;
const EMR_SELECTOBJECT = 37;
const EMR_CREATEPEN = 38;
const EMR_CREATEBRUSHINDIRECT = 39;
const EMR_DELETEOBJECT = 40;
const EMR_ELLIPSE = 42;
const EMR_RECTANGLE = 43;
const EMR_LINETO = 54;
const EMR_BEGINPATH = 59;
const EMR_ENDPATH = 60;
const EMR_CLOSEFIGURE = 61;
const EMR_FILLPATH = 62;
const EMR_STROKEANDFILLPATH = 63;
const EMR_STROKEPATH = 64;
const EMR_POLYBEZIER16 = 85;
const EMR_POLYGON16 = 86;
const EMR_POLYLINE16 = 87;
const EMR_POLYBEZIERTO16 = 88;
const EMR_POLYLINETO16 = 89;
const EMR_POLYPOLYLINE16 = 90;
const EMR_POLYPOLYGON16 = 91;
const EMR_EXTCREATEPEN = 95;

const EMF_SIGNATURE = 0x464d4520; // " EMF" at byte offset 40

// Brush styles
const BS_SOLID = 0;
const BS_NULL = 1;
// Pen styles
const PS_NULL = 5;

const MAX_CANVAS_DIMENSION = 4096;
const DEFAULT_TARGET_DIMENSION = 1024;

interface RgbColor {
  r: number;
  g: number;
  b: number;
}

interface BrushObject {
  kind: 'brush';
  noFill: boolean;
  color: RgbColor;
}

interface PenObject {
  kind: 'pen';
  noStroke: boolean;
  color: RgbColor;
  width: number;
}

type GdiObject = BrushObject | PenObject;

export interface EmfVectorRenderOptions {
  /** Desired output width in CSS pixels; used to pick a supersample scale for crisp curves. */
  targetWidth?: number;
  /** Desired output height in CSS pixels. */
  targetHeight?: number;
}

function colorRef(value: number): RgbColor {
  // COLORREF = 0x00bbggrr
  return { r: value & 0xff, g: (value >> 8) & 0xff, b: (value >> 16) & 0xff };
}

function cssColor(c: RgbColor): string {
  return `rgb(${c.r}, ${c.g}, ${c.b})`;
}

/**
 * Render the vector content of an EMF file to a Canvas. Returns null when the file is
 * not a valid EMF, has no drawable content, or the environment lacks canvas support.
 */
export function renderEmfVectorToCanvas(
  data: Uint8Array,
  options: EmfVectorRenderOptions = {},
): HTMLCanvasElement | null {
  if (data.length < 88) return null;
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (view.getUint32(40, true) !== EMF_SIGNATURE) return null;

  // Bounds rectangle (device units) from header — defines the drawing extent.
  const boundsLeft = view.getInt32(8, true);
  const boundsTop = view.getInt32(12, true);
  const boundsRight = view.getInt32(16, true);
  const boundsBottom = view.getInt32(20, true);
  let boundsW = boundsRight - boundsLeft + 1;
  let boundsH = boundsBottom - boundsTop + 1;
  if (!(boundsW > 0) || !(boundsH > 0) || boundsW > 100000 || boundsH > 100000) {
    return null;
  }

  // Pick a supersample scale so curves stay crisp when the picture is displayed larger
  // than its device bounds, capped to keep the canvas within memory limits.
  const targetW = options.targetWidth ?? DEFAULT_TARGET_DIMENSION;
  const targetH = options.targetHeight ?? DEFAULT_TARGET_DIMENSION;
  let renderScale = Math.max(targetW / boundsW, targetH / boundsH);
  if (!Number.isFinite(renderScale) || renderScale < 1) renderScale = 1;
  renderScale = Math.min(renderScale, MAX_CANVAS_DIMENSION / boundsW, MAX_CANVAS_DIMENSION / boundsH);
  if (!(renderScale > 0)) renderScale = 1;

  const canvasW = Math.max(1, Math.round(boundsW * renderScale));
  const canvasH = Math.max(1, Math.round(boundsH * renderScale));

  let canvas: HTMLCanvasElement;
  try {
    canvas = document.createElement('canvas');
  } catch {
    return null;
  }
  canvas.width = canvasW;
  canvas.height = canvasH;
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;

  // --- Device context state ---
  const winOrg = { x: 0, y: 0 };
  const winExt = { x: boundsW, y: boundsH };
  const vpOrg = { x: 0, y: 0 };
  const vpExt = { x: boundsW, y: boundsH };
  let polyFillRule: CanvasFillRule = 'evenodd'; // ALTERNATE default
  const objects = new Map<number, GdiObject>();
  let currentBrush: BrushObject = { kind: 'brush', noFill: false, color: { r: 0, g: 0, b: 0 } };
  let currentPen: PenObject = {
    kind: 'pen',
    noStroke: false,
    color: { r: 0, g: 0, b: 0 },
    width: 1,
  };
  let curX = 0;
  let curY = 0;
  let inPath = false;
  let drewSomething = false;

  // Logical → canvas transform. device = (logical - winOrg) * (vpExt/winExt) + vpOrg;
  // canvas = (device - boundsOrigin) * renderScale.
  const applyTransform = () => {
    const sx = winExt.x !== 0 ? vpExt.x / winExt.x : 1;
    const sy = winExt.y !== 0 ? vpExt.y / winExt.y : 1;
    const a = sx * renderScale;
    const d = sy * renderScale;
    const e = (vpOrg.x - winOrg.x * sx - boundsLeft) * renderScale;
    const f = (vpOrg.y - winOrg.y * sy - boundsTop) * renderScale;
    ctx.setTransform(a, 0, 0, d, e, f);
  };
  applyTransform();

  const beginIfNeeded = () => {
    if (!inPath) ctx.beginPath();
  };
  const fillCurrent = () => {
    if (!currentBrush.noFill) {
      ctx.fillStyle = cssColor(currentBrush.color);
      ctx.fill(polyFillRule);
      drewSomething = true;
    }
  };
  const strokeCurrent = () => {
    if (!currentPen.noStroke) {
      const sx = winExt.x !== 0 ? Math.abs(vpExt.x / winExt.x) : 1;
      ctx.strokeStyle = cssColor(currentPen.color);
      ctx.lineWidth = Math.max(currentPen.width, 1 / (sx * renderScale || 1));
      ctx.stroke();
      drewSomething = true;
    }
  };

  // 16-bit POINTS array starting at a byte offset; returns array of {x,y}.
  const readPoints16 = (start: number, count: number): { x: number; y: number }[] => {
    const pts: { x: number; y: number }[] = [];
    for (let i = 0; i < count; i++) {
      const p = start + i * 4;
      if (p + 4 > data.length) break;
      pts.push({ x: view.getInt16(p, true), y: view.getInt16(p + 2, true) });
    }
    return pts;
  };
  const readPoints32 = (start: number, count: number): { x: number; y: number }[] => {
    const pts: { x: number; y: number }[] = [];
    for (let i = 0; i < count; i++) {
      const p = start + i * 8;
      if (p + 8 > data.length) break;
      pts.push({ x: view.getInt32(p, true), y: view.getInt32(p + 4, true) });
    }
    return pts;
  };

  let offset = 0;
  let recordCount = 0;
  const MAX_RECORDS = 100000;
  while (offset + 8 <= data.length && recordCount < MAX_RECORDS) {
    const type = view.getUint32(offset, true);
    const size = view.getUint32(offset + 4, true);
    if (size < 8 || offset + size > data.length) break;
    recordCount++;

    switch (type) {
      case EMR_HEADER:
        break;
      case EMR_EOF:
        offset = data.length; // terminate
        break;

      case EMR_SETMAPMODE:
        // We always derive scale from window/viewport extents, so map mode is implicit.
        break;
      case EMR_SETWINDOWORGEX:
        winOrg.x = view.getInt32(offset + 8, true);
        winOrg.y = view.getInt32(offset + 12, true);
        applyTransform();
        break;
      case EMR_SETWINDOWEXTEX:
        winExt.x = view.getInt32(offset + 8, true);
        winExt.y = view.getInt32(offset + 12, true);
        applyTransform();
        break;
      case EMR_SETVIEWPORTORGEX:
        vpOrg.x = view.getInt32(offset + 8, true);
        vpOrg.y = view.getInt32(offset + 12, true);
        applyTransform();
        break;
      case EMR_SETVIEWPORTEXTEX:
        vpExt.x = view.getInt32(offset + 8, true);
        vpExt.y = view.getInt32(offset + 12, true);
        applyTransform();
        break;
      case EMR_SCALEWINDOWEXTEX: {
        const xNum = view.getInt32(offset + 8, true);
        const xDen = view.getInt32(offset + 12, true);
        const yNum = view.getInt32(offset + 16, true);
        const yDen = view.getInt32(offset + 20, true);
        if (xDen) winExt.x = Math.round((winExt.x * xNum) / xDen);
        if (yDen) winExt.y = Math.round((winExt.y * yNum) / yDen);
        applyTransform();
        break;
      }
      case EMR_SCALEVIEWPORTEXTEX: {
        const xNum = view.getInt32(offset + 8, true);
        const xDen = view.getInt32(offset + 12, true);
        const yNum = view.getInt32(offset + 16, true);
        const yDen = view.getInt32(offset + 20, true);
        if (xDen) vpExt.x = Math.round((vpExt.x * xNum) / xDen);
        if (yDen) vpExt.y = Math.round((vpExt.y * yNum) / yDen);
        applyTransform();
        break;
      }

      case EMR_SETPOLYFILLMODE: {
        const mode = view.getUint32(offset + 8, true);
        // 1 = ALTERNATE (even-odd), 2 = WINDING (non-zero)
        polyFillRule = mode === 2 ? 'nonzero' : 'evenodd';
        break;
      }

      case EMR_CREATEBRUSHINDIRECT: {
        const ih = view.getUint32(offset + 8, true);
        const style = view.getUint32(offset + 12, true);
        const color = colorRef(view.getUint32(offset + 16, true));
        objects.set(ih, {
          kind: 'brush',
          noFill: style === BS_NULL,
          color,
        });
        break;
      }
      case EMR_CREATEPEN: {
        const ih = view.getUint32(offset + 8, true);
        const style = view.getUint32(offset + 12, true);
        const width = view.getInt32(offset + 16, true); // POINTL.x = width
        const color = colorRef(view.getUint32(offset + 24, true));
        objects.set(ih, {
          kind: 'pen',
          noStroke: style === PS_NULL,
          color,
          width: width || 1,
        });
        break;
      }
      case EMR_EXTCREATEPEN: {
        const ih = view.getUint32(offset + 8, true);
        // ExtLogPen begins after ihPen(4) + offBmi/cbBmi/offBits/cbBits(16) = +28
        const elp = offset + 8 + 4 + 16;
        if (elp + 16 <= data.length) {
          const penStyle = view.getUint32(elp, true) & 0xff; // low byte = PS_* style
          const width = view.getUint32(elp + 4, true);
          const color = colorRef(view.getUint32(elp + 12, true));
          objects.set(ih, {
            kind: 'pen',
            noStroke: penStyle === PS_NULL,
            color,
            width: width || 1,
          });
        }
        break;
      }
      case EMR_SELECTOBJECT: {
        const ih = view.getUint32(offset + 8, true);
        // Stock objects have the high bit set; ignore (keep current defaults).
        if ((ih & 0x80000000) === 0) {
          const obj = objects.get(ih);
          if (obj?.kind === 'brush') currentBrush = obj;
          else if (obj?.kind === 'pen') currentPen = obj;
        }
        break;
      }
      case EMR_DELETEOBJECT: {
        const ih = view.getUint32(offset + 8, true);
        objects.delete(ih);
        break;
      }

      case EMR_BEGINPATH:
        ctx.beginPath();
        inPath = true;
        break;
      case EMR_ENDPATH:
        inPath = false;
        break;
      case EMR_CLOSEFIGURE:
        ctx.closePath();
        break;
      case EMR_FILLPATH:
        fillCurrent();
        break;
      case EMR_STROKEANDFILLPATH:
        fillCurrent();
        strokeCurrent();
        break;
      case EMR_STROKEPATH:
        strokeCurrent();
        break;

      case EMR_MOVETOEX:
        curX = view.getInt32(offset + 8, true);
        curY = view.getInt32(offset + 12, true);
        beginIfNeeded();
        ctx.moveTo(curX, curY);
        break;
      case EMR_LINETO:
        curX = view.getInt32(offset + 8, true);
        curY = view.getInt32(offset + 12, true);
        ctx.lineTo(curX, curY);
        break;

      case EMR_POLYBEZIERTO16:
      case EMR_POLYLINETO16: {
        const count = view.getUint32(offset + 24, true);
        const pts = readPoints16(offset + 28, count);
        beginIfNeeded();
        if (type === EMR_POLYBEZIERTO16) {
          for (let i = 0; i + 2 < pts.length; i += 3) {
            ctx.bezierCurveTo(pts[i].x, pts[i].y, pts[i + 1].x, pts[i + 1].y, pts[i + 2].x, pts[i + 2].y);
          }
        } else {
          for (const p of pts) ctx.lineTo(p.x, p.y);
        }
        if (pts.length) {
          curX = pts[pts.length - 1].x;
          curY = pts[pts.length - 1].y;
        }
        break;
      }
      case EMR_POLYBEZIER16:
      case EMR_POLYLINE16:
      case EMR_POLYGON16: {
        const count = view.getUint32(offset + 24, true);
        const pts = readPoints16(offset + 28, count);
        if (!pts.length) break;
        const immediate = !inPath;
        if (immediate) ctx.beginPath();
        ctx.moveTo(pts[0].x, pts[0].y);
        if (type === EMR_POLYBEZIER16) {
          for (let i = 1; i + 2 < pts.length; i += 3) {
            ctx.bezierCurveTo(pts[i].x, pts[i].y, pts[i + 1].x, pts[i + 1].y, pts[i + 2].x, pts[i + 2].y);
          }
        } else {
          for (let i = 1; i < pts.length; i++) ctx.lineTo(pts[i].x, pts[i].y);
        }
        if (type === EMR_POLYGON16) ctx.closePath();
        curX = pts[pts.length - 1].x;
        curY = pts[pts.length - 1].y;
        if (immediate) {
          if (type === EMR_POLYGON16) fillCurrent();
          strokeCurrent();
        }
        break;
      }
      case EMR_POLYPOLYGON16: {
        const nPolys = view.getUint32(offset + 24, true);
        const totalCount = view.getUint32(offset + 28, true);
        const countsStart = offset + 32;
        const polyCounts: number[] = [];
        for (let i = 0; i < nPolys && i < 10000; i++) {
          const p = countsStart + i * 4;
          if (p + 4 > data.length) break;
          polyCounts.push(view.getUint32(p, true));
        }
        const ptStart = countsStart + nPolys * 4;
        const immediate = !inPath;
        if (immediate) ctx.beginPath();
        let consumed = 0;
        for (const pc of polyCounts) {
          if (consumed + pc > totalCount) break;
          const pts = readPoints16(ptStart + consumed * 4, pc);
          if (pts.length) {
            ctx.moveTo(pts[0].x, pts[0].y);
            for (let i = 1; i < pts.length; i++) ctx.lineTo(pts[i].x, pts[i].y);
            ctx.closePath();
            curX = pts[pts.length - 1].x;
            curY = pts[pts.length - 1].y;
          }
          consumed += pc;
        }
        if (immediate) {
          fillCurrent();
          strokeCurrent();
        }
        break;
      }

      case EMR_POLYBEZIER:
      case EMR_POLYLINE:
      case EMR_POLYGON: {
        const count = view.getUint32(offset + 24, true);
        const pts = readPoints32(offset + 28, count);
        if (!pts.length) break;
        const immediate = !inPath;
        if (immediate) ctx.beginPath();
        ctx.moveTo(pts[0].x, pts[0].y);
        if (type === EMR_POLYBEZIER) {
          for (let i = 1; i + 2 < pts.length; i += 3) {
            ctx.bezierCurveTo(pts[i].x, pts[i].y, pts[i + 1].x, pts[i + 1].y, pts[i + 2].x, pts[i + 2].y);
          }
        } else {
          for (let i = 1; i < pts.length; i++) ctx.lineTo(pts[i].x, pts[i].y);
        }
        if (type === EMR_POLYGON) ctx.closePath();
        curX = pts[pts.length - 1].x;
        curY = pts[pts.length - 1].y;
        if (immediate) {
          if (type === EMR_POLYGON) fillCurrent();
          strokeCurrent();
        }
        break;
      }
      case EMR_POLYBEZIERTO:
      case EMR_POLYLINETO: {
        const count = view.getUint32(offset + 24, true);
        const pts = readPoints32(offset + 28, count);
        beginIfNeeded();
        if (type === EMR_POLYBEZIERTO) {
          for (let i = 0; i + 2 < pts.length; i += 3) {
            ctx.bezierCurveTo(pts[i].x, pts[i].y, pts[i + 1].x, pts[i + 1].y, pts[i + 2].x, pts[i + 2].y);
          }
        } else {
          for (const p of pts) ctx.lineTo(p.x, p.y);
        }
        if (pts.length) {
          curX = pts[pts.length - 1].x;
          curY = pts[pts.length - 1].y;
        }
        break;
      }

      case EMR_RECTANGLE:
      case EMR_ELLIPSE: {
        const l = view.getInt32(offset + 8, true);
        const t = view.getInt32(offset + 12, true);
        const r = view.getInt32(offset + 16, true);
        const b = view.getInt32(offset + 20, true);
        ctx.beginPath();
        if (type === EMR_RECTANGLE) {
          ctx.rect(l, t, r - l, b - t);
        } else {
          const cx = (l + r) / 2;
          const cy = (t + b) / 2;
          ctx.ellipse(cx, cy, Math.abs(r - l) / 2, Math.abs(b - t) / 2, 0, 0, Math.PI * 2);
        }
        fillCurrent();
        strokeCurrent();
        break;
      }

      case EMR_SETWORLDTRANSFORM:
      case EMR_MODIFYWORLDTRANSFORM:
        // World transforms are uncommon in these exports; skipped (identity assumed).
        break;

      default:
        // Unknown/unsupported record — skip.
        break;
    }

    if (offset >= data.length) break;
    offset += size;
  }

  // Reset transform so callers / consumers see an untransformed canvas.
  ctx.setTransform(1, 0, 0, 1, 0, 0);

  return drewSomething ? canvas : null;
}
