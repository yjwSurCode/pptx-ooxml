import { describe, it, expect, vi, afterEach } from 'vitest';
import { renderEmfVectorToCanvas } from '../../../src/utils/emfVectorRenderer';

/**
 * Minimal EMF byte-buffer builder. Each record is { type:u32, size:u32, ...payload }.
 * We only construct the record subset exercised by the renderer.
 */
class EmfBuilder {
  private records: Uint8Array[] = [];

  private rec(type: number, payload: Uint8Array = new Uint8Array(0)): void {
    const size = 8 + payload.length;
    const buf = new Uint8Array(size);
    const dv = new DataView(buf.buffer);
    dv.setUint32(0, type, true);
    dv.setUint32(4, size, true);
    buf.set(payload, 8);
    this.records.push(buf);
  }

  private static i32(values: number[]): Uint8Array {
    const buf = new Uint8Array(values.length * 4);
    const dv = new DataView(buf.buffer);
    values.forEach((v, i) => dv.setInt32(i * 4, v, true));
    return buf;
  }

  header(left: number, top: number, right: number, bottom: number): this {
    const payload = new Uint8Array(116 - 8);
    const dv = new DataView(payload.buffer);
    dv.setInt32(0, left, true); // rclBounds @ record offset 8
    dv.setInt32(4, top, true);
    dv.setInt32(8, right, true);
    dv.setInt32(12, bottom, true);
    dv.setUint32(32, 0x464d4520, true); // " EMF" signature @ record offset 40
    this.rec(1, payload);
    return this;
  }

  setWindowOrg(x: number, y: number): this {
    this.rec(10, EmfBuilder.i32([x, y]));
    return this;
  }
  setWindowExt(cx: number, cy: number): this {
    this.rec(9, EmfBuilder.i32([cx, cy]));
    return this;
  }
  setViewportOrg(x: number, y: number): this {
    this.rec(12, EmfBuilder.i32([x, y]));
    return this;
  }
  setViewportExt(cx: number, cy: number): this {
    this.rec(11, EmfBuilder.i32([cx, cy]));
    return this;
  }
  setPolyFillMode(mode: number): this {
    this.rec(19, EmfBuilder.i32([mode]));
    return this;
  }
  createBrush(ih: number, style: number, colorRef: number): this {
    const buf = new Uint8Array(16);
    const dv = new DataView(buf.buffer);
    dv.setUint32(0, ih, true);
    dv.setUint32(4, style, true);
    dv.setUint32(8, colorRef >>> 0, true);
    this.rec(39, buf);
    return this;
  }
  selectObject(ih: number): this {
    this.rec(37, EmfBuilder.i32([ih]));
    return this;
  }
  beginPath(): this {
    this.rec(59);
    return this;
  }
  endPath(): this {
    this.rec(60);
    return this;
  }
  closeFigure(): this {
    this.rec(61);
    return this;
  }
  fillPath(): this {
    this.rec(62, new Uint8Array(16));
    return this;
  }
  moveToEx(x: number, y: number): this {
    this.rec(27, EmfBuilder.i32([x, y]));
    return this;
  }
  polyBezierTo16(points: [number, number][]): this {
    // rclBounds(16) + count(4) + points(int16 pairs)
    const buf = new Uint8Array(16 + 4 + points.length * 4);
    const dv = new DataView(buf.buffer);
    dv.setUint32(16, points.length, true);
    points.forEach(([x, y], i) => {
      dv.setInt16(20 + i * 4, x, true);
      dv.setInt16(20 + i * 4 + 2, y, true);
    });
    this.rec(88, buf);
    return this;
  }
  eof(): this {
    this.rec(14, new Uint8Array(12));
    return this;
  }

  build(): Uint8Array {
    const total = this.records.reduce((n, r) => n + r.length, 0);
    const out = new Uint8Array(total);
    let off = 0;
    for (const r of this.records) {
      out.set(r, off);
      off += r.length;
    }
    return out;
  }
}

interface RecordingCtx {
  beginPath: ReturnType<typeof vi.fn>;
  moveTo: ReturnType<typeof vi.fn>;
  lineTo: ReturnType<typeof vi.fn>;
  bezierCurveTo: ReturnType<typeof vi.fn>;
  closePath: ReturnType<typeof vi.fn>;
  fill: ReturnType<typeof vi.fn>;
  stroke: ReturnType<typeof vi.fn>;
  rect: ReturnType<typeof vi.fn>;
  ellipse: ReturnType<typeof vi.fn>;
  setTransform: ReturnType<typeof vi.fn>;
  fillStyle: string;
  strokeStyle: string;
  lineWidth: number;
  fillCalls: { rule: unknown; style: string }[];
}

function installCanvasMock(): RecordingCtx {
  const ctx = {
    fillStyle: '',
    strokeStyle: '',
    lineWidth: 1,
    fillCalls: [] as { rule: unknown; style: string }[],
  } as RecordingCtx;
  ctx.beginPath = vi.fn();
  ctx.moveTo = vi.fn();
  ctx.lineTo = vi.fn();
  ctx.bezierCurveTo = vi.fn();
  ctx.closePath = vi.fn();
  ctx.stroke = vi.fn();
  ctx.rect = vi.fn();
  ctx.ellipse = vi.fn();
  ctx.setTransform = vi.fn();
  ctx.fill = vi.fn((rule?: unknown) => {
    ctx.fillCalls.push({ rule, style: ctx.fillStyle });
  });

  const originalCreateElement = document.createElement.bind(document);
  vi.spyOn(document, 'createElement').mockImplementation((tag: string) => {
    if (tag === 'canvas') {
      return {
        width: 0,
        height: 0,
        getContext: vi.fn(() => ctx),
        toBlob: vi.fn(),
      } as unknown as HTMLCanvasElement;
    }
    return originalCreateElement(tag);
  });

  return ctx;
}

describe('renderEmfVectorToCanvas', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('returns null for buffers that are too small', () => {
    expect(renderEmfVectorToCanvas(new Uint8Array(10))).toBeNull();
  });

  it('returns null when the EMF signature is missing', () => {
    const buf = new Uint8Array(128); // valid size, but no " EMF" signature at offset 40
    expect(renderEmfVectorToCanvas(buf)).toBeNull();
  });

  it('renders a filled bezier path with the selected brush color', () => {
    const ctx = installCanvasMock();
    const data = new EmfBuilder()
      .header(0, 0, 99, 49)
      .setWindowOrg(0, 0)
      .setWindowExt(100, 50)
      .setViewportOrg(0, 0)
      .setViewportExt(100, 50)
      .createBrush(1, 0 /* BS_SOLID */, 0x000000ff /* red COLORREF 0x00bbggrr */)
      .selectObject(1)
      .beginPath()
      .moveToEx(10, 10)
      .polyBezierTo16([
        [20, 10],
        [20, 20],
        [10, 20],
      ])
      .closeFigure()
      .endPath()
      .fillPath()
      .eof()
      .build();

    const canvas = renderEmfVectorToCanvas(data);

    expect(canvas).not.toBeNull();
    expect(ctx.moveTo).toHaveBeenCalledWith(10, 10);
    expect(ctx.bezierCurveTo).toHaveBeenCalledWith(20, 10, 20, 20, 10, 20);
    expect(ctx.closePath).toHaveBeenCalled();
    // Default poly fill mode is ALTERNATE → even-odd, brush color is red.
    expect(ctx.fillCalls).toHaveLength(1);
    expect(ctx.fillCalls[0].rule).toBe('evenodd');
    expect(ctx.fillCalls[0].style).toBe('rgb(255, 0, 0)');
  });

  it('honors SETPOLYFILLMODE WINDING as non-zero fill rule', () => {
    const ctx = installCanvasMock();
    const data = new EmfBuilder()
      .header(0, 0, 99, 49)
      .setWindowOrg(0, 0)
      .setWindowExt(100, 50)
      .setViewportOrg(0, 0)
      .setViewportExt(100, 50)
      .setPolyFillMode(2 /* WINDING */)
      .createBrush(1, 0, 0x00ff0000 /* blue */)
      .selectObject(1)
      .beginPath()
      .moveToEx(0, 0)
      .polyBezierTo16([
        [5, 0],
        [5, 5],
        [0, 5],
      ])
      .closeFigure()
      .endPath()
      .fillPath()
      .eof()
      .build();

    renderEmfVectorToCanvas(data);

    expect(ctx.fillCalls).toHaveLength(1);
    expect(ctx.fillCalls[0].rule).toBe('nonzero');
    expect(ctx.fillCalls[0].style).toBe('rgb(0, 0, 255)');
  });

  it('returns null when there is no drawable content (BS_NULL brush only)', () => {
    installCanvasMock();
    const data = new EmfBuilder()
      .header(0, 0, 99, 49)
      .setWindowOrg(0, 0)
      .setWindowExt(100, 50)
      .setViewportOrg(0, 0)
      .setViewportExt(100, 50)
      .createBrush(1, 1 /* BS_NULL → no fill */, 0x00000000)
      .selectObject(1)
      .beginPath()
      .moveToEx(10, 10)
      .polyBezierTo16([
        [20, 10],
        [20, 20],
        [10, 20],
      ])
      .closeFigure()
      .endPath()
      .fillPath()
      .eof()
      .build();

    expect(renderEmfVectorToCanvas(data)).toBeNull();
  });
});
