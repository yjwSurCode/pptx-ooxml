/**
 * PPTX zip archive parser.
 * Extracts and categorizes all files from a .pptx (which is a zip archive).
 */

import JSZip from 'jszip';
import type { JSZipObject } from 'jszip';

export interface PptxFiles {
  contentTypes: string;
  presentation: string;
  presentationRels: string;
  slides: Map<string, string>;
  slideRels: Map<string, string>;
  slideLayouts: Map<string, string>;
  slideLayoutRels: Map<string, string>;
  slideMasters: Map<string, string>;
  slideMasterRels: Map<string, string>;
  themes: Map<string, string>;
  themeOverrides?: Map<string, string>;
  media: Map<string, Uint8Array>;
  tableStyles?: string;
  charts: Map<string, string>; // ppt/charts/chart*.xml
  chartRels?: Map<string, string>; // ppt/charts/_rels/chart*.xml.rels
  chartStyles: Map<string, string>; // ppt/charts/style*.xml
  chartColors: Map<string, string>; // ppt/charts/colors*.xml
  diagramDrawings: Map<string, string>; // ppt/diagrams/drawing*.xml (SmartArt fallback)
}

export interface ZipParseLimits {
  /** Maximum number of non-directory entries in the zip archive. */
  maxEntries?: number;
  /** Maximum uncompressed size for any single non-media entry (bytes). Also serves as fallback
   *  per-entry limit for media entries when `maxMediaEntryUncompressedBytes` is not set. */
  maxEntryUncompressedBytes?: number;
  /** Maximum uncompressed size for any single media entry under `ppt/media/` (bytes).
   *  When set, this overrides `maxEntryUncompressedBytes` for media files only.
   *  Useful for allowing large video files while keeping a strict limit on XML/text entries. */
  maxMediaEntryUncompressedBytes?: number;
  /** Maximum total uncompressed size across all entries (bytes). */
  maxTotalUncompressedBytes?: number;
  /** Maximum uncompressed size across media entries under `ppt/media/` (bytes). */
  maxMediaBytes?: number;
  /** Maximum concurrent zip entry reads during parsing. */
  maxConcurrency?: number;
  /**
   * When `true`, media entries that would exceed any size limit are silently skipped
   * instead of throwing. Slides still render — text, shapes, charts and images that fit
   * within the budget are shown normally; only the oversized media files are omitted.
   *
   * Useful for large presentations with embedded videos: the file opens successfully
   * and all other content is visible even if some video files are too large to load.
   *
   * Has no effect on non-media (XML/text) entries — those are always enforced strictly.
   */
  skipOversizedMedia?: boolean;
}

export const RECOMMENDED_ZIP_LIMITS = Object.freeze({
  maxEntries: 4_000,
  maxEntryUncompressedBytes: 32 * 1024 * 1024,
  // Media files (images, audio, video) can legitimately be much larger than 32 MB.
  // They are already bounded in aggregate by maxMediaBytes, so allow up to that per entry.
  maxMediaEntryUncompressedBytes: 192 * 1024 * 1024,
  maxTotalUncompressedBytes: 256 * 1024 * 1024,
  maxMediaBytes: 192 * 1024 * 1024,
  maxConcurrency: 8,
  // Strict by default. Pass { ...RECOMMENDED_ZIP_LIMITS, skipOversizedMedia: true }
  // when you want the presentation to open even if it contains very large media files.
  skipOversizedMedia: false,
}) satisfies Required<ZipParseLimits>;

function throwZipLimitExceeded(reason: string): never {
  throw new Error(`PPTX zip limit exceeded: ${reason}`);
}

function isMediaPath(path: string): boolean {
  return path.startsWith('ppt/media/');
}

function readUncompressedSize(file: JSZipObject): number | undefined {
  const data = (file as unknown as { _data?: { uncompressedSize?: number } })._data;
  const size = data?.uncompressedSize;
  return typeof size === 'number' && Number.isFinite(size) ? size : undefined;
}

function textByteLength(text: string): number {
  return new TextEncoder().encode(text).byteLength;
}

interface ZipLimitState {
  limits: ZipParseLimits;
  knownSizeByPath: Map<string, number>;
  knownTotalBytes: number;
  knownMediaBytes: number;
  unknownTotalBytes: number;
  unknownMediaBytes: number;
  /** Media paths skipped during pre-scan or runtime due to skipOversizedMedia. */
  skippedMediaPaths: Set<string>;
}

function validateDecodedEntrySize(path: string, size: number, state: ZipLimitState): 'skip' | void {
  const isMedia = isMediaPath(path);
  const perEntryLimit = isMedia
    ? (state.limits.maxMediaEntryUncompressedBytes ?? state.limits.maxEntryUncompressedBytes)
    : state.limits.maxEntryUncompressedBytes;
  if (perEntryLimit !== undefined && size > perEntryLimit) {
    if (isMedia && state.limits.skipOversizedMedia) {
      state.skippedMediaPaths.add(path);
      return 'skip';
    }
    const limitName =
      isMedia && state.limits.maxMediaEntryUncompressedBytes !== undefined
        ? 'maxMediaEntryUncompressedBytes'
        : 'maxEntryUncompressedBytes';
    throwZipLimitExceeded(`${path} is ${size} bytes > ${limitName} ${perEntryLimit}`);
  }

  if (state.knownSizeByPath.has(path)) return;

  state.unknownTotalBytes += size;
  const totalBytes = state.knownTotalBytes + state.unknownTotalBytes;
  if (
    state.limits.maxTotalUncompressedBytes !== undefined &&
    totalBytes > state.limits.maxTotalUncompressedBytes
  ) {
    if (isMedia && state.limits.skipOversizedMedia) {
      state.unknownTotalBytes -= size;
      state.skippedMediaPaths.add(path);
      return 'skip';
    }
    throwZipLimitExceeded(
      `total uncompressed bytes ${totalBytes} > maxTotalUncompressedBytes ${state.limits.maxTotalUncompressedBytes}`,
    );
  }

  if (isMediaPath(path)) {
    state.unknownMediaBytes += size;
    const mediaBytes = state.knownMediaBytes + state.unknownMediaBytes;
    if (state.limits.maxMediaBytes !== undefined && mediaBytes > state.limits.maxMediaBytes) {
      if (state.limits.skipOversizedMedia) {
        state.unknownTotalBytes -= size;
        state.unknownMediaBytes -= size;
        state.skippedMediaPaths.add(path);
        return 'skip';
      }
      throwZipLimitExceeded(
        `media bytes ${mediaBytes} > maxMediaBytes ${state.limits.maxMediaBytes}`,
      );
    }
  }
}

async function readZipTextEntry(
  path: string,
  file: JSZipObject,
  state: ZipLimitState,
): Promise<string> {
  const text = await file.async('string');
  validateDecodedEntrySize(path, textByteLength(text), state);
  return text;
}

async function readZipBinaryEntry(
  path: string,
  file: JSZipObject,
  state: ZipLimitState,
): Promise<Uint8Array | null> {
  const bytes = await file.async('uint8array');
  const action = validateDecodedEntrySize(path, bytes.byteLength, state);
  if (action === 'skip') return null;
  return bytes;
}

async function countUncategorizedEntryIfNeeded(
  path: string,
  file: JSZipObject,
  state: ZipLimitState,
): Promise<void> {
  if (state.knownSizeByPath.has(path)) return;
  if (
    state.limits.maxEntryUncompressedBytes === undefined &&
    state.limits.maxTotalUncompressedBytes === undefined
  ) {
    return;
  }

  const bytes = await file.async('uint8array');
  validateDecodedEntrySize(path, bytes.byteLength, state);
}

async function mapWithConcurrency<T>(
  items: T[],
  concurrency: number,
  mapper: (item: T) => Promise<void>,
): Promise<void> {
  if (items.length === 0) return;
  const workerCount = Math.min(concurrency, items.length);
  let cursor = 0;

  const workers = Array.from({ length: workerCount }, async () => {
    while (true) {
      const index = cursor++;
      if (index >= items.length) return;
      await mapper(items[index]);
    }
  });

  await Promise.all(workers);
}

/**
 * Parse a .pptx file buffer and extract all relevant files, categorized by type.
 */
export async function parseZip(
  buffer: ArrayBuffer,
  limits: ZipParseLimits = {},
): Promise<PptxFiles> {
  const maxConcurrency = limits.maxConcurrency ?? 8;
  if (!Number.isInteger(maxConcurrency) || maxConcurrency < 1) {
    throwZipLimitExceeded(`maxConcurrency ${limits.maxConcurrency} must be an integer >= 1`);
  }

  const zip = await JSZip.loadAsync(buffer);
  const entries = Object.entries(zip.files).filter(([, file]) => !file.dir);

  if (limits.maxEntries !== undefined && entries.length > limits.maxEntries) {
    throwZipLimitExceeded(`entries ${entries.length} > maxEntries ${limits.maxEntries}`);
  }

  const knownSizeByPath = new Map<string, number>();
  let knownTotalBytes = 0;
  let knownMediaBytes = 0;
  const skippedMediaPaths = new Set<string>();

  for (const [rawPath, file] of entries) {
    const normalizedPath = rawPath.replace(/\\/g, '/');
    const size = readUncompressedSize(file);
    if (size === undefined) continue;

    const isMedia = isMediaPath(normalizedPath);

    // Check per-entry limit first (before updating totals)
    const perEntryLimit = isMedia
      ? (limits.maxMediaEntryUncompressedBytes ?? limits.maxEntryUncompressedBytes)
      : limits.maxEntryUncompressedBytes;
    if (perEntryLimit !== undefined && size > perEntryLimit) {
      if (isMedia && limits.skipOversizedMedia) {
        skippedMediaPaths.add(normalizedPath);
        continue;
      }
      const limitName =
        isMedia && limits.maxMediaEntryUncompressedBytes !== undefined
          ? 'maxMediaEntryUncompressedBytes'
          : 'maxEntryUncompressedBytes';
      throwZipLimitExceeded(`${normalizedPath} is ${size} bytes > ${limitName} ${perEntryLimit}`);
    }

    // Check total limit
    const tentativeTotalBytes = knownTotalBytes + size;
    if (
      limits.maxTotalUncompressedBytes !== undefined &&
      tentativeTotalBytes > limits.maxTotalUncompressedBytes
    ) {
      if (isMedia && limits.skipOversizedMedia) {
        skippedMediaPaths.add(normalizedPath);
        continue;
      }
      throwZipLimitExceeded(
        `total uncompressed bytes ${tentativeTotalBytes} > maxTotalUncompressedBytes ${limits.maxTotalUncompressedBytes}`,
      );
    }

    // Check media-total limit
    if (isMedia) {
      const tentativeMediaBytes = knownMediaBytes + size;
      if (limits.maxMediaBytes !== undefined && tentativeMediaBytes > limits.maxMediaBytes) {
        if (limits.skipOversizedMedia) {
          skippedMediaPaths.add(normalizedPath);
          continue;
        }
        throwZipLimitExceeded(
          `media bytes ${tentativeMediaBytes} > maxMediaBytes ${limits.maxMediaBytes}`,
        );
      }
      knownMediaBytes += size;
    }

    knownSizeByPath.set(normalizedPath, size);
    knownTotalBytes += size;
  }

  const result: PptxFiles = {
    contentTypes: '',
    presentation: '',
    presentationRels: '',
    slides: new Map(),
    slideRels: new Map(),
    slideLayouts: new Map(),
    slideLayoutRels: new Map(),
    slideMasters: new Map(),
    slideMasterRels: new Map(),
    themes: new Map(),
    themeOverrides: new Map(),
    media: new Map(),
    charts: new Map(),
    chartRels: new Map(),
    chartStyles: new Map(),
    chartColors: new Map(),
    diagramDrawings: new Map(),
  };

  const limitState: ZipLimitState = {
    limits,
    knownSizeByPath,
    knownTotalBytes,
    knownMediaBytes,
    unknownTotalBytes: 0,
    unknownMediaBytes: 0,
    skippedMediaPaths,
  };

  await mapWithConcurrency(entries, maxConcurrency, async ([path, file]) => {
    const normalizedPath = path.replace(/\\/g, '/');

    // --- Content Types ---
    if (normalizedPath === '[Content_Types].xml') {
      result.contentTypes = await readZipTextEntry(normalizedPath, file, limitState);
      return;
    }

    // --- Presentation ---
    if (normalizedPath === 'ppt/presentation.xml') {
      result.presentation = await readZipTextEntry(normalizedPath, file, limitState);
      return;
    }

    // --- Presentation Rels ---
    if (normalizedPath === 'ppt/_rels/presentation.xml.rels') {
      result.presentationRels = await readZipTextEntry(normalizedPath, file, limitState);
      return;
    }

    // --- Table Styles ---
    if (normalizedPath === 'ppt/tableStyles.xml') {
      result.tableStyles = await readZipTextEntry(normalizedPath, file, limitState);
      return;
    }

    // --- Media (binary) ---
    if (isMediaPath(normalizedPath)) {
      if (limitState.skippedMediaPaths.has(normalizedPath)) return;
      const bytes = await readZipBinaryEntry(normalizedPath, file, limitState);
      if (bytes !== null) result.media.set(normalizedPath, bytes);
      return;
    }

    // --- Slide Rels (must check before slides to avoid false match) ---
    if (/^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/.test(normalizedPath)) {
      result.slideRels.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // --- Slides ---
    if (/^ppt\/slides\/slide\d+\.xml$/.test(normalizedPath)) {
      result.slides.set(normalizedPath, await readZipTextEntry(normalizedPath, file, limitState));
      return;
    }

    // --- Slide Layout Rels ---
    if (/^ppt\/slideLayouts\/_rels\/slideLayout\d+\.xml\.rels$/.test(normalizedPath)) {
      result.slideLayoutRels.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // --- Slide Layouts ---
    if (/^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(normalizedPath)) {
      result.slideLayouts.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // --- Slide Master Rels ---
    if (/^ppt\/slideMasters\/_rels\/slideMaster\d+\.xml\.rels$/.test(normalizedPath)) {
      result.slideMasterRels.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // --- Slide Masters ---
    if (/^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(normalizedPath)) {
      result.slideMasters.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // --- Themes ---
    if (/^ppt\/theme\/theme\d+\.xml$/.test(normalizedPath)) {
      result.themes.set(normalizedPath, await readZipTextEntry(normalizedPath, file, limitState));
      return;
    }

    // --- Theme Overrides (used by chart parts) ---
    if (/^ppt\/theme\/themeOverride\d+\.xml$/.test(normalizedPath)) {
      result.themeOverrides?.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // --- Chart Rels ---
    if (/^ppt\/charts\/_rels\/chart\d+\.xml\.rels$/.test(normalizedPath)) {
      result.chartRels?.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // --- Charts ---
    if (/^ppt\/charts\/chart\d+\.xml$/.test(normalizedPath)) {
      result.charts.set(normalizedPath, await readZipTextEntry(normalizedPath, file, limitState));
      return;
    }

    // --- Chart Styles ---
    if (/^ppt\/charts\/style\d+\.xml$/.test(normalizedPath)) {
      result.chartStyles.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // --- Chart Colors ---
    if (/^ppt\/charts\/colors\d+\.xml$/.test(normalizedPath)) {
      result.chartColors.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // --- Diagram Drawings (SmartArt fallback) ---
    if (/^ppt\/diagrams\/drawing\d+\.xml$/.test(normalizedPath)) {
      result.diagramDrawings.set(
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    await countUncategorizedEntryIfNeeded(normalizedPath, file, limitState);
  });

  return result;
}
