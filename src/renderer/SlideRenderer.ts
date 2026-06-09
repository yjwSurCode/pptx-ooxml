/**
 * Slide renderer — orchestrates rendering of a complete slide with all its nodes.
 */

import { SlideData } from '../model/Slide';
import { PresentationData } from '../model/Presentation';
import { RenderContext, createRenderContext } from './RenderContext';
import { renderBackground } from './BackgroundRenderer';
import { renderShape } from './ShapeRenderer';
import { renderImage } from './ImageRenderer';
import { renderTable } from './TableRenderer';
import { renderGroup } from './GroupRenderer';
import { renderChart } from './ChartRenderer';
import { ShapeNodeData, parseShapeNode } from '../model/nodes/ShapeNode';
import { PicNodeData, parsePicNode } from '../model/nodes/PicNode';
import { TableNodeData, parseTableNode } from '../model/nodes/TableNode';
import { GroupNodeData, parseGroupNode } from '../model/nodes/GroupNode';
import { ChartNodeData, parseChartNode } from '../model/nodes/ChartNode';
import { BaseNodeData } from '../model/nodes/BaseNode';
import { SafeXmlNode } from '../parser/XmlParser';
import type { RelEntry } from '../parser/RelParser';
import type { ECharts } from 'echarts';
import type { PdfjsConfig } from '../utils/pdfRenderer';
import { AnimationController } from './AnimationController';

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

export interface SlideRendererOptions {
  /** Called when a single node fails to render. */
  onNodeError?: (nodeId: string, error: unknown) => void;
  /**
   * Navigation callback for shape-level hyperlink actions (action buttons, etc.).
   * Called with target slide index (0-based) for slide jumps,
   * or with a URL string for external links.
   */
  onNavigate?: (target: { slideIndex?: number; url?: string }) => void;
  /** Shared media URL cache for blob URL reuse across slides. */
  mediaUrlCache?: Map<string, string>;
  /** Optional pdfjs URLs for EMF-embedded PDF fallback rendering. */
  pdfjs?: PdfjsConfig;
  /** Shared set of live ECharts instances for explicit disposal. */
  chartInstances?: Set<ECharts>;
  /**
   * Enable build animations. When true and the slide defines a main sequence,
   * an {@link SlideHandle.animation} controller is created and the slide starts
   * in its "before first build" state (entrance shapes hidden until played).
   * When false (default), no controller is created even if the slide has
   * animations — the slide renders fully static and reports zero steps.
   */
  enableAnimations?: boolean;
}

/**
 * Per-slide resource handle returned by `renderSlide()`.
 * Allows the caller to dispose of slide-specific resources (chart instances,
 * blob URLs in standalone mode) without tearing down the whole viewer.
 */
export interface SlideHandle {
  /** The rendered slide DOM element. */
  readonly element: HTMLElement;
  /** Resolves when asynchronous slide resources (for example EMF-PDF fallbacks) finish. */
  readonly ready: Promise<void>;
  /**
   * Build-animation controller for this slide, present only when the slide has
   * parsed main-sequence animations. Use it to play build steps on click.
   */
  readonly animation?: AnimationController;
  /** Dispose slide-specific resources (charts inside this slide, blob URLs if standalone). */
  dispose(): void;
  /** Support `using` declarations (TC39 Explicit Resource Management). */
  [Symbol.dispose](): void;
}

// ---------------------------------------------------------------------------
// Node Dispatch
// ---------------------------------------------------------------------------

/**
 * Dispatch a typed node to its appropriate renderer.
 * This function is also passed into GroupRenderer for recursive child rendering.
 */
function renderNode(node: BaseNodeData, ctx: RenderContext): HTMLElement {
  switch (node.nodeType) {
    case 'shape':
      return renderShape(node as ShapeNodeData, ctx);
    case 'picture':
      return renderImage(node as PicNodeData, ctx);
    case 'table':
      return renderTable(node as TableNodeData, ctx);
    case 'group':
      return renderGroup(node as GroupNodeData, ctx, renderNode);
    case 'chart':
      return renderChart(node as ChartNodeData, ctx);
    default: {
      // Unknown node type — render as empty positioned div
      const el = document.createElement('div');
      el.style.position = 'absolute';
      el.style.left = `${node.position.x}px`;
      el.style.top = `${node.position.y}px`;
      el.style.width = `${node.size.w}px`;
      el.style.height = `${node.size.h}px`;
      return el;
    }
  }
}

// ---------------------------------------------------------------------------
// Error Placeholder
// ---------------------------------------------------------------------------

/**
 * Create a visual error placeholder at the node's position.
 */
function createErrorPlaceholder(node: BaseNodeData): HTMLElement {
  const el = document.createElement('div');
  el.style.position = 'absolute';
  el.style.left = `${node.position.x}px`;
  el.style.top = `${node.position.y}px`;
  el.style.width = `${node.size.w}px`;
  el.style.height = `${node.size.h}px`;
  el.style.border = '2px dashed #ff4444';
  el.style.backgroundColor = 'rgba(255,68,68,0.08)';
  el.style.display = 'flex';
  el.style.alignItems = 'center';
  el.style.justifyContent = 'center';
  el.style.color = '#cc0000';
  el.style.fontSize = '11px';
  el.style.fontFamily = 'monospace';
  el.style.overflow = 'hidden';
  el.style.boxSizing = 'border-box';
  el.style.padding = '4px';
  el.textContent = `Render Error`;
  el.title = `Failed to render node: ${node.id} (${node.name})`;
  return el;
}

// ---------------------------------------------------------------------------
// Master/Layout Shape Parsing
// ---------------------------------------------------------------------------

/**
 * Check whether a shape node is a placeholder (has p:ph in nvPr).
 */
function isPlaceholderNode(node: SafeXmlNode): boolean {
  for (const wrapper of ['nvSpPr', 'nvPicPr', 'nvGrpSpPr', 'nvGraphicFramePr', 'nvCxnSpPr']) {
    const nv = node.child(wrapper);
    if (nv.exists()) {
      const nvPr = nv.child('nvPr');
      if (nvPr.child('ph').exists()) return true;
    }
  }
  return false;
}

/**
 * Parse and collect renderable shapes from a master or layout spTree.
 * Only includes NON-placeholder shapes (decorative elements, logos, footers).
 * Placeholder shapes are never rendered from master/layout — they only serve
 * as position/size inheritance templates.
 */
function parseTemplateShapes(
  spTree: SafeXmlNode,
  _slideNodes: BaseNodeData[],
  rels?: Map<string, RelEntry>,
  partPath?: string,
): BaseNodeData[] {
  const nodes: BaseNodeData[] = [];
  if (!spTree || !spTree.exists || !spTree.exists()) return nodes;

  for (const child of spTree.allChildren()) {
    const tag = child.localName;

    // Skip ALL placeholder shapes — they're templates, not renderable content
    if (isPlaceholderNode(child)) continue;

    try {
      let node: BaseNodeData | undefined;
      switch (tag) {
        case 'sp':
        case 'cxnSp':
          node = parseShapeNode(child);
          break;
        case 'pic':
          node = parsePicNode(child);
          break;
        case 'grpSp':
          node = parseGroupNode(child);
          break;
        case 'graphicFrame': {
          const graphic = child.child('graphic');
          const graphicData = graphic.child('graphicData');
          if (graphicData.child('tbl').exists()) {
            node = parseTableNode(child);
          } else if ((graphicData.attr('uri') || '').includes('chart') && rels && partPath) {
            node = parseChartNode(child, rels, partPath);
          }
          break;
        }
      }
      // Skip empty/invisible nodes (0x0 size and no text)
      if (node && (node.size.w > 0 || node.size.h > 0)) {
        nodes.push(node);
      }
    } catch {
      // Skip unparseable template shapes silently
    }
  }
  return nodes;
}

// ---------------------------------------------------------------------------
// Main Slide Render Function
// ---------------------------------------------------------------------------

/**
 * Render a complete slide into an HTML element.
 *
 * Rendering order:
 * 1. Background (slide → layout → master inheritance)
 * 2. Master non-placeholder shapes (behind everything)
 * 3. Layout non-placeholder shapes
 * 4. Slide shapes (on top)
 */
export function renderSlide(
  presentation: PresentationData,
  slide: SlideData,
  options?: SlideRendererOptions,
): SlideHandle {
  const isSharedCache = !!options?.mediaUrlCache;
  const chartInstances = options?.chartInstances ?? new Set<ECharts>();
  const asyncTasks: Promise<void>[] = [];

  // Create render context (resolves slide -> layout -> master -> theme chain)
  const ctx = createRenderContext(
    presentation,
    slide,
    options?.mediaUrlCache,
    chartInstances,
    options?.pdfjs,
  );
  ctx.asyncTasks = asyncTasks;
  if (options?.onNavigate) {
    ctx.onNavigate = options.onNavigate;
  }

  // Create slide container
  const container = document.createElement('div');
  container.style.position = 'relative';
  container.style.width = `${presentation.width}px`;
  container.style.height = `${presentation.height}px`;
  container.style.overflow = 'hidden';
  container.style.backgroundColor = '#FFFFFF';

  // Render background
  try {
    renderBackground(ctx, container);
  } catch (e) {
    options?.onNodeError?.('__background__', e);
  }

  // --- Render master template shapes (behind layout and slide) ---
  // Respect showMasterSp flags:
  //  - layout.showMasterSp === false  → skip master shapes
  //  - slide.showMasterSp === false   → skip both master AND layout shapes
  if (slide.showMasterSp && ctx.layout.showMasterSp) {
    const masterCtx: RenderContext = {
      ...ctx,
      slide: { ...ctx.slide, rels: ctx.master.rels },
      partPath: ctx.masterPath,
    };
    const masterShapes = parseTemplateShapes(
      ctx.master.spTree,
      slide.nodes,
      ctx.master.rels,
      ctx.masterPath,
    );
    for (const node of masterShapes) {
      try {
        const el = renderNode(node, masterCtx);
        container.appendChild(el);
      } catch {
        // Master shape errors are non-fatal
      }
    }
  }

  // --- Render layout template shapes ---
  if (slide.showMasterSp) {
    const layoutCtx: RenderContext = {
      ...ctx,
      slide: { ...ctx.slide, rels: ctx.layout.rels },
      partPath: ctx.layoutPath,
    };
    const layoutShapes = parseTemplateShapes(
      ctx.layout.spTree,
      slide.nodes,
      ctx.layout.rels,
      ctx.layoutPath,
    );
    for (const node of layoutShapes) {
      try {
        const el = renderNode(node, layoutCtx);
        container.appendChild(el);
      } catch {
        // Layout shape errors are non-fatal
      }
    }
  }

  // --- Render slide shapes (on top) ---
  for (const node of slide.nodes) {
    try {
      const el = renderNode(node, ctx);
      // Tag with the shape id so the animation controller can target it.
      if (node.id) el.dataset.shapeId = node.id;
      container.appendChild(el);
    } catch (e) {
      options?.onNodeError?.(node.id, e);
      const placeholder = createErrorPlaceholder(node);
      if (node.id) placeholder.dataset.shapeId = node.id;
      container.appendChild(placeholder);
    }
  }

  // --- Build animation controller ---
  // Only created when animations are explicitly enabled; when disabled, no
  // controller exists even if the slide defines build animations, so the
  // slide renders fully static and reports zero animation steps.
  let animation: AnimationController | undefined;
  if (options?.enableAnimations && slide.animations && slide.animations.groups.length > 0) {
    animation = new AnimationController(container, slide.animations, {
      slideWidth: presentation.width,
      slideHeight: presentation.height,
    });
    if (animation.hasAnimations) {
      animation.initialize();
    } else {
      animation = undefined;
    }
  }

  // Build SlideHandle
  let disposed = false;
  const mediaUrlCache = ctx.mediaUrlCache;
  const ready = Promise.allSettled(asyncTasks).then(() => undefined);

  const dispose = (): void => {
    if (disposed) return;
    disposed = true;

    animation?.dispose();

    // Dispose chart instances whose DOM is inside this slide container
    if (chartInstances) {
      for (const chart of chartInstances) {
        if (!chart.isDisposed() && container.contains(chart.getDom())) {
          chart.dispose();
          chartInstances.delete(chart);
        }
      }
    }

    // Revoke blob URLs only in standalone mode (caller doesn't own a shared cache)
    if (!isSharedCache) {
      for (const url of mediaUrlCache.values()) {
        URL.revokeObjectURL(url);
      }
      mediaUrlCache.clear();
    }
  };

  return {
    element: container,
    ready,
    animation,
    dispose,
    [Symbol.dispose](): void {
      dispose();
    },
  };
}
