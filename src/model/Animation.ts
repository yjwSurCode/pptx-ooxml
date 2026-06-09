/**
 * Animation parser — extracts the slide build (main sequence) animation
 * timeline from a slide's `<p:timing>` tree into a structured model.
 *
 * Scope: This focuses on the click-driven main sequence (entrance / exit /
 * emphasis "build" effects), which covers the vast majority of real-world
 * PowerPoint animation usage. Interactive trigger sequences, slide
 * transitions, and complex motion paths are intentionally simplified or
 * skipped — see AnimationController for how each effect kind is played back.
 */

import { SafeXmlNode } from '../parser/XmlParser';

/** How an effect starts relative to the previous effect in its click group. */
export type AnimTrigger = 'onClick' | 'withPrevious' | 'afterPrevious';

/**
 * OOXML preset class. Entrance / exit / emphasis cover build animations;
 * `path` is motion-path, the others are rarely used for slide builds.
 */
export type AnimPresetClass = 'entr' | 'exit' | 'emph' | 'path' | 'verb' | 'mediacall';

/** A single animated effect targeting one shape. */
export interface AnimEffect {
  /** Target shape id (matches `cNvPr@id` / `data-shape-id`). */
  shapeId: string;
  /** Entrance / exit / emphasis / path. */
  presetClass: AnimPresetClass;
  /** OOXML preset id (effect identity, e.g. 2 = Fly In). */
  presetId?: number;
  /** OOXML preset subtype (direction bitmask for directional effects). */
  presetSubtype?: number;
  /** When this effect starts relative to its group. */
  trigger: AnimTrigger;
  /** Delay before the effect starts, in milliseconds. */
  delay: number;
  /** Effect duration, in milliseconds. */
  duration: number;
  /** Raw `animEffect@filter` string (e.g. "wipe(up)"), when present. */
  filter?: string;
}

/** A group of effects that play together off a single click (a build step). */
export interface AnimClickGroup {
  effects: AnimEffect[];
}

/** Parsed main-sequence animations for one slide. */
export interface SlideAnimations {
  /** Ordered click groups (build steps). */
  groups: AnimClickGroup[];
}

// Safety caps for untrusted input.
const MAX_GROUPS = 500;
const MAX_EFFECTS_PER_GROUP = 1000;
const MAX_WALK_DEPTH = 64;

/** Parse a `dur`/`delay` time value (ms). "indefinite" and invalid → fallback. */
function parseTime(raw: string | undefined, fallback: number): number {
  if (raw === undefined || raw === 'indefinite') return fallback;
  const n = Number(raw);
  return Number.isFinite(n) && n >= 0 ? n : fallback;
}

/** Depth-first search for the first descendant matching a predicate. */
function findDescendant(
  node: SafeXmlNode,
  predicate: (n: SafeXmlNode) => boolean,
  depth = 0,
): SafeXmlNode | undefined {
  if (depth > MAX_WALK_DEPTH) return undefined;
  for (const child of node.allChildren()) {
    if (predicate(child)) return child;
    const found = findDescendant(child, predicate, depth + 1);
    if (found) return found;
  }
  return undefined;
}

/** Collect every descendant `cTn` that carries a `presetClass`, in document order. */
function collectEffectCtns(node: SafeXmlNode, out: SafeXmlNode[], depth = 0): void {
  if (depth > MAX_WALK_DEPTH || out.length >= MAX_EFFECTS_PER_GROUP) return;
  for (const child of node.allChildren()) {
    if (child.localName === 'cTn' && child.attr('presetClass') !== undefined) {
      out.push(child);
    }
    collectEffectCtns(child, out, depth + 1);
    if (out.length >= MAX_EFFECTS_PER_GROUP) return;
  }
}

/** Map an OOXML `nodeType` to a trigger. */
function triggerFromNodeType(nodeType: string | undefined): AnimTrigger {
  if (nodeType === 'withEffect') return 'withPrevious';
  if (nodeType === 'afterEffect') return 'afterPrevious';
  return 'onClick';
}

/** Resolve the target shape id from an effect's behavior subtree. */
function findTargetShapeId(cTn: SafeXmlNode): string | undefined {
  const spTgt = findDescendant(cTn, (n) => n.localName === 'spTgt');
  if (!spTgt) return undefined;
  return spTgt.attr('spid') ?? undefined;
}

/**
 * Resolve the effect's visible duration.
 *
 * PowerPoint wraps each build effect as a `<p:set>` (a 1ms visibility toggle
 * that always appears first) followed by the real `<p:animEffect>`/`<p:anim*>`
 * behavior carrying the actual `dur`. Naively grabbing the first descendant
 * `dur` therefore yields 1ms and every effect "pops" instantly. We instead
 * skip the `<p:set>` helper subtree and take the longest remaining duration.
 */
function findDuration(cTn: SafeXmlNode): number {
  const own = cTn.attr('dur');
  if (own !== undefined && own !== 'indefinite') return parseTime(own, 500);

  let best: number | undefined;
  const visit = (node: SafeXmlNode, depth: number): void => {
    if (depth > MAX_WALK_DEPTH) return;
    for (const child of node.allChildren()) {
      // The visibility `<p:set>` helper always carries dur="1"; ignore it.
      if (child.localName === 'set') continue;
      const dur = child.attr('dur');
      if (dur !== undefined && dur !== 'indefinite') {
        const v = Number(dur);
        if (Number.isFinite(v) && v >= 0) best = best === undefined ? v : Math.max(best, v);
      }
      visit(child, depth + 1);
    }
  };
  visit(cTn, 0);
  return best ?? 500;
}

/** Resolve the start delay from the effect's first `cond@delay`. */
function findDelay(cTn: SafeXmlNode): number {
  const cond = findDescendant(cTn, (n) => n.localName === 'cond' && n.attr('delay') !== undefined);
  return parseTime(cond?.attr('delay'), 0);
}

const VALID_PRESET_CLASSES: ReadonlySet<string> = new Set([
  'entr',
  'exit',
  'emph',
  'path',
  'verb',
  'mediacall',
]);

/** Parse a single effect `cTn` into an AnimEffect, or undefined if untargeted. */
function parseEffect(cTn: SafeXmlNode): AnimEffect | undefined {
  const shapeId = findTargetShapeId(cTn);
  if (!shapeId) return undefined;

  const presetClassRaw = cTn.attr('presetClass') ?? 'entr';
  const presetClass = (
    VALID_PRESET_CLASSES.has(presetClassRaw) ? presetClassRaw : 'entr'
  ) as AnimPresetClass;

  const animEffect = findDescendant(cTn, (n) => n.localName === 'animEffect');

  return {
    shapeId,
    presetClass,
    presetId: cTn.numAttr('presetID'),
    presetSubtype: cTn.numAttr('presetSubtype'),
    trigger: triggerFromNodeType(cTn.attr('nodeType')),
    delay: findDelay(cTn),
    duration: findDuration(cTn),
    filter: animEffect?.attr('filter') ?? undefined,
  };
}

/**
 * Find the main-sequence container `cTn` (`nodeType="mainSeq"`), if present.
 * It may sit directly as a `cTn` or be wrapped in a `seq`.
 */
function findMainSeqCtn(timing: SafeXmlNode): SafeXmlNode | undefined {
  return findDescendant(
    timing,
    (n) => n.localName === 'cTn' && n.attr('nodeType') === 'mainSeq',
  );
}

/**
 * Parse a slide root (`p:sld`) into its main-sequence animation timeline.
 * Returns `undefined` when the slide has no playable build animations.
 */
export function parseAnimations(root: SafeXmlNode): SlideAnimations | undefined {
  const timing = root.child('timing');
  if (!timing.exists()) return undefined;

  const mainCtn = findMainSeqCtn(timing);
  if (!mainCtn) return undefined;

  // Each top-level `par` under the main sequence's childTnLst is one click step.
  const clickPars = mainCtn.child('childTnLst').children('par');
  const groups: AnimClickGroup[] = [];

  for (const clickPar of clickPars) {
    if (groups.length >= MAX_GROUPS) break;
    const ctns: SafeXmlNode[] = [];
    collectEffectCtns(clickPar, ctns);

    const effects: AnimEffect[] = [];
    for (const ctn of ctns) {
      const effect = parseEffect(ctn);
      if (effect) effects.push(effect);
    }
    if (effects.length > 0) groups.push({ effects });
  }

  if (groups.length === 0) return undefined;
  return { groups };
}
