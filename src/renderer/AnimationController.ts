/**
 * Animation controller — plays a slide's parsed build animations (entrance /
 * exit / emphasis) over the rendered DOM using the Web Animations API.
 *
 * Each `AnimClickGroup` is a "build step": calling `next()` reveals/plays the
 * next group, mirroring PowerPoint's click-to-advance behavior. Effects are
 * mapped to a small set of CSS keyframe templates. Direction and effect kind
 * are best-effort approximations of PowerPoint's much larger preset catalogue.
 */

import type { AnimClickGroup, AnimEffect, SlideAnimations } from '../model/Animation';

export interface AnimationControllerOptions {
  /** Intrinsic slide width (px) — used to compute off-stage fly distances. */
  slideWidth: number;
  /** Intrinsic slide height (px). */
  slideHeight: number;
}

/** Coarse visual category an effect is rendered as. */
type EffectKind = 'appear' | 'fade' | 'fly' | 'wipe' | 'zoom' | 'spin' | 'pulse';
type Direction = 'up' | 'down' | 'left' | 'right';

const REDUCED_MOTION =
  typeof window !== 'undefined' &&
  typeof window.matchMedia === 'function' &&
  window.matchMedia('(prefers-reduced-motion: reduce)').matches;

/** Direction bitmask used by directional presets (top=1, right=2, bottom=4, left=8). */
function directionFromSubtype(subtype: number | undefined): Direction {
  if (subtype === undefined) return 'up';
  if (subtype & 1) return 'down'; // enters from top → travels downward
  if (subtype & 4) return 'up'; // enters from bottom → travels upward
  if (subtype & 8) return 'right'; // enters from left → travels rightward
  if (subtype & 2) return 'left'; // enters from right → travels leftward
  return 'up';
}

/** Parse a direction word out of an `animEffect@filter` like "wipe(up)". */
function directionFromFilter(filter: string | undefined): Direction | undefined {
  if (!filter) return undefined;
  if (filter.includes('up')) return 'up';
  if (filter.includes('down')) return 'down';
  if (filter.includes('left')) return 'left';
  if (filter.includes('right')) return 'right';
  return undefined;
}

/** Classify an effect into a coarse playable kind + direction. */
function classify(effect: AnimEffect): { kind: EffectKind; direction: Direction } {
  const filter = effect.filter?.toLowerCase();
  const direction = directionFromFilter(filter) ?? directionFromSubtype(effect.presetSubtype);

  if (filter) {
    if (filter.includes('fade') || filter.includes('dissolve')) return { kind: 'fade', direction };
    if (filter.includes('wipe') || filter.includes('wedge') || filter.includes('wheel')) {
      return { kind: 'wipe', direction };
    }
    if (
      filter.includes('zoom') ||
      filter.includes('circle') ||
      filter.includes('box') ||
      filter.includes('diamond') ||
      filter.includes('plus')
    ) {
      return { kind: 'zoom', direction };
    }
  }

  // Fall back to preset id (entrance/exit share the same numbering).
  switch (effect.presetId) {
    case 1: // Appear
      return { kind: 'appear', direction };
    case 2: // Fly In/Out
    case 7: // Crawl
    case 12: // Peek
    case 15: // Spiral
      return { kind: 'fly', direction };
    case 16: // Split
    case 20: // Wedge
    case 21: // Wheel
    case 22: // Wipe
      return { kind: 'wipe', direction };
    case 4: // Box
    case 6: // Circle
    case 8: // Diamond
    case 17: // Stretch
    case 23: // Zoom
      return { kind: 'zoom', direction };
    case 19: // Swivel
      return { kind: 'spin', direction };
    default:
      return { kind: 'fade', direction };
  }
}

/** Translate offsets (px) to bring an element from off-stage for a fly effect. */
function flyOffset(
  el: HTMLElement,
  direction: Direction,
  slideWidth: number,
  slideHeight: number,
): { x: number; y: number } {
  switch (direction) {
    case 'up':
      return { x: 0, y: slideHeight - el.offsetTop };
    case 'down':
      return { x: 0, y: -(el.offsetTop + el.offsetHeight) };
    case 'left':
      return { x: -(el.offsetLeft + el.offsetWidth), y: 0 };
    case 'right':
      return { x: slideWidth - el.offsetLeft, y: 0 };
  }
}

/** clip-path inset that hides the element from the given travel direction. */
function wipeHiddenInset(direction: Direction): string {
  switch (direction) {
    case 'up':
      return 'inset(100% 0 0 0)';
    case 'down':
      return 'inset(0 0 100% 0)';
    case 'left':
      return 'inset(0 100% 0 0)';
    case 'right':
      return 'inset(0 0 0 100%)';
  }
}

const VISIBLE = 'inset(0 0 0 0)';

/**
 * Build the Web Animations keyframes for one effect.
 * `entrance` effects animate from a hidden state to visible; `exit` reverses;
 * `emphasis` runs a transient highlight and returns to the resting state.
 */
function buildKeyframes(
  el: HTMLElement,
  effect: AnimEffect,
  opts: AnimationControllerOptions,
): Keyframe[] {
  const { kind, direction } = classify(effect);
  const isExit = effect.presetClass === 'exit';
  const isEmph = effect.presetClass === 'emph';

  if (isEmph) {
    if (kind === 'spin') {
      return [{ transform: 'rotate(0deg)' }, { transform: 'rotate(360deg)' }];
    }
    // Pulse (default emphasis).
    return [
      { transform: 'scale(1)' },
      { transform: 'scale(1.12)', offset: 0.5 },
      { transform: 'scale(1)' },
    ];
  }

  let from: Keyframe;
  const to: Keyframe = { opacity: '1', transform: 'translate(0px, 0px) scale(1)', clipPath: VISIBLE };

  switch (kind) {
    case 'appear':
      from = { opacity: '1' };
      break;
    case 'fly': {
      const { x, y } = flyOffset(el, direction, opts.slideWidth, opts.slideHeight);
      from = { opacity: '1', transform: `translate(${x}px, ${y}px)` };
      break;
    }
    case 'wipe':
      from = { opacity: '1', clipPath: wipeHiddenInset(direction) };
      break;
    case 'zoom':
      from = { opacity: '0', transform: 'scale(0.1)' };
      break;
    case 'spin':
      from = { opacity: '0', transform: 'rotate(-180deg) scale(0.5)' };
      break;
    case 'fade':
    default:
      from = { opacity: '0' };
      break;
  }

  return isExit ? [to, from] : [from, to];
}

interface ManagedEffect {
  effect: AnimEffect;
  el: HTMLElement;
  /** Cumulative start offset (ms) within its group. */
  startOffset: number;
}

interface ManagedGroup {
  effects: ManagedEffect[];
}

/** Resting visual state of an element so it can be restored on reset. */
interface RestState {
  opacity: string;
  visibility: string;
  transform: string;
  clipPath: string;
}

export class AnimationController {
  private readonly slideEl: HTMLElement;
  private readonly opts: AnimationControllerOptions;
  private readonly groups: ManagedGroup[];
  private readonly restStates = new Map<HTMLElement, RestState>();
  /** Shapes hidden until their entrance build step plays. */
  private readonly entranceShapes = new Set<HTMLElement>();
  private running: Animation[] = [];
  private stepIndex = 0;
  private active = false;

  constructor(
    slideEl: HTMLElement,
    animations: SlideAnimations,
    opts: AnimationControllerOptions,
  ) {
    this.slideEl = slideEl;
    this.opts = opts;
    this.groups = this.resolveGroups(animations.groups);
  }

  /** Total number of build steps (click groups) with at least one resolved target. */
  get groupCount(): number {
    return this.groups.length;
  }

  /** Number of build steps already played. */
  get currentStep(): number {
    return this.stepIndex;
  }

  /** Whether any build step remains to be played. */
  get hasNext(): boolean {
    return this.stepIndex < this.groups.length;
  }

  /** Whether there are any playable animations on this slide. */
  get hasAnimations(): boolean {
    return this.groups.length > 0;
  }

  /** Resolve each effect's target element (skipping unresolved shapes). */
  private resolveGroups(groups: AnimClickGroup[]): ManagedGroup[] {
    const resolved: ManagedGroup[] = [];
    for (const group of groups) {
      const effects: ManagedEffect[] = [];
      let prevStart = 0;
      let prevDuration = 0;
      for (const effect of group.effects) {
        const el = this.slideEl.querySelector<HTMLElement>(
          `[data-shape-id="${cssEscape(effect.shapeId)}"]`,
        );
        const startOffset =
          effects.length === 0
            ? effect.delay
            : effect.trigger === 'afterPrevious'
              ? prevStart + prevDuration + effect.delay
              : prevStart + effect.delay;
        prevStart = startOffset;
        prevDuration = effect.duration;
        if (el) effects.push({ effect, el, startOffset });
      }
      if (effects.length > 0) resolved.push({ effects });
    }
    return resolved;
  }

  /** Capture each animated element's resting style for later restoration. */
  private captureRestStates(): void {
    if (this.restStates.size > 0) return;
    for (const group of this.groups) {
      for (const { el } of group.effects) {
        if (this.restStates.has(el)) continue;
        this.restStates.set(el, {
          opacity: el.style.opacity,
          visibility: el.style.visibility,
          transform: el.style.transform,
          clipPath: el.style.clipPath,
        });
      }
    }
  }

  /**
   * Enter animation mode: capture resting styles and hide every shape whose
   * first build appearance is an entrance effect. Idempotent.
   */
  initialize(): void {
    if (this.active) return;
    this.active = true;
    this.stepIndex = 0;
    this.captureRestStates();

    this.entranceShapes.clear();
    for (const group of this.groups) {
      for (const { effect, el } of group.effects) {
        if (effect.presetClass === 'entr' && !this.entranceShapes.has(el)) {
          this.entranceShapes.add(el);
        }
      }
    }
    for (const el of this.entranceShapes) {
      el.style.visibility = 'hidden';
      el.style.opacity = '0';
    }
  }

  /**
   * Play the next build step. Returns `false` when no step remains.
   * Resolves the returned promise when the step's animations finish.
   */
  next(): { played: boolean; finished: Promise<void> } {
    if (!this.active) this.initialize();
    if (this.stepIndex >= this.groups.length) {
      return { played: false, finished: Promise.resolve() };
    }
    const group = this.groups[this.stepIndex];
    this.stepIndex++;

    const finishers: Promise<void>[] = [];
    for (const managed of group.effects) {
      finishers.push(this.playEffect(managed));
    }
    return { played: true, finished: Promise.all(finishers).then(() => undefined) };
  }

  /** Play every remaining build step back-to-back (used for "play all"). */
  async playAll(): Promise<void> {
    if (!this.active) this.initialize();
    while (this.hasNext) {
      const { finished } = this.next();
      await finished;
    }
  }

  private playEffect(managed: ManagedEffect): Promise<void> {
    const { effect, el, startOffset } = managed;
    const isEntrance = effect.presetClass === 'entr';
    const isExit = effect.presetClass === 'exit';

    // Reveal entrance shapes before they animate in.
    if (isEntrance) {
      el.style.visibility = 'visible';
    }

    const duration = REDUCED_MOTION ? 1 : Math.max(1, effect.duration);
    const delay = REDUCED_MOTION ? 0 : Math.max(0, startOffset);
    const keyframes = buildKeyframes(el, effect, this.opts);

    let anim: Animation | undefined;
    if (typeof el.animate === 'function') {
      anim = el.animate(keyframes, {
        duration,
        delay,
        easing: 'cubic-bezier(0.4, 0, 0.2, 1)',
        fill: 'both',
      });
      this.running.push(anim);
    }

    const commit = (): void => {
      if (isExit) {
        el.style.opacity = '0';
        el.style.visibility = 'hidden';
      } else {
        el.style.opacity = '1';
        el.style.visibility = 'visible';
      }
      if (anim) {
        anim.cancel();
        this.running = this.running.filter((a) => a !== anim);
      }
    };

    if (!anim) {
      commit();
      return Promise.resolve();
    }
    return anim.finished.then(commit).catch(() => commit());
  }

  /** Cancel running animations and restore the slide to its pre-animation state. */
  reset(): void {
    for (const anim of this.running) {
      anim.cancel();
    }
    this.running = [];
    this.stepIndex = 0;
    for (const [el, rest] of this.restStates) {
      el.style.opacity = rest.opacity;
      el.style.visibility = rest.visibility;
      el.style.transform = rest.transform;
      el.style.clipPath = rest.clipPath;
    }
    this.active = false;
    this.entranceShapes.clear();
  }

  /** Tear down: cancel animations and clear references. */
  dispose(): void {
    this.reset();
    this.restStates.clear();
  }
}

/** Minimal CSS attribute-selector escaping for shape ids. */
function cssEscape(value: string): string {
  if (typeof CSS !== 'undefined' && typeof CSS.escape === 'function') {
    return CSS.escape(value);
  }
  return value.replace(/["\\\]]/g, '\\$&');
}
