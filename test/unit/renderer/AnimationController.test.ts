import { describe, expect, it, beforeEach } from 'vitest';
import { AnimationController } from '../../../src/renderer/AnimationController';
import type { SlideAnimations } from '../../../src/model/Animation';

function makeSlide(): { container: HTMLElement; shapes: Record<string, HTMLElement> } {
  const container = document.createElement('div');
  container.style.position = 'relative';
  const shapes: Record<string, HTMLElement> = {};
  for (const id of ['10', '11', '12']) {
    const el = document.createElement('div');
    el.dataset.shapeId = id;
    el.style.position = 'absolute';
    container.appendChild(el);
    shapes[id] = el;
  }
  document.body.appendChild(container);
  return { container, shapes };
}

function entrance(spid: string, trigger: SlideAnimations['groups'][number]['effects'][number]['trigger'] = 'onClick') {
  return {
    shapeId: spid,
    presetClass: 'entr' as const,
    presetId: 10,
    trigger,
    delay: 0,
    duration: 500,
  };
}

describe('AnimationController', () => {
  beforeEach(() => {
    document.body.innerHTML = '';
  });

  it('reports group count and animation presence', () => {
    const { container } = makeSlide();
    const anim: SlideAnimations = {
      groups: [{ effects: [entrance('10')] }, { effects: [entrance('11')] }],
    };
    const ctrl = new AnimationController(container, anim, { slideWidth: 960, slideHeight: 540 });
    expect(ctrl.hasAnimations).toBe(true);
    expect(ctrl.groupCount).toBe(2);
    expect(ctrl.currentStep).toBe(0);
    expect(ctrl.hasNext).toBe(true);
  });

  it('hides entrance shapes on initialize', () => {
    const { container, shapes } = makeSlide();
    const anim: SlideAnimations = { groups: [{ effects: [entrance('10')] }] };
    const ctrl = new AnimationController(container, anim, { slideWidth: 960, slideHeight: 540 });
    ctrl.initialize();
    expect(shapes['10'].style.visibility).toBe('hidden');
    expect(shapes['11'].style.visibility).toBe('');
  });

  it('reveals shapes step by step via next()', async () => {
    const { container, shapes } = makeSlide();
    const anim: SlideAnimations = {
      groups: [{ effects: [entrance('10')] }, { effects: [entrance('11')] }],
    };
    const ctrl = new AnimationController(container, anim, { slideWidth: 960, slideHeight: 540 });
    ctrl.initialize();

    const first = ctrl.next();
    expect(first.played).toBe(true);
    await first.finished;
    expect(shapes['10'].style.visibility).toBe('visible');
    expect(shapes['11'].style.visibility).toBe('hidden');
    expect(ctrl.currentStep).toBe(1);

    const second = ctrl.next();
    await second.finished;
    expect(shapes['11'].style.visibility).toBe('visible');
    expect(ctrl.hasNext).toBe(false);

    expect(ctrl.next().played).toBe(false);
  });

  it('restores resting state on reset', async () => {
    const { container, shapes } = makeSlide();
    const anim: SlideAnimations = { groups: [{ effects: [entrance('10')] }] };
    const ctrl = new AnimationController(container, anim, { slideWidth: 960, slideHeight: 540 });
    ctrl.initialize();
    await ctrl.next().finished;
    ctrl.reset();
    expect(shapes['10'].style.visibility).toBe('');
    expect(shapes['10'].style.opacity).toBe('');
    expect(ctrl.currentStep).toBe(0);
  });

  it('ignores effects whose target element is missing', () => {
    const { container } = makeSlide();
    const anim: SlideAnimations = { groups: [{ effects: [entrance('999')] }] };
    const ctrl = new AnimationController(container, anim, { slideWidth: 960, slideHeight: 540 });
    expect(ctrl.hasAnimations).toBe(false);
    expect(ctrl.groupCount).toBe(0);
  });
});
