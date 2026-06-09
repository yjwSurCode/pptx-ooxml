import { describe, expect, it } from 'vitest';
import { parseXml } from '../../../src/parser/XmlParser';
import { parseAnimations } from '../../../src/model/Animation';

const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

/** Build a `p:sld` root with the given inner `p:timing` XML (or none). */
function slideWith(timing: string): ReturnType<typeof parseXml> {
  return parseXml(
    `<p:sld ${P} ${A}><p:cSld><p:spTree/></p:cSld>${timing}</p:sld>`,
  );
}

/** A main-sequence wrapper around the given click-group `p:par` elements. */
function mainSeq(clicks: string): string {
  return `
  <p:timing>
    <p:tnLst>
      <p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst>
        <p:seq concurrent="1" nextAc="seek">
          <p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
            ${clicks}
          </p:childTnLst></p:cTn>
        </p:seq>
      </p:childTnLst></p:cTn></p:par>
    </p:tnLst>
  </p:timing>`;
}

/** A single effect time node targeting `spid`. */
function effect(opts: {
  spid: string;
  presetClass?: string;
  presetID?: string;
  presetSubtype?: string;
  nodeType?: string;
  dur?: string;
  delay?: string;
  filter?: string;
}): string {
  const {
    spid,
    presetClass = 'entr',
    presetID = '2',
    presetSubtype = '0',
    nodeType = 'clickEffect',
    dur = '500',
    delay = '0',
    filter,
  } = opts;
  const behavior = filter
    ? `<p:animEffect transition="in" filter="${filter}"><p:cBhvr><p:cTn id="99" dur="${dur}"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:animEffect>`
    : `<p:anim><p:cBhvr><p:cTn id="99" dur="${dur}"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:anim>`;
  return `
  <p:par><p:cTn id="100" presetID="${presetID}" presetClass="${presetClass}" presetSubtype="${presetSubtype}" nodeType="${nodeType}" fill="hold">
    <p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>
    <p:childTnLst>${behavior}</p:childTnLst>
  </p:cTn></p:par>`;
}

/** Wrap effects in a click-group `p:par` (a build step). */
function click(effects: string): string {
  return `
  <p:par><p:cTn id="50" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
    <p:childTnLst>${effects}</p:childTnLst>
  </p:cTn></p:par>`;
}

describe('parseAnimations', () => {
  it('returns undefined when there is no timing tree', () => {
    expect(parseAnimations(slideWith(''))).toBeUndefined();
  });

  it('returns undefined when there is no main sequence', () => {
    const timing = '<p:timing><p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"/></p:par></p:tnLst></p:timing>';
    expect(parseAnimations(slideWith(timing))).toBeUndefined();
  });

  it('parses a single click group with one entrance effect', () => {
    const root = slideWith(
      mainSeq(click(effect({ spid: '10', presetID: '2', presetSubtype: '4', dur: '750' }))),
    );
    const anim = parseAnimations(root);
    expect(anim).toBeDefined();
    expect(anim!.groups).toHaveLength(1);

    const [group] = anim!.groups;
    expect(group.effects).toHaveLength(1);
    const [fx] = group.effects;
    expect(fx.shapeId).toBe('10');
    expect(fx.presetClass).toBe('entr');
    expect(fx.presetId).toBe(2);
    expect(fx.presetSubtype).toBe(4);
    expect(fx.trigger).toBe('onClick');
    expect(fx.duration).toBe(750);
    expect(fx.delay).toBe(0);
  });

  it('parses multiple click groups and within-group triggers', () => {
    const root = slideWith(
      mainSeq(
        click(effect({ spid: '10' })) +
          click(
            effect({ spid: '11', nodeType: 'clickEffect' }) +
              effect({ spid: '12', nodeType: 'withEffect' }) +
              effect({ spid: '13', nodeType: 'afterEffect' }),
          ),
      ),
    );
    const anim = parseAnimations(root)!;
    expect(anim.groups).toHaveLength(2);
    expect(anim.groups[0].effects.map((e) => e.shapeId)).toEqual(['10']);

    const second = anim.groups[1].effects;
    expect(second.map((e) => e.shapeId)).toEqual(['11', '12', '13']);
    expect(second.map((e) => e.trigger)).toEqual(['onClick', 'withPrevious', 'afterPrevious']);
  });

  it('captures the animEffect filter for direction/kind hints', () => {
    const root = slideWith(mainSeq(click(effect({ spid: '7', filter: 'wipe(up)' }))));
    const fx = parseAnimations(root)!.groups[0].effects[0];
    expect(fx.filter).toBe('wipe(up)');
  });

  it('uses the animEffect duration, not the 1ms visibility <p:set> helper', () => {
    // Real PowerPoint wraps each entrance as a 1ms visibility set followed by
    // the actual animEffect. The parser must ignore the set's dur="1".
    const withSet = `
      <p:par><p:cTn id="100" presetID="3" presetClass="entr" presetSubtype="10" nodeType="clickEffect" fill="hold">
        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
        <p:childTnLst>
          <p:set>
            <p:cBhvr>
              <p:cTn id="98" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
              <p:tgtEl><p:spTgt spid="5"/></p:tgtEl>
              <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
            </p:cBhvr>
            <p:to><p:strVal val="visible"/></p:to>
          </p:set>
          <p:animEffect transition="in" filter="blinds(horizontal)">
            <p:cBhvr><p:cTn id="99" dur="500"/><p:tgtEl><p:spTgt spid="5"/></p:tgtEl></p:cBhvr>
          </p:animEffect>
        </p:childTnLst>
      </p:cTn></p:par>`;
    const fx = parseAnimations(slideWith(mainSeq(click(withSet))))!.groups[0].effects[0];
    expect(fx.shapeId).toBe('5');
    expect(fx.duration).toBe(500);
  });

  it('skips effects without a resolvable target shape', () => {
    const noTarget = `
      <p:par><p:cTn id="100" presetClass="entr" presetID="2" nodeType="clickEffect">
        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
        <p:childTnLst><p:anim><p:cBhvr><p:cTn id="99" dur="500"/><p:tgtEl/></p:cBhvr></p:anim></p:childTnLst>
      </p:cTn></p:par>`;
    const root = slideWith(mainSeq(click(noTarget)));
    expect(parseAnimations(root)).toBeUndefined();
  });
});
