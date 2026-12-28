import type { OfficePackage } from './archive';
import { EMU_PER_MASTER_UNIT, readLegacySlides } from './ppt-binary';
import type { Box, LegacySlide } from './ppt-binary';
import { matchSlides, tokensOf } from './slide-match';
import type { SlideTokens } from './slide-match';

const PRESENTATION = 'ppt/presentation.xml';
const SLIDE = /^ppt\/slides\/slide\d+\.xml$/;
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE_RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const COMMENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml';
const SECTION_EXT = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}';

/** Slides are indexes into the deck as it was opened. */
type Section = { open: string; slides: number[] };
type TextEffect = { slide: number; shape: string; text: string; effect: string };
export type SlideMemory = { slides: SlideTokens[]; sections: Section[]; effects: TextEffect[] };

const relsOf = (part: string): string => part.replace(/([^/]+)$/, '_rels/$1.rels');
const attribute = (tag: string, name: string): string | undefined => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];
const escapeXml = (text: string): string =>
  text
    // XML 1.0 cannot carry these at all, escaped or not.
    .replace(/[^\t\n\r\u0020-\ufffd]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

/** [slide id, part name] in presentation order. */
async function slidesOf(file: OfficePackage): Promise<[string, string][]> {
  const xml = (await file.text(PRESENTATION)) ?? '';
  const targets = new Map<string, string>();
  for (const [tag] of ((await file.text(relsOf(PRESENTATION))) ?? '').matchAll(/<Relationship [^>]*>/g))
    targets.set(attribute(tag, 'Id') ?? '', (attribute(tag, 'Target') ?? '').replace(/^\/?(?:ppt\/)?/, 'ppt/'));
  return [...xml.matchAll(/<p:sldId [^>]*>/g)].map(([tag]) => [
    /\sid="(\d+)"/.exec(tag)?.[1] ?? '',
    targets.get(attribute(tag, 'r:id') ?? '') ?? '',
  ]);
}

const shapesOf = (xml: string): RegExpMatchArray[] => [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gs)];
const shapeName = (shape: string): string => attribute(/<p:cNvPr [^>]*>/.exec(shape)?.[0] ?? '', 'name') ?? '';
const RUN = /<a:r>(<a:rPr(?: [^>]*)?(?:\/>|>.*?<\/a:rPr>))?(<a:t[^>]*>)([^<]*)/gs;
const EFFECT = /<a:effectLst>.*?<\/a:effectLst>/s;

export async function rememberPptx(file: OfficePackage): Promise<SlideMemory> {
  const xml = (await file.text(PRESENTATION)) ?? '';
  const order = await slidesOf(file);
  const position = new Map(order.map(([id], index) => [id, index]));
  const sections = [...xml.matchAll(/(<p14:section [^>]*>)(.*?)<\/p14:section>/gs)].map(([, open, body]) => ({
    open,
    slides: [...body.matchAll(/<p14:sldId [^>]*\bid="(\d+)"/g)].flatMap(([, id]) => position.get(id) ?? []),
  }));
  const slides: SlideTokens[] = [];
  const effects: TextEffect[] = [];
  for (const [slide, [, part]] of order.entries()) {
    const content = (await file.text(part)) ?? '';
    slides.push(tokensOf(content));
    for (const [shape] of shapesOf(content)) {
      for (const [, properties, , text] of shape.matchAll(RUN)) {
        const effect = EFFECT.exec(properties ?? '')?.[0];
        if (effect) effects.push({ slide, shape: shapeName(shape), text, effect });
      }
    }
  }
  return { slides, sections, effects };
}

/**
 * A section for every saved slide, given the one each belongs to (undefined for
 * a new slide). PowerPoint wants sections to be contiguous and in order, so this
 * keeps as many slides as possible at home; the rest join the slide before them.
 */
function assignSections(homes: (number | undefined)[]): number[] {
  const used = [...new Set(homes.filter((home) => home !== undefined))].sort((a, b) => a - b);
  let totals = used.map(() => 0);
  const steps = homes.map((home, slide) => {
    const from: number[] = [];
    totals = used.map((section, at) => {
      let top = -Infinity;
      for (let previous = 0; previous <= at; previous++) {
        const opens = previous !== at;
        // Belonging decides; between equals, a section opens on a slide of its own.
        const value = totals[previous] + (home === section ? 100 + (opens ? 1 : 0) : opens && slide ? -10 : 0);
        if (value > top) {
          top = value;
          from[at] = previous;
        }
      }
      return top;
    });
    return from;
  });
  let at = totals.indexOf(Math.max(...totals));
  const assigned: number[] = [];
  for (let slide = homes.length - 1; slide >= 0; slide--) {
    assigned[slide] = used[at];
    at = steps[slide][at];
  }
  return assigned;
}

/** The editor has no notion of sections and saves without them. */
function restoreSections(xml: string, sections: Section[], own: number[]): string {
  if (!sections.length || xml.includes('<p14:sectionLst')) return xml;
  const home = new Map(sections.flatMap(({ slides }, index) => slides.map((slide) => [slide, index] as const)));
  const homes = own.map((slide) => home.get(slide));
  if (homes.every((section) => section === undefined)) return xml;
  const assigned = assignSections(homes);
  const ids = [...xml.matchAll(/<p:sldId (?:[^>]*\s)?id="(\d+)"/g)].map(([, id]) => id);
  const body = sections
    .map(({ open, slides }, index) => {
      const run = ids.filter((_, slide) => assigned[slide] === index);
      // One that lost all its slides goes; one that was empty from the start stays.
      return slides.length && !run.length
        ? ''
        : `${open}<p14:sldIdLst>${run.map((id) => `<p14:sldId id="${id}"/>`).join('')}</p14:sldIdLst></p14:section>`;
    })
    .join('');
  const ext = `<p:ext uri="${SECTION_EXT}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">${body}</p14:sectionLst></p:ext>`;
  if (/<p:extLst>.*<\/p:extLst>\s*<\/p:presentation>/s.test(xml))
    return xml.replace(/<\/p:extLst>(\s*<\/p:presentation>)/, `${ext}</p:extLst>$1`);
  return xml.replace(/(?:<p:extLst\s*\/>\s*)?<\/p:presentation>/, `<p:extLst>${ext}</p:extLst></p:presentation>`);
}

/** Text shadows and glows survive x2t but not the editor. */
function restoreTextEffects(xml: string, effects: TextEffect[]): string {
  return xml.replace(/<p:sp>.*?<\/p:sp>/gs, (shape) => {
    const own = effects.filter((entry) => entry.shape === shapeName(shape));
    if (!own.length) return shape;
    // Retyped text matches no run any more; a shape with a single look keeps it.
    const only = new Set(own.map((entry) => entry.effect)).size === 1 ? own[0].effect : undefined;
    return shape.replace(RUN, (run, properties: string | undefined, open: string, text: string) => {
      const effect = own.find((entry) => entry.text === text)?.effect ?? only;
      if (!effect || !properties || !text || /<a:effect(?:Lst|Dag)/.test(properties)) return run;
      const full = properties.endsWith('/>') ? `${properties.slice(0, -2)}></a:rPr>` : properties;
      const at = full.search(
        /<a:(?:highlight|uLnTx|uLn|uFillTx|uFill|latin|ea|cs|sym|hlinkClick|hlinkMouseOver|rtl|extLst)[ />]|<\/a:rPr>$/,
      );
      return `<a:r>${full.slice(0, at)}${effect}${full.slice(at)}${open}${text}`;
    });
  });
}

/** A direction left out means "from the right"; the editor reads it as "from below". */
export async function repairOpenedPptx(file: OfficePackage): Promise<void> {
  for (const name of file.names().filter((entry) => SLIDE.test(entry)))
    await file.edit(name, (xml) => xml.replace(/<p:push(?![^>]*\bdir=)/g, '<p:push dir="l"'));
}

export async function repairSavedPptx(file: OfficePackage, memory: SlideMemory): Promise<void> {
  if (!memory.sections.length && !memory.effects.length) return;
  const order = await slidesOf(file);
  const saved: SlideTokens[] = [];
  for (const [, part] of order) saved.push(tokensOf((await file.text(part)) ?? ''));
  const { own, like } = matchSlides(memory.slides, saved);
  await file.edit(PRESENTATION, (xml) => restoreSections(xml, memory.sections, own));
  for (const [index, [, part]] of order.entries()) {
    const effects = memory.effects.filter((entry) => entry.slide === like[index]);
    if (effects.length) await file.edit(part, (xml) => restoreTextEffects(xml, effects));
  }
}

/** x2t writes no size for a line that is perfectly horizontal or vertical: PowerPoint draws nothing. */
const restoreLineSizes = (xml: string, anchors: Map<number, Box>): string =>
  xml.replace(/<p:(sp|cxnSp)>.*?<\/p:\1>/gs, (shape) => {
    const box = anchors.get(Number(attribute(/<p:cNvPr [^>]*>/.exec(shape)?.[0] ?? '', 'id')));
    if (!box) return shape;
    const width = Math.round(Math.abs(box.right - box.left) * EMU_PER_MASTER_UNIT);
    const height = Math.round(Math.abs(box.bottom - box.top) * EMU_PER_MASTER_UNIT);
    return shape.replace(/(<a:xfrm[^>]*><a:off [^>]*\/>)(<\/a:xfrm>)/, `$1<a:ext cx="${width}" cy="${height}"/>$2`);
  });

async function addComments(file: OfficePackage, slides: { part: string; slide: LegacySlide }[]): Promise<void> {
  const authors: { name: string; initials: string; last: number }[] = [];
  const parts: string[] = [];
  for (const { part, slide } of slides) {
    if (!slide.comments.length) continue;
    const body = slide.comments.map((comment) => {
      let author = authors.findIndex((entry) => entry.name === comment.author);
      if (author < 0) author = authors.push({ name: comment.author, initials: comment.initials, last: 0 }) - 1;
      const idx = ++authors[author].last;
      return `<p:cm authorId="${author}" dt="${comment.date}" idx="${idx}"><p:pos x="${comment.x}" y="${comment.y}"/><p:text>${escapeXml(comment.text)}</p:text></p:cm>`;
    });
    const name = `comments/comment${parts.length + 1}.xml`;
    parts.push(name);
    file.write(
      `ppt/${name}`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:cmLst xmlns:p="${MAIN}">${body.join('')}</p:cmLst>`,
    );
    await file.edit(relsOf(part), (xml) => addRelationship(xml, 'rIdLegacyComments', 'comments', `../${name}`));
  }
  if (!parts.length) return;
  const list = authors
    .map(
      ({ name, initials, last }, id) =>
        `<p:cmAuthor id="${id}" name="${escapeXml(name)}" initials="${escapeXml(initials)}" lastIdx="${last}" clrIdx="${id}"/>`,
    )
    .join('');
  file.write(
    'ppt/commentAuthors.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:cmAuthorLst xmlns:p="${MAIN}">${list}</p:cmAuthorLst>`,
  );
  await file.edit(relsOf(PRESENTATION), (xml) =>
    addRelationship(xml, 'rIdLegacyAuthors', 'commentAuthors', 'commentAuthors.xml'),
  );
  await file.edit('[Content_Types].xml', (xml) =>
    xml.replace(
      '</Types>',
      `${parts.map((name) => `<Override PartName="/ppt/${name}" ContentType="${COMMENT_TYPE}.comments+xml"/>`).join('')}<Override PartName="/ppt/commentAuthors.xml" ContentType="${COMMENT_TYPE}.commentAuthors+xml"/></Types>`,
    ),
  );
}

const addRelationship = (xml: string, id: string, type: string, target: string): string =>
  (xml.includes('</Relationships>') ? xml : `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"></Relationships>`).replace(
    '</Relationships>',
    `<Relationship Id="${id}" Type="${RELATIONSHIPS}/${type}" Target="${target}"/></Relationships>`,
  );

/** A binary this cannot follow costs the lines and comments, not the other repairs. */
function legacySlides(original: Uint8Array): LegacySlide[] {
  try {
    return readLegacySlides(original);
  } catch (error) {
    console.warn('Legacy presentation not readable:', error);
    return [];
  }
}

/** The package x2t made out of a .ppt, before the editor reads it. */
export async function repairConvertedPpt(file: OfficePackage, original: Uint8Array): Promise<void> {
  // Media are looked up by lowercase extension further on; an upper-case one is dropped.
  for (const name of file.names()) {
    const lower = name.replace(/\.[^./]+$/, (extension) => extension.toLowerCase());
    if (!name.startsWith('ppt/media/') || lower === name) continue;
    const data = await file.read(name);
    if (!data) continue;
    file.write(lower, data);
    file.remove(name);
    for (const rels of file.names().filter((entry) => entry.endsWith('.rels')))
      await file.edit(rels, (xml) => xml.replaceAll(name.slice('ppt/'.length), lower.slice('ppt/'.length)));
  }

  const legacy = new Map(legacySlides(original).map((slide) => [String(slide.id), slide]));
  const slides: { part: string; slide: LegacySlide }[] = [];
  for (const [id, part] of await slidesOf(file)) {
    const slide = legacy.get(id);
    if (slide) slides.push({ part, slide });
    await file.edit(part, (xml) => {
      // PowerPoint takes advAuto="0" as "start after the previous one", overriding the click.
      const clicks = /nodeType="afterEffect"/.test(xml) ? xml : xml.replace(/(<p:bldP [^>]*?) advAuto="0"/g, '$1');
      return slide ? restoreLineSizes(clicks, slide.anchors) : clicks;
    });
  }
  await addComments(file, slides);
}
