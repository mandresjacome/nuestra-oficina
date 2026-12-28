/**
 * Which slide of the opened deck each saved one is. The editor numbers slides
 * by position every time it saves, so ids say nothing once a slide has been
 * added, moved or deleted. Shape names and words do come back.
 */
export type SlideTokens = string[];

/** Below this, two slides only have placeholders and common words in common. */
const SAME = 0.2;
/** A copy has to look a lot like its model: nothing else backs the guess. */
const COPY = 0.5;

export function tokensOf(xml: string): SlideTokens {
  // Fields hold the slide number, which changes along with the position.
  const own = xml.replace(/<a:fld .*?<\/a:fld>/gs, '');
  const names = [...own.matchAll(/<p:cNvPr [^>]*?\bname="([^"]+)"/g)].map(([, name]) => `#${name}`);
  const words = [...own.matchAll(/<a:t>([^<]*)/g)].flatMap(([, text]) => text.toLowerCase().split(/\s+/));
  return [...new Set([...names, ...words.filter(Boolean)])];
}

/** Shared share of two slides, 0 to 1; what every slide has hardly counts. */
function similarityOf(before: SlideTokens[]): (from: SlideTokens, to: SlideTokens) => number {
  const uses = new Map<string, number>();
  for (const slide of before) for (const token of slide) uses.set(token, (uses.get(token) ?? 0) + 1);
  const weight = (token: string): number => (token.startsWith('#') ? 0.25 : 1) / (uses.get(token) ?? 1);
  const total = (tokens: SlideTokens): number => tokens.reduce((sum, token) => sum + weight(token), 0);
  return (from, to) => {
    const known = new Set(from);
    const shared = total(to.filter((token) => known.has(token)));
    return shared ? (2 * shared) / (total(from) + total(to)) : 0;
  };
}

/**
 * For every saved slide, the index of the opened one it `own`s (-1 when new),
 * and the one it is `like`: the same, or the model it was duplicated from.
 */
export function matchSlides(before: SlideTokens[], after: SlideTokens[]): { own: number[]; like: number[] } {
  const similarity = similarityOf(before);
  const score = after.map((to) => before.map((from) => similarity(from, to)));
  const own = after.map(() => -1);
  const taken = new Set<number>();
  const pair = (to: number, from: number): void => {
    own[to] = from;
    taken.add(from);
  };

  // Most slides stay in order: take the best alignment that keeps it.
  const best = Array.from({ length: after.length + 1 }, () => Array.from({ length: before.length + 1 }, () => 0));
  const together = (to: number, from: number): number =>
    score[to][from] >= SAME ? best[to + 1][from + 1] + score[to][from] : -1;
  for (let to = after.length - 1; to >= 0; to--)
    for (let from = before.length - 1; from >= 0; from--)
      best[to][from] = Math.max(best[to + 1][from], best[to][from + 1], together(to, from));
  for (let to = 0, from = 0; to < after.length && from < before.length;) {
    if (best[to][from] === together(to, from)) pair(to++, from++);
    else if (best[to][from] === best[to][from + 1]) from++;
    else to++;
  }

  // Then the ones that were moved, the surest first.
  after
    .flatMap((_, to) => before.map((_slide, from) => ({ to, from, value: score[to][from] })))
    .filter(({ value }) => value >= SAME)
    .sort((a, b) => b.value - a.value)
    .forEach(({ to, from }) => {
      if (own[to] < 0 && !taken.has(from)) pair(to, from);
    });

  // As many unknown slides as missing ones between two known neighbours: rewritten in place.
  for (let start = 0; start < after.length; start++) {
    if (own[start] >= 0) continue;
    let end = start;
    while (end < after.length && own[end] < 0) end++;
    const first = start ? own[start - 1] + 1 : 0;
    const last = end < after.length ? own[end] : before.length;
    const free = Array.from({ length: Math.max(0, last - first) }, (_, at) => first + at).filter(
      (from) => !taken.has(from),
    );
    if (free.length === end - start) free.forEach((from, at) => pair(start + at, from));
    start = end;
  }

  const like = own.map((from, to) => {
    if (from >= 0) return from;
    const top = Math.max(0, ...score[to]);
    return top >= COPY ? score[to].indexOf(top) : -1;
  });
  return { own, like };
}
