const SECONDS_PER_DAY = 86_400;
const UNIT_SECONDS = { h: 3600, m: 60, s: 1 } as const;
const UNIT_LIMITS = { h: 24, m: 60, s: 60 } as const;
const ELAPSED_TOKEN = /^\[(hh?|mm?|ss?)\]$/i;
const TIME_TOKEN = /^(hh?|mm?|ss?)$/i;
const FRACTION_TOKEN = /^\.(0+)$/;

export function isElapsedTimeFormat(format: string | undefined): boolean {
  return format !== undefined && /\[(?:hh?|mm?|ss?)\]/i.test(format.replace(/"[^"]*"|\\./g, ''));
}

export function formatElapsedTime(value: number, format: string): string | undefined {
  if (!isElapsedTimeFormat(format) || !Number.isFinite(value)) return undefined;

  const sections = Array.from(format.matchAll(/((?:"[^"]*"|\\.|[^;"\\])*)(?:;|$)/g), ([, section]) => section);
  const hasNegativeSection = value < 0 && Boolean(sections[1] && sections[1] !== '@');
  const section = value === 0 ? sections[2] || sections[0] : sections[hasNegativeSection ? 1 : 0];
  if (section === undefined) return undefined;
  const tokens = section.match(/"[^"]*"|\\.|\[[^\]]*\]|_.|\*.|hh?|mm?|ss?|\.0+|./gi) ?? [];
  if (!tokens.some(token => ELAPSED_TOKEN.test(token))) return undefined;

  const fractionalDigits = tokens.find(token => FRACTION_TOKEN.test(token))?.slice(1).length ?? 0;
  const hasSeconds = tokens.some(token => /^\[?ss?\]?$/i.test(token));
  const scale = 10 ** Math.min(fractionalDigits, 9);
  const seconds = Math.abs(value) * SECONDS_PER_DAY;
  const ticks = hasSeconds ? Math.round(seconds * scale) : seconds;
  const wholeSeconds = hasSeconds ? Math.floor(ticks / scale) : Math.floor(ticks + 1e-9);
  const fraction = String(ticks % scale).padStart(Math.min(fractionalDigits, 9), '0');

  const text = tokens.map(token => {
    const elapsed = ELAPSED_TOKEN.exec(token);
    const time = elapsed ?? TIME_TOKEN.exec(token);
    if (time) {
      const unit = time[1][0].toLowerCase() as keyof typeof UNIT_SECONDS;
      const count = Math.floor(wholeSeconds / UNIT_SECONDS[unit]);
      return String(elapsed ? count : count % UNIT_LIMITS[unit]).padStart(time[1].length, '0');
    }
    if (FRACTION_TOKEN.test(token)) return '.' + fraction.padEnd(fractionalDigits, '0');
    if (token.startsWith('"')) return token.slice(1, -1);
    if (token.startsWith('\\')) return token.slice(1);
    if (token.startsWith('_')) return ' ';
    if (token.startsWith('[') || token.startsWith('*')) return '';
    return token;
  }).join('');

  return value < 0 && !hasNegativeSection ? `-${text}` : text;
}
