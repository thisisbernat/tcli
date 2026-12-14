import emotionsAsset from "../assets/emotions.json";

const VARIATION_SELECTOR = "\uFE0F";
const ZERO_WIDTH_JOINER = "\u200D";
const SKIN_TONE_START = 0x1f3fb;
const SKIN_TONE_END = 0x1f3ff;
const TONE_MARKER = "-tone";

interface EmotionsJson {
  version: string;
  emojis: Record<string, string | string[]>;
  toneKeys: Record<string, string>;
}

const catalog = emotionsAsset as EmotionsJson;

let glyphToKeys: Map<string, string[]> | null = null;
let keyToGlyph: Map<string, string> | null = null;
let glyphToToneKey: Map<string, string> | null = null;

function ensureLoaded(): {
  glyphToKeys: Map<string, string[]>;
  keyToGlyph: Map<string, string>;
  glyphToToneKey: Map<string, string>;
} {
  if (glyphToKeys && keyToGlyph && glyphToToneKey) {
    return { glyphToKeys, keyToGlyph, glyphToToneKey };
  }
  glyphToKeys = new Map();
  keyToGlyph = new Map();
  glyphToToneKey = new Map(Object.entries(catalog.toneKeys));

  for (const [glyph, value] of Object.entries(catalog.emojis)) {
    const keys = Array.isArray(value) ? value : [value];
    if (keys.length === 0) continue;
    glyphToKeys.set(glyph, keys);
    for (const key of keys) {
      if (!keyToGlyph.has(key)) {
        keyToGlyph.set(key, glyph);
      }
    }
  }
  return { glyphToKeys, keyToGlyph, glyphToToneKey };
}

function stripVariationSelector(input: string): string {
  return input.replaceAll(VARIATION_SELECTOR, "");
}

function splitSkinTone(input: string): { base: string; tone: number | null } {
  let tone: number | null = null;
  let base = "";
  for (const ch of input) {
    const cp = ch.codePointAt(0) ?? 0;
    if (cp >= SKIN_TONE_START && cp <= SKIN_TONE_END) {
      tone = cp - SKIN_TONE_START + 1;
    } else {
      base += ch;
    }
  }
  return { base, tone };
}

function decodeHexPrefixKey(key: string): string | null {
  const match = /^([0-9a-f]{4,6})_[a-z0-9]+$/i.exec(key);
  if (!match?.[1]) return null;
  const cp = Number.parseInt(match[1], 16);
  if (!Number.isFinite(cp) || cp < 0x2000 || cp > 0x10ffff) return null;
  try {
    return String.fromCodePoint(cp);
  } catch {
    return null;
  }
}

export function insertSkinTone(base: string, tone: number): string {
  if (tone < 1 || tone > 5) return base;
  const modifier = String.fromCodePoint(SKIN_TONE_START + tone - 1);
  const zwj = base.indexOf(ZERO_WIDTH_JOINER);
  const head = zwj >= 0 ? base.slice(0, zwj) : base;
  const tail = zwj >= 0 ? base.slice(zwj) : "";
  const cleanHead = head.endsWith(VARIATION_SELECTOR) ? head.slice(0, -1) : head;
  return `${cleanHead}${modifier}${tail}`;
}

export function isCustomEmojiKey(key: string): boolean {
  const semi = key.indexOf(";");
  if (semi <= 0) return false;
  const objectId = key.slice(semi + 1);
  return objectId.length > 0 && /^[A-Za-z0-9-]+$/.test(objectId);
}

/**
 * Resolves a Unicode emoji (or raw Teams reaction key) into the Teams chatsvc emotion key.
 */
export function reactionKeyForInput(input: string): string | null {
  const trimmed = input.trim();
  if (!trimmed) return null;
  if (isCustomEmojiKey(trimmed)) return trimmed;

  const { glyphToKeys: byGlyph, keyToGlyph: byKey, glyphToToneKey: byTone } = ensureLoaded();
  // Already a raw Teams key (e.g. "like", "heart", "laugh", "yes-tone2")
  if (byKey.has(trimmed)) return trimmed;
  const toneIdx = trimmed.lastIndexOf(TONE_MARKER);
  if (toneIdx > 0 && byKey.has(trimmed.slice(0, toneIdx))) return trimmed;

  const { base, tone } = splitSkinTone(trimmed);
  const bare = stripVariationSelector(base);
  const keys = byGlyph.get(bare) ?? byGlyph.get(base);
  if (!keys || keys.length === 0) return null;
  if (tone !== null) {
    const toneBase = byTone.get(bare) ?? byTone.get(base) ?? keys[0]!;
    return `${toneBase}${TONE_MARKER}${tone}`;
  }
  return keys[0]!;
}

/**
 * Converts a Teams chatsvc emotion key (e.g. `like`, `heart`, `yes-tone2`) to its Unicode emoji.
 */
export function emojiForReactionKey(key: string): string {
  const { keyToGlyph: byKey } = ensureLoaded();
  const direct = byKey.get(key);
  if (direct) return direct;

  const toneIdx = key.lastIndexOf(TONE_MARKER);
  if (toneIdx > 0) {
    const baseKey = key.slice(0, toneIdx);
    const toneNum = Number.parseInt(key.slice(toneIdx + TONE_MARKER.length), 10);
    const baseGlyph = byKey.get(baseKey) ?? decodeHexPrefixKey(baseKey);
    if (baseGlyph && Number.isFinite(toneNum) && toneNum >= 1 && toneNum <= 5) {
      return insertSkinTone(baseGlyph, toneNum);
    }
  }

  if (isCustomEmojiKey(key)) {
    return `:${key.slice(0, key.indexOf(";"))}:`;
  }
  return decodeHexPrefixKey(key) ?? key;
}

export function allReactionKeysForInput(input: string): string[] {
  const trimmed = input.trim();
  if (!trimmed) return [];
  if (isCustomEmojiKey(trimmed)) return [trimmed];
  const { glyphToKeys: byGlyph, keyToGlyph: byKey } = ensureLoaded();
  if (byKey.has(trimmed)) return [trimmed];
  const { base, tone } = splitSkinTone(trimmed);
  const bare = stripVariationSelector(base);
  const plain = byGlyph.get(bare) ?? byGlyph.get(base) ?? [];
  const primary = reactionKeyForInput(trimmed);
  const out: string[] = [];
  if (primary) out.push(primary);
  for (const k of plain) {
    if (!out.includes(k)) out.push(k);
  }
  if (tone !== null && out.length === 0 && primary) return [primary];
  return out;
}
