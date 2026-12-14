#!/usr/bin/env bun
/**
 * Fetches Microsoft Teams' public personal-expressions emoticon catalog directly from
 * Teams web CDN metadata and generates `src/assets/emotions.json`.
 *
 * Usage:
 *   bun run scripts/sync-emotions.ts
 *   bun run scripts/sync-emotions.ts --locale en-us
 */

import { writeFileSync } from "node:fs";
import { resolve } from "node:path";

const TEAMS_WEB_URL = "https://teams.cloud.microsoft/";
const TEAMS_CDN_ORIGIN = "https://statics.teams.cdn.office.net";
const CHROME_UA =
  "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36";

const OUTPUT_PATH = resolve(import.meta.dir, "../src/assets/emotions.json");

/**
 * Preferred default Teams reaction keys for emojis where Microsoft's catalog lists
 * a novelty or variant emoticon ahead of the standard reaction key.
 */
const PREFERRED_PRIMARY_KEYS: Record<string, string> = {
  "👏": "clap",
  "🙌": "handsinair",
  "♻": "recycle",
};

interface TeamsEmoticon {
  id?: string;
  unicode?: string;
  diverse?: boolean;
  popularityRank?: number | null;
}

interface TeamsCatalog {
  categories?: Array<{
    id?: string;
    title?: string;
    emoticons?: TeamsEmoticon[];
  }>;
}

export interface EmotionsAsset {
  version: string;
  emojis: Record<string, string | string[]>;
  toneKeys: Record<string, string>;
}

function normalizeGlyph(raw: string): string {
  return raw.replaceAll("\uFE0F", "").trim();
}

async function fetchText(url: string): Promise<string> {
  const res = await fetch(url, {
    headers: { "User-Agent": CHROME_UA },
    signal: AbortSignal.timeout(20_000),
  });
  if (!res.ok) {
    throw new Error(`HTTP ${res.status} fetching ${url}`);
  }
  return await res.text();
}

async function discoverMetadataUrl(locale: string): Promise<{ url: string; version: string }> {
  const html = await fetchText(TEAMS_WEB_URL);
  const configMatch = html.match(
    /https:\/\/[a-z0-9.-]+\/teams-modular-packages\/hashed-assets\/config-prod-[a-f0-9]+\.js/i,
  );
  if (!configMatch) {
    throw new Error(`Could not locate config-prod-*.js bundle in ${TEAMS_WEB_URL}`);
  }

  const configJs = await fetchText(configMatch[0]);
  const pathMatch = configJs.match(/emojiMetadataCdnPath:\[\{value:"([^"]+)"/);
  const versionMatch = configJs.match(/emoticonAssetVersion:\[\{value:"([^"]+)"/);
  if (!pathMatch?.[1] || !versionMatch?.[1]) {
    throw new Error(`Could not extract emojiMetadataCdnPath / emoticonAssetVersion from ${configMatch[0]}`);
  }

  const cdnPath = pathMatch[1].replace(/\/+$/, "");
  const version = versionMatch[1];
  const url = `${TEAMS_CDN_ORIGIN}${cdnPath}/${version}/${locale}.json`;
  return { url, version };
}

function buildAsset(catalog: TeamsCatalog, version: string): EmotionsAsset {
  interface Candidate {
    id: string;
    diverse: boolean;
    ranked: boolean;
  }

  const grouped = new Map<string, Candidate[]>();

  for (const category of catalog.categories ?? []) {
    for (const item of category.emoticons ?? []) {
      const id = item.id?.trim();
      const glyph = item.unicode ? normalizeGlyph(item.unicode) : "";
      if (!id || !glyph) continue;

      let list = grouped.get(glyph);
      if (!list) {
        list = [];
        grouped.set(glyph, list);
      }
      if (list.some((existing) => existing.id === id)) continue;
      list.push({
        id,
        diverse: Boolean(item.diverse),
        ranked: typeof item.popularityRank === "number",
      });
    }
  }

  const emojis: Record<string, string | string[]> = {};
  const toneKeys: Record<string, string> = {};

  for (const [glyph, candidates] of grouped) {
    const preferred = PREFERRED_PRIMARY_KEYS[glyph];
    const ordered = [...candidates].sort((a, b) => {
      if (preferred) {
        if (a.id === preferred) return -1;
        if (b.id === preferred) return 1;
      }
      if (a.ranked !== b.ranked) return a.ranked ? -1 : 1;
      return 0;
    });

    const ids = ordered.map((c) => c.id);
    emojis[glyph] = ids.length === 1 ? ids[0]! : ids;

    // Record explicit tone-capable key when the primary key does not support skin tones
    // but another alias for the same emoji does (e.g. 👍 primary="like", toneKey="yes").
    const primary = ordered[0]!;
    if (!primary.diverse) {
      const diverseRanked = ordered.find((c) => c.diverse && c.ranked);
      if (diverseRanked) {
        toneKeys[glyph] = diverseRanked.id;
      }
    }
  }

  return { version, emojis, toneKeys };
}

function formatAssetJson(asset: EmotionsAsset): string {
  const emojiLines = Object.entries(asset.emojis).map(
    ([glyph, value]) => `    ${JSON.stringify(glyph)}: ${JSON.stringify(value)}`,
  );
  const toneLines = Object.entries(asset.toneKeys).map(
    ([glyph, key]) => `    ${JSON.stringify(glyph)}: ${JSON.stringify(key)}`,
  );
  return [
    "{",
    `  "version": ${JSON.stringify(asset.version)},`,
    '  "emojis": {',
    emojiLines.join(",\n"),
    "  },",
    '  "toneKeys": {',
    toneLines.join(",\n"),
    "  }",
    "}",
    "",
  ].join("\n");
}

async function main(): Promise<void> {
  const localeIdx = process.argv.indexOf("--locale");
  const locale = (localeIdx >= 0 ? process.argv[localeIdx + 1] : undefined) || "en-us";

  const { url, version } = await discoverMetadataUrl(locale);
  console.error(`Fetching Teams emoticon catalog (${version}) from ${url}...`);
  const catalog = JSON.parse(await fetchText(url)) as TeamsCatalog;
  const asset = buildAsset(catalog, version);

  writeFileSync(OUTPUT_PATH, formatAssetJson(asset), "utf8");
  console.error(
    `Wrote ${Object.keys(asset.emojis).length} emojis (${Object.keys(asset.toneKeys).length} tone overrides) to ${OUTPUT_PATH}`,
  );
}

await main();
