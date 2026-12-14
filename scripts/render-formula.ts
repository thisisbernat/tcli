#!/usr/bin/env bun
import { readFileSync } from "node:fs";

const [tag, checksumsPath] = process.argv.slice(2);
if (!tag || !checksumsPath) {
  console.error("Usage: bun run scripts/render-formula.ts <tag> <checksums.txt>");
  process.exit(1);
}

const version = tag.replace(/^v/, "");
const checksums = new Map<string, string>();
for (const line of readFileSync(checksumsPath, "utf8").split(/\r?\n/)) {
  const trimmed = line.trim();
  if (!trimmed) continue;
  const match = /^([0-9a-f]{64})\s+\*?(.+)$/i.exec(trimmed);
  if (!match) continue;
  checksums.set(match[2]!, match[1]!.toLowerCase());
}

function shaFor(target: string): string {
  const filename = `tcli-${tag}-${target}.tar.gz`;
  const sha = checksums.get(filename);
  if (!sha) {
    throw new Error(`Missing checksum for ${filename} in ${checksumsPath}`);
  }
  return sha;
}

const baseUrl = `https://github.com/thisisbernat/tcli/releases/download/${tag}`;

const formula = `class Tcli < Formula
  desc "Microsoft Teams CLI using Teams web MSAL tokens"
  homepage "https://github.com/thisisbernat/tcli"
  version "${version}"
  license "MIT"

  on_macos do
    on_arm do
      url "${baseUrl}/tcli-${tag}-darwin-arm64.tar.gz"
      sha256 "${shaFor("darwin-arm64")}"
    end

    on_intel do
      url "${baseUrl}/tcli-${tag}-darwin-x64.tar.gz"
      sha256 "${shaFor("darwin-x64")}"
    end
  end

  on_linux do
    on_arm do
      url "${baseUrl}/tcli-${tag}-linux-arm64.tar.gz"
      sha256 "${shaFor("linux-arm64")}"
    end

    on_intel do
      url "${baseUrl}/tcli-${tag}-linux-x64.tar.gz"
      sha256 "${shaFor("linux-x64")}"
    end
  end

  def install
    bin.install "tcli"
  end

  test do
    assert_match version.to_s, shell_output("#{bin}/tcli --version")
  end
end
`;

process.stdout.write(formula);
