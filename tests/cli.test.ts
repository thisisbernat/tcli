import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import {
  hasJsonFlagInArgv,
  parseIntOption,
  parseRecentKinds,
  parseSearchScope,
} from "../src/cli-options";

const CLI_PATH = resolve(import.meta.dir, "../src/cli.ts");

function runCli(args: string[]): { exitCode: number; stdout: string; stderr: string } {
  const proc = Bun.spawnSync(["bun", "run", CLI_PATH, ...args], {
    stdout: "pipe",
    stderr: "pipe",
    env: { ...process.env, NO_COLOR: "1" },
  });
  return {
    exitCode: proc.exitCode,
    stdout: new TextDecoder().decode(proc.stdout),
    stderr: new TextDecoder().decode(proc.stderr),
  };
}

describe("CLI option parsers", () => {
  test("parseIntOption rejects non-integers, trailing text, floats, and out-of-range values", () => {
    const parseLimit = parseIntOption(1, 200);
    expect(parseLimit("1")).toBe(1);
    expect(parseLimit("200")).toBe(200);
    for (const bad of ["", "abc", "10abc", "1.5", "0", "-5", "201", " 10 "]) {
      expect(() => parseLimit(bad)).toThrow();
    }

    const parseOffset = parseIntOption(0);
    expect(parseOffset("0")).toBe(0);
    expect(parseOffset("42")).toBe(42);
    expect(() => parseOffset("-1")).toThrow();
  });

  test("parseRecentKinds validates and deduplicates kinds", () => {
    expect(parseRecentKinds("chat,channel,meeting")).toEqual(["chat", "channel", "meeting"]);
    expect(parseRecentKinds("CHAT, chat, Meeting")).toEqual(["chat", "meeting"]);
    for (const bad of ["", "invalid", "chat,invalid", "chat,"]) {
      expect(() => parseRecentKinds(bad)).toThrow();
    }
  });

  test("parseSearchScope validates scopes", () => {
    expect(parseSearchScope("Messages")).toBe("messages");
    expect(parseSearchScope("all")).toBe("all");
    expect(() => parseSearchScope("invalid")).toThrow();
  });

  test("hasJsonFlagInArgv ignores --json after -- or as an option value", () => {
    const valueFlags = new Set(["--subject", "--profile", "-o", "--output"]);
    expect(hasJsonFlagInArgv(["--json", "chats"], valueFlags)).toBe(true);
    expect(hasJsonFlagInArgv(["chats", "--json"], valueFlags)).toBe(true);
    expect(hasJsonFlagInArgv(["send", "19:abc", "--", "--json"], valueFlags)).toBe(false);
    expect(hasJsonFlagInArgv(["send", "19:abc", "--subject", "--json", "hi"], valueFlags)).toBe(
      false,
    );
    expect(hasJsonFlagInArgv(["image", "c", "m", "i", "-o", "--json"], valueFlags)).toBe(false);
  });
});

describe("CLI argument validation and exit codes", () => {
  test("--help and --version exit 0", () => {
    const help = runCli(["--help"]);
    expect(help.exitCode).toBe(0);
    expect(help.stdout).toContain("Usage: teams");

    const ver = runCli(["--version"]);
    expect(ver.exitCode).toBe(0);
    expect(ver.stdout.trim()).toMatch(/^\d+\.\d+\.\d+/);
  });

  test.each([
    ["recent --kind invalid", ["recent", "--kind", "invalid"]],
    ["recent --limit abc", ["recent", "--limit", "abc"]],
    ["recent --limit 10abc", ["recent", "--limit", "10abc"]],
    ["recent --limit 201", ["recent", "--limit", "201"]],
    ["chats --limit 0", ["chats", "--limit", "0"]],
    ["read --limit -1", ["read", "19:abc@thread.v2", "--limit", "-1"]],
    ["meetings --days 0", ["meetings", "--days", "0"]],
    ["meetings --days 63", ["meetings", "--days", "63"]],
    ["watch --timeout invalid", ["watch", "--timeout", "invalid"]],
    ["watch --timeout 0", ["watch", "--timeout", "0"]],
    ["search --offset -1", ["search", "hello", "--offset", "-1"]],
    ["search --scope bogus", ["search", "hello", "--scope", "bogus"]],
    ["auth login --timeout 5", ["auth", "login", "--timeout", "5"]],
  ])("rejects invalid CLI argument: %s", (_label, args) => {
    const res = runCli(args);
    expect(res.exitCode).not.toBe(0);
    expect(res.stdout).toBe("");
    expect(res.stderr).toContain("error:");
  });

  test.each([
    ["invalid option value", ["recent", "--limit", "abc", "--json"]],
    ["invalid kind", ["recent", "--kind", "invalid", "--json"]],
    ["invalid watch timeout", ["watch", "--timeout", "invalid", "--json"]],
    ["unknown option", ["chats", "--bogus-flag", "--json"]],
    ["missing required argument", ["read", "--json"]],
    ["missing message ID on edit", ["edit", "19:abc@thread.v2", "--json"]],
    ["bare invocation with --json", ["--json"]],
  ])("emits structured JSON error on stderr for %s", (_label, args) => {
    const res = runCli(args);
    expect(res.exitCode).not.toBe(0);
    expect(res.stdout).toBe("");
    const parsed = JSON.parse(res.stderr.trim()) as { error: string; message: string };
    expect(parsed.error).toBe("invalid_arguments");
    expect(typeof parsed.message).toBe("string");
    expect(parsed.message.length).toBeGreaterThan(0);
  });

  test("does not emit JSON error when --json is passed after -- as positional text", () => {
    const res = runCli(["read", "--before", "not-a-number", "--", "--json"]);
    expect(res.exitCode).not.toBe(0);
    expect(res.stderr).toContain("error:");
    expect(() => JSON.parse(res.stderr.trim())).toThrow();
  });

  test("auth logout refuses conflicting flags and refuses to purge unmanaged --profile", () => {
    const conflict = runCli(["auth", "logout", "--keep-profile", "--purge-profile"]);
    expect(conflict.exitCode).not.toBe(0);
    expect(conflict.stderr).toContain("Cannot pass both");

    const dir = mkdtempSync(join(tmpdir(), "teams-cli-foreign-profile-"));
    const sentinel = join(dir, "Preferences");
    writeFileSync(sentinel, "keep-me", "utf8");
    try {
      const res = runCli(["--profile", dir, "auth", "logout"]);
      expect(res.exitCode).not.toBe(0);
      expect(res.stderr).toContain("not created by teams-cli");
      expect(existsSync(sentinel)).toBe(true);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
