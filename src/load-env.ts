// src/load-env.ts
//
// MCP clients (Claude Desktop, Cursor, MCP Inspector, etc.) spawn this server with an
// arbitrary working directory — dotenv's default `.env` lookup (relative to
// process.cwd()) can't be relied on. Resolve `.env` against locations we actually know
// instead, so CLIENT_ID/TENANT_ID load regardless of who launched us.
import dotenv from "dotenv"
import { readFileSync } from "fs"
import { dirname, join } from "path"
import { fileURLToPath } from "url"

import { getConfigDirPath } from "./msal-client.js"

/** The installed package root — one level up from the built file's own directory. */
export const packageRoot = join(dirname(fileURLToPath(import.meta.url)), "..")

/** `.env` beside the source, i.e. the repo root in a git checkout. */
export const packageEnvPath = join(packageRoot, ".env")

/**
 * `.env` in the per-user config directory that already holds the token cache. This is the
 * durable home for a global install, where the package root lives under npm's global
 * node_modules and is wiped on every upgrade.
 */
export const userEnvPath = join(getConfigDirPath(), ".env")

/** This package's version from its package.json, or "unknown" if it can't be read. */
export function packageVersion(root = packageRoot): string {
  try {
    const { version } = JSON.parse(readFileSync(join(root, "package.json"), "utf8")) as { version?: unknown }
    return typeof version === "string" ? version : "unknown"
  } catch {
    return "unknown"
  }
}

// Package root wins: dotenv never overwrites an already-set variable, and a checkout's
// own .env should beat a stale user-level one. Real environment variables (e.g. the MCP
// config's `env` block) still take precedence over both.
// quiet: dotenv 17+ announces every load ("injected env (n) from ...") unless told not to.
// It goes to stderr, so it can't corrupt the stdio protocol, but it's noise in the logs.
dotenv.config({ path: packageEnvPath, quiet: true })
dotenv.config({ path: userEnvPath, quiet: true })
