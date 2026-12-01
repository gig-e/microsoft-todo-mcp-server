import { existsSync, mkdtempSync, rmSync, writeFileSync } from "fs"
import { tmpdir } from "os"
import { join } from "path"
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest"

import { writeEncryptedFile } from "./crypto-store.js"
import { packageVersion } from "./load-env.js"
import { getCacheFilePath, homeOr } from "./msal-client.js"
import { TokenManager } from "./token-manager.js"

let scratch: string
const savedEnv = { ...process.env }

beforeEach(() => {
  scratch = mkdtempSync(join(tmpdir(), "mstodo-startup-"))
  vi.spyOn(console, "error").mockImplementation(() => {})
})

afterEach(() => {
  process.env = { ...savedEnv }
  rmSync(scratch, { recursive: true, force: true })
  vi.restoreAllMocks()
})

describe("homeOr", () => {
  it("falls back when there is no home directory instead of throwing", () => {
    const noHome = () => {
      throw new Error("ENOENT: no such file or directory, uv_os_homedir")
    }
    expect(homeOr(noHome, "/fallback")).toBe("/fallback")
  })

  it("uses the home directory when there is one", () => {
    expect(homeOr(() => "/home/me", "/fallback")).toBe("/home/me")
  })
})

describe("token cache location", () => {
  it("resolving the path does not create its folder", () => {
    const folder = join(scratch, "not-yet")
    process.env.MSTODO_TOKEN_FILE = join(folder, "token-cache.bin")

    expect(getCacheFilePath()).toBe(join(folder, "token-cache.bin"))
    expect(existsSync(folder)).toBe(false)
  })

  it("the folder is made when the cache is first written", () => {
    const file = join(scratch, "a", "b", "token-cache.bin")

    writeEncryptedFile(file, "{}", "key material")

    expect(existsSync(file)).toBe(true)
  })
})

describe("TokenManager without CLIENT_ID", () => {
  it("can be constructed, and reports the problem instead of throwing", async () => {
    delete process.env.CLIENT_ID

    const manager = new TokenManager()

    expect(manager.configurationProblem()).toMatch(/CLIENT_ID is not set/)
    await expect(manager.getTokens()).resolves.toBeNull()
    await expect(manager.renewRejectedToken("rejected")).resolves.toBeNull()
  })

  it("reports no problem once CLIENT_ID is set", () => {
    process.env.CLIENT_ID = "00000000-0000-0000-0000-000000000000"

    expect(new TokenManager().configurationProblem()).toBeUndefined()
  })
})

describe("packageVersion", () => {
  it("reads the version from package.json", () => {
    writeFileSync(join(scratch, "package.json"), JSON.stringify({ version: "9.8.7" }))
    expect(packageVersion(scratch)).toBe("9.8.7")
  })

  it("says unknown when package.json is missing", () => {
    expect(packageVersion(join(scratch, "missing"))).toBe("unknown")
  })
})
