import { describe, expect, it } from "vitest"

import { decryptWithAnyKey, encrypt } from "./crypto-store.js"

describe("decryptWithAnyKey", () => {
  const plaintext = '{"AccessToken":{}}'

  it("decrypts with the first candidate when it is the right key", () => {
    expect(decryptWithAnyKey(encrypt(plaintext, "machine-id"), ["machine-id", "server-key"])).toBe(plaintext)
  })

  it("falls through to a later candidate, so a cache written with MSTODO_ENCRYPTION_KEY still seeds", () => {
    expect(decryptWithAnyKey(encrypt(plaintext, "server-key"), ["machine-id", "server-key"])).toBe(plaintext)
  })

  it("returns null when no candidate authenticates", () => {
    expect(decryptWithAnyKey(encrypt(plaintext, "other-key"), ["machine-id", "server-key"])).toBeNull()
  })

  it("returns null for no candidates", () => {
    expect(decryptWithAnyKey(encrypt(plaintext, "machine-id"), [])).toBeNull()
  })
})
