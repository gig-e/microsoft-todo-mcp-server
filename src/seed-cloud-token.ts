#!/usr/bin/env node

// One-time local step to move an already-signed-in token cache into the cloud deployment.
// Deliberately has no Azure SDK dependency: it's a pure crypto transform (decrypt the local
// cache, re-encrypt with the server's key); uploading the result to Key Vault happens via a
// plain `az keyvault secret set` command, not from here.
import "./load-env.js"

import { existsSync, readFileSync, writeFileSync } from "node:fs"

import machineIdModule from "node-machine-id"

import { decryptWithAnyKey, encrypt } from "./crypto-store.js"
import { getCacheFilePath } from "./msal-client.js"

const { machineIdSync } = machineIdModule

const OUTPUT_FILE = ".cloud-token-cache.bin"

function main() {
  const serverKey = process.env.MSTODO_ENCRYPTION_KEY
  if (!serverKey) {
    console.error("MSTODO_ENCRYPTION_KEY is required. It's the key the cloud deployment will decrypt with.")
    process.exit(1)
  }

  const localCachePath = getCacheFilePath()
  if (!existsSync(localCachePath)) {
    console.error(`No local token cache found at ${localCachePath}. Run 'pnpm run auth' first.`)
    process.exit(1)
  }

  // The local server encrypts with MSTODO_ENCRYPTION_KEY when it's set (resolveKeyMaterial in
  // crypto-store.ts) and with the machine id otherwise. Which one was in effect when the cache
  // was written isn't recorded, so try both rather than assuming the machine id.
  const plaintext = decryptWithAnyKey(readFileSync(localCachePath), [machineIdSync(), serverKey])
  if (plaintext === null) {
    console.error(
      `Could not decrypt ${localCachePath} with this machine's key or MSTODO_ENCRYPTION_KEY. ` +
        "Run 'pnpm run auth' to sign in again, then retry.",
    )
    process.exit(1)
  }

  // Base64 text, not raw bytes: Key Vault secrets are UTF-8 strings, and KeyVaultTokenStore
  // (src/token-store.ts) expects to base64-decode what it reads back.
  const ciphertext = encrypt(plaintext, serverKey).toString("base64")
  writeFileSync(OUTPUT_FILE, ciphertext, "utf8")

  console.error(`Wrote ${OUTPUT_FILE}. Upload it with:`)
  console.error(`  az keyvault secret set --vault-name <vault> --name <secret-name> --file ${OUTPUT_FILE}`)
}

main()
