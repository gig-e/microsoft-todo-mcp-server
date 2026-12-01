// src/token-manager.ts
import { PublicClientApplication } from "@azure/msal-node"

import { createPublicClientApplication, scopes } from "./msal-client.js"

interface TokenData {
  accessToken: string
  expiresAt: number
  /** The signed-in account's user name, when MSAL knows it. */
  username?: string
}

export class TokenManager {
  private client: PublicClientApplication | undefined

  // The MSAL client is built on first use, not when this module loads. Building it needs
  // CLIENT_ID, and a missing one used to throw during startup, so the server died before
  // the MCP handshake and auth-status never got the chance to say what was wrong.
  private get pca(): PublicClientApplication {
    this.client ??= createPublicClientApplication()
    return this.client
  }

  /** Why the server can't sign in at all, or undefined if it is configured. */
  configurationProblem(): string | undefined {
    return process.env.CLIENT_ID
      ? undefined
      : "CLIENT_ID is not set. Add it to the .env file (run 'pnpm run setup' or 'mstodo-setup'), then restart the MCP client."
  }

  // Acquires a token silently against MSAL's own encrypted cache. As a public client,
  // MSAL refreshes using its internally-cached refresh token — we never see or store
  // a raw refresh token ourselves.
  async getTokens(): Promise<TokenData | null> {
    const problem = this.configurationProblem()
    if (problem) {
      console.error(problem)
      return null
    }

    const accounts = await this.pca.getTokenCache().getAllAccounts()
    const account = accounts[0]

    if (!account) {
      return null
    }

    try {
      const result = await this.pca.acquireTokenSilent({ account, scopes })

      if (!result) {
        return null
      }

      return {
        accessToken: result.accessToken,
        expiresAt: result.expiresOn ? result.expiresOn.getTime() : Date.now() + 3600 * 1000,
        username: result.account?.username || account.username || undefined,
      }
    } catch (error) {
      console.error("Silent token acquisition failed:", error instanceof Error ? error.message : error)
      this.promptForReauth()
      return null
    }
  }

  private renewal: { rejected: string; result: Promise<string | null> } | undefined

  /**
   * A new access token after Graph rejected `rejected` with 401. getTokens() can't do this:
   * acquireTokenSilent hands back the cached access token until its recorded expiry, so it
   * would return the very token Graph just refused. forceRefresh skips the cache and spends
   * the refresh token. Concurrent calls for the same rejected token share one refresh.
   */
  async renewRejectedToken(rejected: string): Promise<string | null> {
    if (this.renewal?.rejected === rejected) return this.renewal.result

    const result = this.forceRefresh().finally(() => {
      if (this.renewal?.result === result) this.renewal = undefined
    })
    this.renewal = { rejected, result }
    return result
  }

  private async forceRefresh(): Promise<string | null> {
    if (this.configurationProblem()) return null

    const accounts = await this.pca.getTokenCache().getAllAccounts()
    const account = accounts[0]

    if (!account) {
      return null
    }

    try {
      const result = await this.pca.acquireTokenSilent({ account, scopes, forceRefresh: true })
      return result?.accessToken ?? null
    } catch (error) {
      console.error("Forced token refresh failed:", error instanceof Error ? error.message : error)
      this.promptForReauth()
      return null
    }
  }

  promptForReauth(): void {
    console.error(`
=================================================================
RE-AUTHENTICATION REQUIRED

Your Microsoft To Do session has expired or could not be refreshed silently.

To fix this:
1. Open a new terminal
2. Navigate to the microsoft-todo-mcp-server directory
3. Run: pnpm run auth
4. Complete the authentication in your browser
5. Restart Claude Desktop to use the new session
=================================================================
    `)
  }
}

export const tokenManager = new TokenManager()
