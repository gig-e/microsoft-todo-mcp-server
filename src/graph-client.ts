// src/graph-client.ts
//
// Microsoft Graph requests for the To Do tools. Kept apart from todo-index.ts, which
// registers tools and reads tokens as it loads, so the request logic can be tested with a
// fake fetch.

export const MS_GRAPH_BASE = "https://graph.microsoft.com/v1.0"
const USER_AGENT = "microsoft-todo-mcp-server/1.0"

/** A paged collection that hasn't ended after this many pages fails instead of truncating. */
export const MAX_PAGES = 100

// Graph throttles bursts with 429 and sheds load with 503, asking callers to honour
// Retry-After. Querying every list at once (search-tasks, get-agenda) hits this routinely,
// and an unretried throttle looks like an empty list rather than an error.
const MAX_THROTTLE_RETRIES = 3
const MAX_RETRY_DELAY_MS = 10_000

const MAILBOX_NOT_ENABLED_BANNER = `
=================================================================
ERROR: MailboxNotEnabledForRESTAPI

The Microsoft To Do API is not available for personal Microsoft accounts
(outlook.com, hotmail.com, live.com, etc.) through the Graph API.

This is a limitation of the Microsoft Graph API, not an authentication issue.
Microsoft only allows To Do API access for Microsoft 365 business accounts.

You can still use Microsoft To Do through the web interface or mobile apps,
but API access is restricted for personal accounts.
=================================================================
`

/** A Graph request that failed. `message` is what a tool can show the caller. */
export class GraphRequestError extends Error {
  constructor(
    message: string,
    readonly status?: number,
    readonly body?: string,
  ) {
    super(message)
    this.name = "GraphRequestError"
  }
}

/** One page of a Graph collection. */
export interface CollectionPage<T> {
  value?: T[]
  "@odata.nextLink"?: string
  "@odata.count"?: number
}

/** Every item of a collection, plus `@odata.count` from the first page when Graph sent one. */
export interface Collection<T> {
  value: T[]
  count?: number
}

export interface GraphClientDeps {
  /**
   * A new token to replace `rejected`, which Graph just answered with 401, or null if
   * there is none. A 401 proves the token is dead whatever its recorded expiry says, so
   * this must not hand back a cached copy of the same token.
   */
  renewToken: (rejected: string) => Promise<string | null>
  fetch?: typeof fetch
  sleep?: (ms: number) => Promise<void>
}

/** The URL without its query, which can hold a caller's $filter text. */
export function redactUrl(url: string): string {
  return url.split("?")[0]
}

function isThrottled(status: number): boolean {
  return status === 429 || status === 503
}

function retryDelayMs(response: Response, attempt: number): number {
  const retryAfter = Number(response.headers.get("Retry-After"))
  // Fall back to exponential backoff when the header is absent or non-numeric (it may
  // also be an HTTP date, which we don't try to parse).
  const suggested = Number.isFinite(retryAfter) && retryAfter > 0 ? retryAfter * 1000 : 2 ** attempt * 500
  return Math.min(suggested, MAX_RETRY_DELAY_MS)
}

/** The reason a request failed, as a tool shows it to the caller. */
export function describeGraphError(error: unknown): string {
  return error instanceof Error ? error.message : String(error)
}

export function createGraphClient(deps: GraphClientDeps) {
  const doFetch = deps.fetch ?? fetch
  const sleep = deps.sleep ?? ((ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms)))

  // One request. Returns the token it finally succeeded with, so a caller paging through
  // a collection keeps using a renewed token instead of renewing again on every page.
  async function send<T>(
    url: string,
    token: string,
    method: string,
    body?: unknown,
  ): Promise<{ data: T; token: string }> {
    let currentToken = token
    const attempt = (bearer: string) =>
      doFetch(url, {
        method,
        headers: {
          "User-Agent": USER_AGENT,
          Accept: "application/json",
          Authorization: `Bearer ${bearer}`,
          "Content-Type": "application/json",
        },
        ...(body !== undefined && (method === "POST" || method === "PATCH") ? { body: JSON.stringify(body) } : {}),
      })

    console.error(`Making request to: ${method} ${redactUrl(url)}`)
    let response = await attempt(currentToken)

    if (response.status === 401) {
      console.error("Got 401; asking for a new token and retrying once...")
      const renewed = await deps.renewToken(currentToken)
      if (renewed && renewed !== currentToken) {
        currentToken = renewed
        response = await attempt(currentToken)
      }
    }

    for (let retry = 0; isThrottled(response.status) && retry < MAX_THROTTLE_RETRIES; retry++) {
      const wait = retryDelayMs(response, retry)
      console.error(`Throttled with ${response.status}; retrying in ${wait}ms (attempt ${retry + 1})`)
      await sleep(wait)
      response = await attempt(currentToken)
    }

    const text = await response.text()

    if (!response.ok) {
      console.error(`Graph request failed: ${method} ${redactUrl(url)}: HTTP ${response.status}`)
      if (text.includes("MailboxNotEnabledForRESTAPI")) {
        console.error(MAILBOX_NOT_ENABLED_BANNER)
        throw new GraphRequestError(
          "Microsoft To Do API is not available for this account's mailbox (MailboxNotEnabledForRESTAPI).",
          response.status,
          text,
        )
      }
      throw new GraphRequestError(`HTTP error! status: ${response.status}, body: ${text}`, response.status, text)
    }

    // DELETE (and some PATCHes) answer 204 with no body: that is success, not a parse error.
    if (text.trim() === "") {
      return { data: undefined as T, token: currentToken }
    }

    try {
      const data = JSON.parse(text) as T
      // The size, not the content: the content is the user's tasks.
      console.error(`Response received: ${text.length} bytes`)
      return { data, token: currentToken }
    } catch {
      throw new GraphRequestError(`Graph returned a response that is not JSON (HTTP ${response.status})`)
    }
  }

  /** One Graph request. Throws GraphRequestError on failure; resolves undefined on 204. */
  async function request<T>(url: string, token: string, method = "GET", body?: unknown): Promise<T> {
    return (await send<T>(url, token, method, body)).data
  }

  /**
   * Every item of a paged collection. Graph pages on its own terms and signals more with
   * @odata.nextLink, even when $top asks for more than one page holds. Follows the links
   * to the end, or until `limit` items are collected. A failed page fails the whole call,
   * so a caller never gets a silently truncated list.
   */
  async function requestAll<T>(url: string, token: string, limit?: number): Promise<Collection<T>> {
    const items: T[] = []
    let count: number | undefined
    let next: string | undefined = url
    let currentToken = token

    for (let pages = 0; next; pages++) {
      if (pages >= MAX_PAGES) {
        throw new GraphRequestError(`Stopped after ${MAX_PAGES} pages without reaching the end of the collection`)
      }

      const result: { data: CollectionPage<T> | undefined; token: string } = await send<CollectionPage<T> | undefined>(
        next,
        currentToken,
        "GET",
      )
      currentToken = result.token
      const page = result.data

      if (pages === 0) count = page?.["@odata.count"]
      items.push(...(page?.value ?? []))

      if (limit !== undefined && items.length >= limit) {
        return { value: items.slice(0, limit), count }
      }

      next = page?.["@odata.nextLink"]
    }

    return { value: items, count }
  }

  return { request, requestAll }
}

export type GraphClient = ReturnType<typeof createGraphClient>
