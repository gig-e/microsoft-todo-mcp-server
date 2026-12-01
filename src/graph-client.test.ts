import { afterEach, beforeEach, describe, expect, it, vi } from "vitest"

import { createGraphClient, GraphRequestError, MAX_PAGES, MS_GRAPH_BASE, redactUrl } from "./graph-client.js"

type Call = { url: string; method: string; token: string; body?: string }

/** A fake fetch that answers each call from `respond` and records what was sent. */
function fakeFetch(respond: (call: Call, index: number) => Response) {
  const calls: Call[] = []
  const fetch = vi.fn(async (input: string | URL | Request, init?: RequestInit) => {
    const headers = (init?.headers ?? {}) as Record<string, string>
    const call: Call = {
      url: String(input),
      method: init?.method ?? "GET",
      token: headers.Authorization?.replace(/^Bearer /, "") ?? "",
      body: typeof init?.body === "string" ? init.body : undefined,
    }
    calls.push(call)
    return respond(call, calls.length - 1)
  })
  return { fetch: fetch as unknown as typeof globalThis.fetch, calls }
}

const json = (data: unknown, status = 200, headers: Record<string, string> = {}) =>
  new Response(JSON.stringify(data), { status, headers: { "Content-Type": "application/json", ...headers } })

const page = (ids: string[], next?: string) => json({ value: ids.map((id) => ({ id })), "@odata.nextLink": next })

const noRenewal = async () => null

beforeEach(() => {
  vi.spyOn(console, "error").mockImplementation(() => {})
})

afterEach(() => {
  vi.restoreAllMocks()
})

describe("requestAll", () => {
  it("follows @odata.nextLink to the end of the collection", async () => {
    const { fetch, calls } = fakeFetch((_call, i) =>
      i === 0
        ? page(["a", "b"], `${MS_GRAPH_BASE}/next?page=2`)
        : i === 1
          ? page(["c"], `${MS_GRAPH_BASE}/next?page=3`)
          : page(["d"]),
    )
    const graph = createGraphClient({ fetch, renewToken: noRenewal })

    const result = await graph.requestAll<{ id: string }>(`${MS_GRAPH_BASE}/me/todo/lists/L/tasks`, "t")

    expect(result.value.map((item) => item.id)).toEqual(["a", "b", "c", "d"])
    expect(calls.map((call) => call.url)).toEqual([
      `${MS_GRAPH_BASE}/me/todo/lists/L/tasks`,
      `${MS_GRAPH_BASE}/next?page=2`,
      `${MS_GRAPH_BASE}/next?page=3`,
    ])
  })

  it("stops once `limit` items are collected", async () => {
    const { fetch, calls } = fakeFetch(() => page(["a", "b", "c"], `${MS_GRAPH_BASE}/next`))
    const graph = createGraphClient({ fetch, renewToken: noRenewal })

    const result = await graph.requestAll<{ id: string }>(`${MS_GRAPH_BASE}/x`, "t", 5)

    expect(result.value.map((item) => item.id)).toEqual(["a", "b", "c", "a", "b"])
    expect(calls).toHaveLength(2)
  })

  it("keeps @odata.count from the first page", async () => {
    const { fetch } = fakeFetch((_call, i) =>
      i === 0
        ? json({ value: [{ id: "a" }], "@odata.count": 2, "@odata.nextLink": `${MS_GRAPH_BASE}/n` })
        : page(["b"]),
    )
    const graph = createGraphClient({ fetch, renewToken: noRenewal })

    const result = await graph.requestAll(`${MS_GRAPH_BASE}/x`, "t")

    expect(result.count).toBe(2)
    expect(result.value).toHaveLength(2)
  })

  it("fails the whole call when a later page fails, rather than returning a truncated list", async () => {
    const { fetch } = fakeFetch((_call, i) =>
      i === 0 ? page(["a"], `${MS_GRAPH_BASE}/n`) : new Response("boom", { status: 500 }),
    )
    const graph = createGraphClient({ fetch, renewToken: noRenewal })

    await expect(graph.requestAll(`${MS_GRAPH_BASE}/x`, "t")).rejects.toMatchObject({ status: 500 })
  })

  it(`fails after ${MAX_PAGES} pages instead of looping or truncating silently`, async () => {
    const { fetch, calls } = fakeFetch(() => page(["a"], `${MS_GRAPH_BASE}/n`))
    const graph = createGraphClient({ fetch, renewToken: noRenewal })

    await expect(graph.requestAll(`${MS_GRAPH_BASE}/x`, "t")).rejects.toThrow(/Stopped after 100 pages/)
    expect(calls).toHaveLength(MAX_PAGES)
  })

  it("keeps using a renewed token for later pages", async () => {
    const renewToken = vi.fn(async () => "fresh")
    const { fetch, calls } = fakeFetch((call, i) => {
      if (call.token === "stale") return new Response("", { status: 401 })
      return i === 1 ? page(["a"], `${MS_GRAPH_BASE}/n`) : page(["b"])
    })
    const graph = createGraphClient({ fetch, renewToken })

    const result = await graph.requestAll<{ id: string }>(`${MS_GRAPH_BASE}/x`, "stale")

    expect(result.value.map((item) => item.id)).toEqual(["a", "b"])
    expect(renewToken).toHaveBeenCalledTimes(1)
    expect(calls.map((call) => call.token)).toEqual(["stale", "fresh", "fresh"])
  })
})

describe("request", () => {
  it("on 401, asks for a new token for the rejected one and retries once with it", async () => {
    const renewToken = vi.fn(async () => "fresh")
    const { fetch, calls } = fakeFetch((call) =>
      call.token === "stale" ? new Response("", { status: 401 }) : json({ ok: true }),
    )
    const graph = createGraphClient({ fetch, renewToken })

    await expect(graph.request(`${MS_GRAPH_BASE}/me`, "stale")).resolves.toEqual({ ok: true })
    expect(renewToken).toHaveBeenCalledWith("stale")
    expect(calls.map((call) => call.token)).toEqual(["stale", "fresh"])
  })

  it("lets the 401 stand when renewal returns nothing or the same token", async () => {
    for (const renewed of [null, "stale"]) {
      const { fetch, calls } = fakeFetch(() => new Response("expired", { status: 401 }))
      const graph = createGraphClient({ fetch, renewToken: async () => renewed })

      await expect(graph.request(`${MS_GRAPH_BASE}/me`, "stale")).rejects.toMatchObject({ status: 401 })
      expect(calls).toHaveLength(1)
    }
  })

  it("treats an empty 204 (DELETE) as success, not a parse failure", async () => {
    const { fetch } = fakeFetch(() => new Response(null, { status: 204 }))
    const graph = createGraphClient({ fetch, renewToken: noRenewal })

    await expect(graph.request(`${MS_GRAPH_BASE}/me/todo/lists/L`, "t", "DELETE")).resolves.toBeUndefined()
  })

  it("throws a GraphRequestError carrying Graph's status and reason", async () => {
    const { fetch } = fakeFetch(() => new Response('{"error":{"code":"ErrorItemNotFound"}}', { status: 404 }))
    const graph = createGraphClient({ fetch, renewToken: noRenewal })

    const error = await graph.request(`${MS_GRAPH_BASE}/x`, "t", "DELETE").catch((e: unknown) => e)

    expect(error).toBeInstanceOf(GraphRequestError)
    expect(error).toMatchObject({ status: 404 })
    expect((error as Error).message).toContain("ErrorItemNotFound")
  })

  it("names MailboxNotEnabledForRESTAPI when Graph reports it", async () => {
    const { fetch } = fakeFetch(() => new Response('{"error":{"code":"MailboxNotEnabledForRESTAPI"}}', { status: 401 }))
    const graph = createGraphClient({ fetch, renewToken: noRenewal })

    await expect(graph.request(`${MS_GRAPH_BASE}/x`, "t")).rejects.toThrow(/MailboxNotEnabledForRESTAPI/)
  })

  it("retries a throttled request after Retry-After", async () => {
    const sleep = vi.fn(async () => {})
    const { fetch, calls } = fakeFetch((_call, i) =>
      i === 0 ? new Response("", { status: 429, headers: { "Retry-After": "2" } }) : json({ ok: true }),
    )
    const graph = createGraphClient({ fetch, renewToken: noRenewal, sleep })

    await expect(graph.request(`${MS_GRAPH_BASE}/x`, "t")).resolves.toEqual({ ok: true })
    expect(sleep).toHaveBeenCalledWith(2000)
    expect(calls).toHaveLength(2)
  })

  it("sends a JSON body only with POST and PATCH", async () => {
    const { fetch, calls } = fakeFetch(() => json({}))
    const graph = createGraphClient({ fetch, renewToken: noRenewal })

    await graph.request(`${MS_GRAPH_BASE}/x`, "t", "POST", { title: "a" })
    await graph.request(`${MS_GRAPH_BASE}/x`, "t", "GET", { title: "a" })

    expect(calls[0].body).toBe('{"title":"a"}')
    expect(calls[1].body).toBeUndefined()
  })
})

describe("redactUrl", () => {
  it("drops the query, which can hold a caller's $filter text", () => {
    expect(redactUrl(`${MS_GRAPH_BASE}/me/todo/lists/L/tasks?$filter=title eq 'secret'`)).toBe(
      `${MS_GRAPH_BASE}/me/todo/lists/L/tasks`,
    )
  })
})
