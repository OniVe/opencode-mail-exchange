import { describe, expect, test } from "bun:test"
import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import path from "node:path"
import {
  BodyType,
  ConflictResolutionMode,
  DeleteMode,
  EmailMessage,
  EwsServiceXmlWriter,
  ItemId,
  ItemSchema,
  ServiceError,
  ServiceResponseException,
  ServiceResult,
  WellKnownFolderName,
} from "ews-javascript-api"
import { SaxesParser } from "saxes"
import { EwsBackend, escapeXml, parseRecipient } from "../src/backend"
import type { MailConfig } from "../src/config"
import { createEwsService, toSummary } from "../src/ews"
import { openStore } from "../src/store"
import type { MessageSummary } from "../src/types"
import { type AccountCredentials, withAccount } from "../src/xhr-router"

const config = (): MailConfig => {
  const dataDir = mkdtempSync(path.join(tmpdir(), "mail-backend-"))
  return {
    id: "default",
    ewsUrl: "https://mail.example.com/EWS/Exchange.asmx",
    username: "CORP\\bot",
    password: "secret",
    selfAddress: "bot@example.com",
    storage: "full",
    dataDir,
    attachmentRoots: [dataDir],
    maxMessages: 100,
    retentionDays: 365,
    maxBodyBytes: 1000,
    syncIntervalMinutes: 5,
    allowSend: true,
    requestTimeoutMs: 30_000,
    codemode: false,
  }
}

const message = (id: string): MessageSummary => ({
  id,
  subject: "Subject",
  from: "alice@example.com",
  to: ["bot@example.com"],
  received: "2026-10-23T09:41:32Z",
  isRead: false,
  hasAttachments: false,
  preview: "preview",
})

describe("SOAP escaping and recipient validation", () => {
  test("escapes XML metacharacters and strips forbidden control characters", () => {
    expect(escapeXml("a&b.txt")).toBe("a&amp;b.txt")
    expect(escapeXml("<script>")).toBe("&lt;script&gt;")
    expect(escapeXml('say "hi"')).toBe("say &quot;hi&quot;")
    expect(escapeXml("a\u0000b\u0007c")).toBe("abc")
    expect(escapeXml("bad\uFFFFchar")).toBe("badchar")
    expect(escapeXml("\uFFFE")).toBe("")
    expect(escapeXml("\uD800")).toBe("")
  })

  test("parses plain and named recipients", () => {
    expect(parseRecipient("bot@example.com")).toEqual({ address: "bot@example.com" })
    expect(parseRecipient(" Probe <bot@example.com> ")).toEqual({ name: "Probe", address: "bot@example.com" })
    expect(parseRecipient("<bot@example.com>")).toEqual({ address: "bot@example.com" })
  })

  test("rejects recipients that could inject a second mailbox or SOAP markup", () => {
    for (const value of [
      "bot@example.com\r\nBcc: evil@example.com",
      "bot@example.com, evil@example.com",
      "Probe <bot@example.com>, evil@example.com",
      "bot@example.com><evil",
      "no-at-sign",
      " bot ",
    ]) {
      expect(() => parseRecipient(value)).toThrow()
    }
  })
})

describe("attachment limits", () => {
  const attachment = (name: string, contentBase64: string) => ({ name, contentBase64 })

  test("rejects more than 10 attachments before touching EWS", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg, openStore(cfg))
    const attachments = Array.from({ length: 11 }, (_, index) => attachment(`f${index}.txt`, "eA=="))
    await expect(backend.saveDraft({ to: ["bot@example.com"], subject: "s", body: "b", attachments })).rejects.toThrow(
      /Too many attachments: 11/,
    )
    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects an attachment over 40 MB decoded before touching EWS", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg, openStore(cfg))
    // 56 MB of base64 decodes to ~42 MB: over the EWS/IIS request limit.
    const oversized = attachment("big.bin", "A".repeat(56 * 1024 * 1024))
    await expect(
      backend.saveDraft({ to: ["bot@example.com"], subject: "s", body: "b", attachments: [oversized] }),
    ).rejects.toThrow(/Attachment too large: big\.bin/)
    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})

describe("attachment paths", () => {
  const captureSender = (cfg: MailConfig) => {
    const backend = new EwsBackend(cfg, openStore(cfg))
    const service = createEwsService(cfg)
    const sent: EmailMessage[] = []
    ;(service as unknown as { CreateItem: unknown }).CreateItem = async (...args: unknown[]) => {
      const item = args[0] as EmailMessage
      sent.push(item)
      // A real CreateItem response assigns ids to the item and its attachments, after which the
      // library's `Attachments.Save()` has nothing left to create. Without this, the test stub
      // would fall into the separate CreateAttachment path (the item has no id yet).
      const bag = (
        item as unknown as {
          PropertyBag: { loading: boolean; _setItem: (schema: unknown, value: unknown) => void }
        }
      ).PropertyBag
      bag.loading = true
      bag._setItem(ItemSchema.Id, new ItemId(`sent-${sent.length}=`))
      bag.loading = false
      for (const attachment of item.Attachments.GetEnumerator()) {
        ;(attachment as unknown as { Id?: string }).Id = `att-${sent.length}=`
      }
      return item
    }
    // `EmailMessage` with attachments saves a draft first and then sends it via `SendItem`.
    ;(service as unknown as { SendItem: unknown }).SendItem = async () => undefined
    ;(backend as unknown as { service: unknown }).service = service
    return { backend, sent, service }
  }

  const xmlOf = (service: ReturnType<typeof createEwsService>, message: EmailMessage): string => {
    const writer = new EwsServiceXmlWriter(service)
    ;(message as unknown as { WriteToXml: (target: EwsServiceXmlWriter) => void }).WriteToXml(writer)
    return writer.GetXML(true)
  }

  const attachmentsOf = (message: EmailMessage): Array<{ Name?: string; Base64Content?: string }> =>
    message.Attachments.GetEnumerator() as unknown as Array<{ Name?: string; Base64Content?: string }>

  const writeFile = (dir: string, name: string, content: string): string => {
    mkdirSync(dir, { recursive: true })
    const file = path.join(dir, name)
    writeFileSync(file, content)
    return file
  }

  test("attaches a local file inside dataDir and serializes its name and base64 content", async () => {
    const cfg = config()
    const content = "<html><body>Lesresurs</body></html>"
    const file = writeFile(path.join(cfg.dataDir, "attachments"), "Lesresurs_Architecture.html", content)
    const { backend, sent, service } = captureSender(cfg)

    await backend.send({
      to: ["bot@example.com"],
      subject: "Architecture",
      body: "See attached",
      attachmentPaths: [file],
    })

    expect(sent).toHaveLength(1)
    const attachments = attachmentsOf(sent[0] as EmailMessage)
    expect(attachments).toHaveLength(1)
    expect(attachments[0]?.Name).toBe("Lesresurs_Architecture.html")
    expect(attachments[0]?.Base64Content).toBe(Buffer.from(content).toString("base64"))
    const xml = xmlOf(service, sent[0] as EmailMessage)
    expect(xml).toContain("<t:Name>Lesresurs_Architecture.html</t:Name>")
    expect(xml).toContain(`<t:Content>${Buffer.from(content).toString("base64")}</t:Content>`)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("merges attachmentPaths with base64 attachments; draft gets both", async () => {
    const cfg = config()
    const file = writeFile(path.join(cfg.dataDir, "attachments"), "local.txt", "local")
    const { backend, sent } = captureSender(cfg)

    await backend.saveDraft({
      to: ["bot@example.com"],
      subject: "s",
      body: "b",
      attachments: [{ name: "inline.txt", contentBase64: Buffer.from("inline").toString("base64") }],
      attachmentPaths: [file],
    })

    expect(sent).toHaveLength(1)
    const attachments = attachmentsOf(sent[0] as EmailMessage)
    expect(attachments.map((entry) => entry.Name)).toEqual(["inline.txt", "local.txt"])
    expect(attachments[1]?.Base64Content).toBe(Buffer.from("local").toString("base64"))

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects more than 10 combined attachments before touching EWS", async () => {
    const cfg = config()
    const file = writeFile(path.join(cfg.dataDir, "attachments"), "one.txt", "one")
    const { backend, sent } = captureSender(cfg)
    const attachments = Array.from({ length: 10 }, (_, index) => ({
      name: `f${index}.txt`,
      contentBase64: "eA==",
    }))

    await expect(
      backend.saveDraft({
        to: ["bot@example.com"],
        subject: "s",
        body: "b",
        attachments,
        attachmentPaths: [file],
      }),
    ).rejects.toThrow(/Too many attachments: 11/)
    expect(sent).toHaveLength(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects a file outside attachmentRoots before touching EWS", async () => {
    const cfg = config()
    const outsideDir = mkdtempSync(path.join(tmpdir(), "mail-outside-"))
    const outside = writeFile(outsideDir, "secret.txt", "secret")
    const { backend, sent } = captureSender(cfg)

    await expect(
      backend.saveDraft({ to: ["bot@example.com"], subject: "s", body: "b", attachmentPaths: [outside] }),
    ).rejects.toThrow(/attachment path is outside allowed roots/)
    expect(sent).toHaveLength(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
    rmSync(outsideDir, { recursive: true, force: true })
  })

  test("rejects a directory and a missing path", async () => {
    const cfg = config()
    const dir = path.join(cfg.dataDir, "attachments")
    mkdirSync(dir, { recursive: true })
    const { backend, sent } = captureSender(cfg)

    await expect(
      backend.saveDraft({ to: ["bot@example.com"], subject: "s", body: "b", attachmentPaths: [dir] }),
    ).rejects.toThrow(/attachment is not a file/)
    await expect(
      backend.saveDraft({
        to: ["bot@example.com"],
        subject: "s",
        body: "b",
        attachmentPaths: [path.join(dir, "missing.txt")],
      }),
    ).rejects.toThrow(/attachment not found/)
    expect(sent).toHaveLength(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("a custom attachmentRoots list accepts a file outside dataDir", async () => {
    const custom = mkdtempSync(path.join(tmpdir(), "mail-attach-root-"))
    const cfg: MailConfig = { ...config(), attachmentRoots: [custom] }
    const file = writeFile(custom, "report.txt", "report")
    const { backend, sent } = captureSender(cfg)

    await backend.send({ to: ["bot@example.com"], subject: "s", body: "b", attachmentPaths: [file] })
    expect(attachmentsOf(sent[0] as EmailMessage).map((entry) => entry.Name)).toEqual(["report.txt"])

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
    rmSync(custom, { recursive: true, force: true })
  })

  test("rejects a symlink that escapes its root (after realpath)", async () => {
    const cfg = config()
    const outsideDir = mkdtempSync(path.join(tmpdir(), "mail-link-target-"))
    writeFile(outsideDir, "secret.txt", "secret")
    const link = path.join(cfg.dataDir, "escape")
    try {
      // A junction usually works on Windows without the symlink privilege.
      symlinkSync(outsideDir, link, process.platform === "win32" ? "junction" : "dir")
    } catch {
      // The runtime/user cannot create links: the realpath escape check is still covered by the
      // outside-root test above.
      rmSync(cfg.dataDir, { recursive: true, force: true })
      rmSync(outsideDir, { recursive: true, force: true })
      return
    }
    const { backend, sent } = captureSender(cfg)

    await expect(
      backend.saveDraft({
        to: ["bot@example.com"],
        subject: "s",
        body: "b",
        attachmentPaths: [path.join(link, "secret.txt")],
      }),
    ).rejects.toThrow(/attachment path is outside allowed roots/)
    expect(sent).toHaveLength(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
    rmSync(outsideDir, { recursive: true, force: true })
  })
})

describe("message size and attachments", () => {
  test("maps ItemSize and attachment count from a live page", async () => {
    const cfg: MailConfig = { ...config(), storage: "off" }
    const backend = new EwsBackend(cfg)
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => ({
        Items: [
          {
            Id: { UniqueId: "1" },
            Subject: "With files",
            From: { Address: "alice@example.com" },
            ToRecipients: { GetEnumerator: () => [{ Address: "bot@example.com" }] },
            DateTimeReceived: { ToISOString: () => "2026-10-23T09:41:32Z" },
            IsRead: false,
            HasAttachments: true,
            Size: 1234,
            Attachments: { Count: 2 },
            Preview: "preview",
          },
        ],
      }),
      LoadPropertiesForItems: async () => ({ Responses: [{ Result: ServiceResult.Success }] }),
    }

    const [summary] = await backend.listMessages({ folder: "inbox", limit: 10 })
    expect(summary?.size).toBe(1234)
    expect(summary?.attachmentCount).toBe(2)
    expect(summary?.hasAttachments).toBe(true)

    backend.close()
  })

  test("drops a page row whose batch property load failed", async () => {
    const cfg: MailConfig = { ...config(), storage: "off" }
    const backend = new EwsBackend(cfg)
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => ({ Items: [{ Id: { UniqueId: "gone" } }] }),
      // LoadPropertiesForItems uses ReturnErrors: the deleted item stays a stub.
      LoadPropertiesForItems: async () => ({ Responses: [{ Result: ServiceResult.Error }] }),
    }

    expect(await backend.listMessages({ folder: "inbox", limit: 10 })).toEqual([])
    backend.close()
  })

  test("drops Warning rows that were not processed", async () => {
    const cfg: MailConfig = { ...config(), storage: "off" }
    const backend = new EwsBackend(cfg)
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => ({ Items: [{ Id: { UniqueId: "warned" } }] }),
      LoadPropertiesForItems: async () => ({ Responses: [{ Result: ServiceResult.Warning }] }),
    }

    expect(await backend.listMessages({ folder: "inbox", limit: 10 })).toEqual([])
    backend.close()
  })

  test("toSummary tolerates an unloaded HasAttachments property", () => {
    const summary = toSummary(
      {
        Id: { UniqueId: "unloaded" },
        get HasAttachments(): boolean {
          throw new Error("MustLoadOrAssignPropertyBeforeAccess")
        },
      },
      undefined,
      true,
      true,
    )
    expect(summary.hasAttachments).toBe(false)
    expect(summary.attachmentCount).toBeUndefined()
  })

  test("omits a contradictory attachment count", async () => {
    const cfg: MailConfig = { ...config(), storage: "off" }
    const backend = new EwsBackend(cfg)
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => ({
        Items: [
          {
            Id: { UniqueId: "1" },
            Subject: "Broken metadata",
            DateTimeReceived: { ToISOString: () => "2026-10-23T09:41:32Z" },
            HasAttachments: true,
            Size: 100,
            // Attachments did not arrive but the collection auto-instantiates at 0.
            Attachments: { Count: 0 },
          },
        ],
      }),
      LoadPropertiesForItems: async () => ({ Responses: [{ Result: ServiceResult.Success }] }),
    }

    const [summary] = await backend.listMessages({ folder: "inbox", limit: 10 })
    expect(summary?.hasAttachments).toBe(true)
    expect(summary?.attachmentCount).toBeUndefined()
    expect(summary?.size).toBe(100)

    backend.close()
  })

  test("does not count attachments when the property was not requested", () => {
    const summary = toSummary(
      {
        Id: { UniqueId: "sync" },
        Subject: "Sync row",
        HasAttachments: true,
        Size: 512,
        Attachments: { Count: 2 },
      },
      "wk:inbox",
      false,
      false,
    )
    expect(summary.size).toBe(512)
    expect(summary.attachmentCount).toBeUndefined()
  })

  test("rejects a size outside the EWS Int32 range", () => {
    const summary = toSummary({ Id: { UniqueId: "huge" }, Size: 2_147_483_648 }, undefined, false, true)
    expect(summary.size).toBeUndefined()
  })

  test("rejects an attachment count outside Int32", () => {
    const summary = toSummary(
      { Id: { UniqueId: "many" }, HasAttachments: true, Attachments: { Count: 2_147_483_648 } },
      undefined,
      true,
      true,
    )
    expect(summary.attachmentCount).toBeUndefined()
  })

  test("truncates fractional size and ignores a count against HasAttachments=false", () => {
    const fractional = toSummary({ Id: { UniqueId: "fraction" }, Size: 12.9 }, undefined, true, true)
    expect(fractional.size).toBe(12)
    const contradictory = toSummary(
      { Id: { UniqueId: "contradiction" }, HasAttachments: false, Attachments: { Count: 2 } },
      undefined,
      true,
      true,
    )
    expect(contradictory.hasAttachments).toBe(false)
    expect(contradictory.attachmentCount).toBeUndefined()
  })

  test("keeps the page when Responses is shorter than Items", async () => {
    const cfg: MailConfig = { ...config(), storage: "off" }
    const backend = new EwsBackend(cfg)
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => ({
        Items: [
          { Id: { UniqueId: "1" }, Subject: "One", HasAttachments: true, Attachments: { Count: 2 } },
          { Id: { UniqueId: "2" }, Subject: "Two" },
        ],
      }),
      LoadPropertiesForItems: async () => ({ Responses: [] }),
    }

    const page = await backend.listMessages({ folder: "inbox", limit: 10 })
    expect(page.map((item) => item.id)).toEqual(["1", "2"])
    expect(page[0]?.attachmentCount).toBeUndefined()
    expect(page[0]?.recipientsKnown).toBe(false)
    backend.close()
  })

  test("mail_get keeps cached hasAttachments when the raw flag is unloaded", async () => {
    const cfg = config()
    const store = openStore(cfg)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [{ ...message("1"), hasAttachments: true, attachmentCount: 2 }])
    const backend = new EwsBackend(cfg, store)
    ;(backend as unknown as { service: unknown }).service = {
      BindToItem: async () => ({
        Id: { UniqueId: "1" },
        Subject: "Unloaded flag",
        From: { Address: "alice@example.com" },
        ToRecipients: { GetEnumerator: () => [{ Address: "to@example.com" }] },
        CcRecipients: { GetEnumerator: () => [] },
        DateTimeReceived: { ToISOString: () => "2026-10-23T09:41:32Z" },
        IsRead: false,
        Size: 5000,
        Attachments: { Count: 2 },
        Preview: "preview",
        Body: { Text: "body", BodyType: 0 },
      }),
    }

    const detail = await backend.getMessage({ id: "1" })
    expect(detail.hasAttachments).toBe(true)
    expect(detail.attachmentCount).toBe(2)
    const [cached] = store.listMessages({ folderId: "wk:inbox", limit: 10 })
    expect(cached?.hasAttachments).toBe(true)
    expect(cached?.attachmentCount).toBe(2)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("a metadata cache failure does not fail mail_get", async () => {
    const cfg = config()
    const store = openStore(cfg)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [message("1")])
    store.updateMetadata = () => {
      throw new Error("SQLITE_BUSY")
    }
    const backend = new EwsBackend(cfg, store)
    ;(backend as unknown as { service: unknown }).service = {
      BindToItem: async () => ({
        Id: { UniqueId: "1" },
        Subject: "Still readable",
        From: { Address: "alice@example.com" },
        ToRecipients: { GetEnumerator: () => [{ Address: "to@example.com" }] },
        CcRecipients: { GetEnumerator: () => [] },
        DateTimeReceived: { ToISOString: () => "2026-10-23T09:41:32Z" },
        IsRead: false,
        HasAttachments: true,
        Size: 4321,
        Attachments: { Count: 1 },
        Preview: "preview",
        Body: { Text: "body", BodyType: 0 },
      }),
    }

    const detail = await backend.getMessage({ id: "1" })
    expect(detail.subject).toBe("Still readable")
    expect(detail.size).toBe(4321)
    expect(detail.attachmentCount).toBe(1)
    expect(store.isMetadataChecked("1")).toBe(false)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("falls back to the envelope when the property load throws", async () => {
    const cfg: MailConfig = { ...config(), storage: "off" }
    const backend = new EwsBackend(cfg)
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => ({ Items: [{ Id: { UniqueId: "1" }, Subject: "One", HasAttachments: true, Size: 10 }] }),
      LoadPropertiesForItems: async () => {
        throw new Error("batch failed")
      },
    }

    const page = await backend.listMessages({ folder: "inbox", limit: 10 })
    expect(page.map((item) => item.id)).toEqual(["1"])
    expect(page[0]?.size).toBe(10)
    expect(page[0]?.attachmentCount).toBeUndefined()
    expect(page[0]?.recipientsKnown).toBe(false)
    backend.close()
  })

  test("infers attachments when only a positive count arrived", () => {
    const summary = toSummary({ Id: { UniqueId: "count-only" }, Attachments: { Count: 2 } }, undefined, true, true)
    expect(summary.hasAttachments).toBe(true)
    expect(summary.attachmentCount).toBe(2)
  })

  test("search fallback keeps recipients unknown and enriches lazily", async () => {
    const cfg = config()
    const store = openStore(cfg)
    if (!store) throw new Error("store expected")
    const backend = new EwsBackend(cfg, store)
    let binds = 0
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => ({ Items: [{ Id: { UniqueId: "1" }, Subject: "Search hit" }] }),
      LoadPropertiesForItems: async () => {
        throw new Error("batch failed")
      },
      BindToItems: async () => {
        binds++
        return {
          Responses: [
            {
              Result: ServiceResult.Success,
              Item: { Id: { UniqueId: "1" }, ToRecipients: { GetEnumerator: () => [{ Address: "lazy@example.com" }] } },
            },
          ],
        }
      },
    }

    const [hit] = await backend.searchMessages({ query: "x", limit: 5 })
    expect(hit?.recipientsKnown).toBe(true)
    expect(hit?.to).toEqual(["lazy@example.com"])
    expect(binds).toBe(1)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("persists size and attachment count from a bind", async () => {
    const cfg = config()
    const store = openStore(cfg)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [message("1")])
    const backend = new EwsBackend(cfg, store)
    ;(backend as unknown as { service: unknown }).service = {
      BindToItem: async () => ({
        Id: { UniqueId: "1" },
        Subject: "With file",
        From: { Address: "alice@example.com" },
        ToRecipients: { GetEnumerator: () => [{ Address: "to@example.com" }] },
        CcRecipients: { GetEnumerator: () => [] },
        DateTimeReceived: { ToISOString: () => "2026-10-23T09:41:32Z" },
        IsRead: false,
        HasAttachments: true,
        Size: 4321,
        Attachments: { Count: 1 },
        Preview: "preview",
        Body: { Text: "body", BodyType: 0 },
      }),
    }

    const detail = await backend.getMessage({ id: "1" })
    expect(detail.size).toBe(4321)
    expect(detail.attachmentCount).toBe(1)
    const second = await backend.getMessage({ id: "1" })
    expect(second.size).toBe(4321)
    expect(second.attachmentCount).toBe(1)

    const [cached] = store.listMessages({ folderId: "wk:inbox", limit: 10 })
    expect(cached?.size).toBe(4321)
    expect(cached?.attachmentCount).toBe(1)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})

describe("getMessage cache", () => {
  test("binds once, then returns identical to/cc/body from the cache", async () => {
    const cfg = config()
    const store = openStore(cfg)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [message("1")])

    let binds = 0
    const backend = new EwsBackend(cfg, store)
    // No pre-filled body: the first call must bind, the second must be served from SQLite.
    ;(backend as unknown as { service: unknown }).service = {
      BindToItem: async () => {
        binds++
        return {
          Id: { UniqueId: "1" },
          Subject: "Subject",
          From: { Address: "alice@example.com" },
          ToRecipients: { GetEnumerator: () => [{ Address: "to@example.com" }] },
          CcRecipients: { GetEnumerator: () => [{ Address: "cc1@example.com" }] },
          DateTimeReceived: { ToISOString: () => "2026-10-23T09:41:32Z" },
          IsRead: false,
          HasAttachments: false,
          Preview: "preview",
          Body: { Text: "cached body", BodyType: 0 },
        }
      },
    }

    const first = await backend.getMessage({ id: "1" })
    const second = await backend.getMessage({ id: "1" })

    expect(binds).toBe(1)
    expect(first.to).toEqual(["to@example.com"])
    expect(first.cc).toEqual(["cc1@example.com"])
    expect(second.to).toEqual(first.to)
    expect(second.cc).toEqual(first.cc)
    expect(second.body).toBe(first.body)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})

describe("calendar and contacts batch failures", () => {
  test("calendar returns the FindAppointments envelope when the load throws", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg)
    ;(backend as unknown as { service: unknown }).service = {
      FindAppointments: async () => ({
        Items: [
          {
            Id: { UniqueId: "e1" },
            Subject: "Envelope event",
            Start: { ToISOString: () => "2026-10-23T10:00:00Z" },
            End: { ToISOString: () => "2026-10-23T11:00:00Z" },
            Location: "Room",
            IsAllDayEvent: false,
            Organizer: { Address: "owner@example.com" },
          },
        ],
      }),
      LoadPropertiesForItems: async () => {
        throw new Error("batch failed")
      },
    }

    const events = await backend.listCalendar({ limit: 10 })
    expect(events.map((event) => event.id)).toEqual(["e1"])
    expect(events[0]?.subject).toBe("Envelope event")
    backend.close()
  })

  test("contacts drops per-item load errors", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg)
    const contact = (id: string, name: string) => ({
      Id: { UniqueId: id },
      DisplayName: name,
      CompanyName: "Example",
      EmailAddresses: { GetEnumerator: () => [{ Address: `${id}@example.com` }] },
    })
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => ({ Items: [contact("a", "Alice"), contact("b", "Bob")] }),
      LoadPropertiesForItems: async () => ({
        Responses: [{ Result: ServiceResult.Success }, { Result: ServiceResult.Error }],
      }),
    }

    const contacts = await backend.listContacts({ limit: 10 })
    expect(contacts.map((entry) => entry.id)).toEqual(["a"])
    backend.close()
  })
  test("contacts safe-read throwing properties", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg)
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => ({
        Items: [
          {
            Id: { UniqueId: "a" },
            get DisplayName(): string {
              throw new Error("unloaded")
            },
            CompanyName: "Example",
            EmailAddresses: { GetEnumerator: () => [] },
          },
        ],
      }),
      LoadPropertiesForItems: async () => ({ Responses: [{ Result: ServiceResult.Success }] }),
    }

    const contacts = await backend.listContacts({ limit: 10 })
    expect(contacts).toEqual([{ id: "a", displayName: "", company: "Example", email: "" }])
    backend.close()
  })

  test("calendar safe-read throwing properties", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg)
    ;(backend as unknown as { service: unknown }).service = {
      FindAppointments: async () => ({
        Items: [
          {
            Id: { UniqueId: "e1" },
            Subject: "Event",
            get Start(): unknown {
              throw new Error("unloaded")
            },
            End: { ToISOString: () => "2026-10-23T11:00:00Z" },
            Location: "Room",
            IsAllDayEvent: false,
            Organizer: { Address: "owner@example.com" },
          },
        ],
      }),
      LoadPropertiesForItems: async () => ({ Responses: [{ Result: ServiceResult.Success }] }),
    }

    const events = await backend.listCalendar({ limit: 10 })
    expect(events[0]?.start).toBe("")
    expect(events[0]?.subject).toBe("Event")
    backend.close()
  })
})

describe("search serialization", () => {
  test("an ampersand in the query reaches EWS escaped, not raw", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg, openStore(cfg))
    let captured: { searchFilters?: Array<{ Value?: string }> } | undefined
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async (_folder: unknown, filter: { searchFilters?: Array<{ Value?: string }> }) => {
        captured = filter
        return { Items: [] }
      },
      LoadPropertiesForItems: async () => {},
    }

    expect(await backend.searchMessages({ query: "R&D", limit: 5 })).toEqual([])
    const values = (captured?.searchFilters ?? []).map((filter) => filter.Value)
    expect(values).toEqual(["R&amp;D", "R&amp;D"])
    // No bare ampersand may reach the SOAP document: it would break the request.
    for (const value of values) expect(value).not.toMatch(/&(?!(?:amp|lt|gt|quot|apos);)/)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("trims leading and trailing whitespace before the EWS query", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg, openStore(cfg))
    let captured: { searchFilters?: Array<{ Value?: string }> } | undefined
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async (_folder: unknown, filter: { searchFilters?: Array<{ Value?: string }> }) => {
        captured = filter
        return { Items: [] }
      },
      LoadPropertiesForItems: async () => {},
    }

    expect(await backend.searchMessages({ query: "  R&D  ", limit: 5 })).toEqual([])
    const values = (captured?.searchFilters ?? []).map((filter) => filter.Value)
    expect(values).toEqual(["R&amp;D", "R&amp;D"])

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("does not call EWS when the query is empty after XML sanitization", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg, openStore(cfg))
    let findCalls = 0
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async () => {
        findCalls++
        return { Items: [] }
      },
      LoadPropertiesForItems: async () => {},
    }

    expect(await backend.searchMessages({ query: "\u0001\uFFFF", limit: 5 })).toEqual([])
    expect(await backend.searchMessages({ query: "   ", limit: 5 })).toEqual([])
    expect(await backend.searchMessages({ query: "2026-10-23T10:00:60", limit: 5 })).toEqual([])
    expect(await backend.searchMessages({ query: "2026-10-23 10:00:60", limit: 5 })).toEqual([])
    expect(await backend.searchMessages({ query: "2026-10-23 10:00::0,", limit: 5 })).toEqual([])
    expect(await backend.searchMessages({ query: "2026-10-23 10:00:0,Z", limit: 5 })).toEqual([])
    expect(await backend.searchMessages({ query: "2026-10-23 10:00:0+03:00Z", limit: 5 })).toEqual([])
    expect(findCalls).toBe(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})

describe("contacts scan budget", () => {
  test("a filtered scan reads at most 500 contacts (200 + 200 + 100)", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg, openStore(cfg))
    const pages: Array<{ offset: number; count: number }> = []
    const contact = (index: number) => ({
      Id: { UniqueId: `c${index}` },
      DisplayName: index >= 480 && index < 485 ? `Zebra ${index}` : `Person ${index}`,
      CompanyName: "Example",
      EmailAddresses: { GetEnumerator: () => [{ Address: `p${index}@example.com` }] },
    })
    const all = Array.from({ length: 500 }, (_, index) => contact(index))
    ;(backend as unknown as { service: unknown }).service = {
      FindItems: async (_folder: unknown, view: { pageSize: number; offset: number }) => {
        pages.push({ offset: view.offset, count: view.pageSize })
        return { Items: all.slice(view.offset, view.offset + view.pageSize) }
      },
      LoadPropertiesForItems: async () => {},
    }

    const found = await backend.listContacts({ query: "zebra", limit: 200 })
    expect(pages).toEqual([
      { offset: 0, count: 200 },
      { offset: 200, count: 200 },
      { offset: 400, count: 100 },
    ])
    expect(found).toHaveLength(5)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})

describe("threading headers", () => {
  const makeSender = (cfg: MailConfig) => {
    const backend = new EwsBackend(cfg, openStore(cfg))
    // A real ExchangeService is needed to build the message; only the wire call is stubbed.
    const service = createEwsService(cfg)
    const sent: EmailMessage[] = []
    ;(service as unknown as { CreateItem: unknown }).CreateItem = async (...args: unknown[]) => {
      sent.push(args[0] as EmailMessage)
      return args[0]
    }
    ;(backend as unknown as { service: unknown }).service = service
    return { backend, sent, service }
  }

  test("send writes In-Reply-To and a deduplicated References chain", async () => {
    const cfg = config()
    const { backend, sent, service } = makeSender(cfg)

    await backend.send({
      to: ["bot@example.com"],
      subject: "s",
      body: "b",
      inReplyTo: "parent@example.com",
      references: ["<root@example.com>"],
    })
    expect(sent).toHaveLength(1)
    // The library writes property values verbatim, so buildMessage pre-escapes the brackets.
    expect(sent[0]?.InReplyTo).toBe(escapeXml("<parent@example.com>"))
    expect(sent[0]?.References).toBe(escapeXml("<root@example.com> <parent@example.com>"))

    // Prove the SOAP text carries properly escaped (well-formed) Message-IDs.
    const writer = new EwsServiceXmlWriter(service)
    ;(sent[0] as unknown as { WriteToXml: (target: EwsServiceXmlWriter) => void }).WriteToXml(writer)
    const xml = writer.GetXML(true)
    expect(xml).toContain("<t:InReplyTo>&lt;parent@example.com&gt;</t:InReplyTo>")
    expect(xml).toContain("<t:References>&lt;root@example.com&gt; &lt;parent@example.com&gt;</t:References>")

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("saveDraft writes the same threading headers", async () => {
    const cfg = config()
    const { backend, sent } = makeSender(cfg)

    await backend.saveDraft({
      to: ["bot@example.com"],
      subject: "s",
      body: "b",
      inReplyTo: "<parent@example.com>",
      references: ["<root@example.com>"],
    })
    expect(sent).toHaveLength(1)
    expect(sent[0]?.InReplyTo).toBe(escapeXml("<parent@example.com>"))
    expect(sent[0]?.References).toBe(escapeXml("<root@example.com> <parent@example.com>"))

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("references without inReplyTo replies to the newest ancestor", async () => {
    const cfg = config()
    const { backend, sent } = makeSender(cfg)

    await backend.send({
      to: ["bot@example.com"],
      subject: "s",
      body: "b",
      references: ["<root@example.com>", "<parent@example.com>"],
    })
    expect(sent[0]?.InReplyTo).toBe(escapeXml("<parent@example.com>"))
    expect(sent[0]?.References).toBe(escapeXml("<root@example.com> <parent@example.com>"))

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("does not duplicate an inReplyTo already present in references", async () => {
    const cfg = config()
    const { backend, sent } = makeSender(cfg)

    await backend.send({
      to: ["bot@example.com"],
      subject: "s",
      body: "b",
      inReplyTo: "<parent@example.com>",
      references: ["<root@example.com>", "<parent@example.com>", "root@example.com"],
    })
    expect(sent[0]?.InReplyTo).toBe(escapeXml("<parent@example.com>"))
    expect(sent[0]?.References).toBe(escapeXml("<root@example.com> <parent@example.com>"))

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("replyToId binds the source, derives the chain and adds Re:", async () => {
    const cfg = config()
    const { backend, sent, service } = makeSender(cfg)
    const binds: unknown[] = []
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async (...args: unknown[]) => {
      binds.push(args[0])
      return {
        InternetMessageId: "<orig@example.com>",
        References: "<root@example.com>",
        InReplyTo: "<parent@example.com>",
      }
    }

    await backend.send({ to: ["bot@example.com"], subject: "Hello", body: "b", replyToId: "abc=" })
    expect(binds).toHaveLength(1)
    expect(sent[0]?.InReplyTo).toBe(escapeXml("<orig@example.com>"))
    expect(sent[0]?.References).toBe(escapeXml("<root@example.com> <parent@example.com> <orig@example.com>"))
    expect(sent[0]?.Subject).toBe("Re: Hello")

    // An existing Re: (any case) is not duplicated.
    await backend.send({ to: ["bot@example.com"], subject: "RE: Hello", body: "b", replyToId: "abc=" })
    expect(sent[1]?.Subject).toBe("RE: Hello")

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("keeps the newest 100 ids of a long thread read from EWS", async () => {
    const cfg = config()
    const { backend, sent, service } = makeSender(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => ({
      InternetMessageId: "<orig@example.com>",
      References: Array.from({ length: 150 }, (_, index) => `<r${index}@example.com>`).join(" "),
    })

    await backend.send({ to: ["bot@example.com"], subject: "Hello", body: "b", replyToId: "abc=" })
    const references = (sent[0]?.References ?? "").split(" ")
    expect(references).toHaveLength(100)
    expect(references[0]).toBe(escapeXml("<r51@example.com>"))
    expect(references.at(-1)).toBe(escapeXml("<orig@example.com>"))
    expect(sent[0]?.InReplyTo).toBe(escapeXml("<orig@example.com>"))

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects non-string threading fields instead of dropping them", async () => {
    const cfg = config()
    const { backend, service } = makeSender(cfg)
    let binds = 0
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => {
      binds++
      return { InternetMessageId: "<orig@example.com>" }
    }

    await expect(
      backend.send({ to: ["bot@example.com"], subject: "s", body: "b", replyToId: 123 as unknown as string }),
    ).rejects.toThrow(/replyToId must be a string/)
    await expect(
      backend.send({ to: ["bot@example.com"], subject: "s", body: "b", inReplyTo: 123 as unknown as string }),
    ).rejects.toThrow(/inReplyTo must be a string/)
    // With replyToId present, a non-string references entry must still be validated (not ignored).
    await expect(
      backend.send({
        to: ["bot@example.com"],
        subject: "s",
        body: "b",
        replyToId: "abc=",
        references: [123 as unknown as string],
      }),
    ).rejects.toThrow(/invalid Message-ID/)
    expect(binds).toBe(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects replyToId combined with explicit threading fields before binding", async () => {
    const cfg = config()
    const { backend, service } = makeSender(cfg)
    let binds = 0
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => {
      binds++
      return { InternetMessageId: "<orig@example.com>" }
    }

    await expect(
      backend.send({
        to: ["bot@example.com"],
        subject: "s",
        body: "b",
        replyToId: "abc=",
        inReplyTo: "<parent@example.com>",
      }),
    ).rejects.toThrow(/replyToId cannot be combined with inReplyTo\/references/)
    await expect(
      backend.send({
        to: ["bot@example.com"],
        subject: "s",
        body: "b",
        replyToId: "abc=",
        references: ["<root@example.com>"],
      }),
    ).rejects.toThrow(/replyToId cannot be combined with inReplyTo\/references/)
    expect(binds).toBe(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects an invalid replyToId before binding", async () => {
    const cfg = config()
    const { backend, service } = makeSender(cfg)
    let binds = 0
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => {
      binds++
      return { InternetMessageId: "<orig@example.com>" }
    }

    await expect(
      backend.send({ to: ["bot@example.com"], subject: "s", body: "b", replyToId: "bad id" }),
    ).rejects.toThrow(/invalid item id/)
    expect(binds).toBe(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects header injection and malformed Message-IDs", async () => {
    const cfg = config()
    const { backend } = makeSender(cfg)

    await expect(
      backend.send({
        to: ["bot@example.com"],
        subject: "s",
        body: "b",
        inReplyTo: "<parent@example.com>\r\nBcc: evil@example.com",
      }),
    ).rejects.toThrow(/control characters/)
    await expect(
      backend.send({ to: ["bot@example.com"], subject: "s", body: "b", inReplyTo: "not a message id" }),
    ).rejects.toThrow(/invalid Message-ID/)
    await expect(
      backend.send({ to: ["bot@example.com"], subject: "s", body: "b", references: ["<a<b>>"] }),
    ).rejects.toThrow(/invalid Message-ID/)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects more than 100 explicit references", async () => {
    const cfg = config()
    const { backend } = makeSender(cfg)
    const references = Array.from({ length: 101 }, (_, index) => `<r${index}@example.com>`)

    await expect(backend.send({ to: ["bot@example.com"], subject: "s", body: "b", references })).rejects.toThrow(
      /too many references: 101/,
    )
    // 100 references plus a distinct inReplyTo would make 101 ids in the final chain.
    await expect(
      backend.send({
        to: ["bot@example.com"],
        subject: "s",
        body: "b",
        references: references.slice(0, 100),
        inReplyTo: "<parent@example.com>",
      }),
    ).rejects.toThrow(/too many references: 101/)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("replyToId fails clearly when the source has no InternetMessageId", async () => {
    const cfg = config()
    const { backend, service } = makeSender(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => ({
      InternetMessageId: "",
      References: "<root@example.com>",
    })

    await expect(backend.send({ to: ["bot@example.com"], subject: "s", body: "b", replyToId: "abc=" })).rejects.toThrow(
      /has no InternetMessageId/,
    )

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})

describe("BCC recipients", () => {
  const makeSender = (cfg: MailConfig) => {
    const backend = new EwsBackend(cfg, openStore(cfg))
    const service = createEwsService(cfg)
    const sent: EmailMessage[] = []
    ;(service as unknown as { CreateItem: unknown }).CreateItem = async (...args: unknown[]) => {
      sent.push(args[0] as EmailMessage)
      return args[0]
    }
    ;(backend as unknown as { service: unknown }).service = service
    return { backend, sent, service }
  }

  const recipients = (collection: { GetEnumerator: () => Array<{ Address?: string }> }): string[] =>
    collection.GetEnumerator().map((entry) => entry.Address ?? "")

  const xmlOf = (service: ReturnType<typeof createEwsService>, message: EmailMessage): string => {
    const writer = new EwsServiceXmlWriter(service)
    ;(message as unknown as { WriteToXml: (target: EwsServiceXmlWriter) => void }).WriteToXml(writer)
    return writer.GetXML(true)
  }

  test("send and saveDraft put bcc in BccRecipients without changing To/Cc", async () => {
    const cfg = config()
    const { backend, sent, service } = makeSender(cfg)

    await backend.send({
      to: ["alice@example.com"],
      cc: ["cc@example.com"],
      bcc: ["bcc@example.com"],
      subject: "s",
      body: "b",
    })
    await backend.saveDraft({
      to: ["alice@example.com"],
      cc: ["cc@example.com"],
      bcc: ["bcc@example.com"],
      subject: "s",
      body: "b",
    })

    expect(sent).toHaveLength(2)
    for (const message of sent) {
      expect(recipients(message.BccRecipients)).toEqual(["bcc@example.com"])
      expect(recipients(message.ToRecipients)).toEqual(["alice@example.com"])
      expect(recipients(message.CcRecipients)).toEqual(["cc@example.com"])
      expect(recipients(message.ToRecipients)).not.toContain("bcc@example.com")
      expect(recipients(message.CcRecipients)).not.toContain("bcc@example.com")
    }

    const xml = xmlOf(service, sent[0] as EmailMessage)
    expect(xml).toContain("<t:BccRecipients>")
    expect(xml).toContain("bcc@example.com")

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects bcc header injection for send and saveDraft before EWS", async () => {
    const cfg = config()
    const { backend, sent } = makeSender(cfg)
    const injected = "evil@example.com\r\nTo: x@example.com"

    await expect(
      backend.send({ to: ["alice@example.com"], bcc: [injected], subject: "s", body: "b" }),
    ).rejects.toThrow()
    await expect(
      backend.saveDraft({ to: ["alice@example.com"], bcc: [injected], subject: "s", body: "b" }),
    ).rejects.toThrow()
    expect(sent).toHaveLength(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})

describe("forward", () => {
  const boundSource = (service: ReturnType<typeof createEwsService>, id = "abc=", subject = "Hello") => {
    const source = new EmailMessage(service)
    const bag = (
      source as unknown as { PropertyBag: { loading: boolean; _setItem: (schema: unknown, value: unknown) => void } }
    ).PropertyBag
    // `Id` is a readonly schema property: a real loaded Id is set through the property bag.
    bag.loading = true
    bag._setItem(ItemSchema.Id, new ItemId(id))
    bag.loading = false
    source.Subject = subject
    return source
  }

  const makeForwarder = (cfg: MailConfig) => {
    const backend = new EwsBackend(cfg, openStore(cfg))
    const service = createEwsService(cfg)
    let captured: { responseObject: EmailMessage; parentFolderId: unknown; disposition: unknown } | undefined
    ;(service as unknown as { InternalCreateResponseObject: unknown }).InternalCreateResponseObject = async (
      responseObject: unknown,
      parentFolderId: unknown,
      disposition: unknown,
    ) => {
      captured = { responseObject: responseObject as EmailMessage, parentFolderId, disposition }
      return []
    }
    ;(backend as unknown as { service: unknown }).service = service
    return { backend, service, captured: () => captured }
  }

  /** Records the account context the draft cleanup binds/deletes under. */
  class CleanupProbeBackend extends EwsBackend {
    readonly contexts: AccountCredentials[] = []

    override cleanupContext(): AccountCredentials {
      const context = super.cleanupContext()
      this.contexts.push(context)
      return context
    }
  }

  const makeDraftForwarder = (
    cfg: MailConfig,
    options: {
      updateError?: Error
      keepHeadersAfterUpdate?: boolean
      sendError?: Error
      saveError?: Error
      emptyDraftId?: boolean
      probeCleanup?: boolean
    } = {},
  ) => {
    const backend = options.probeCleanup
      ? new CleanupProbeBackend(cfg, openStore(cfg))
      : new EwsBackend(cfg, openStore(cfg))
    const service = createEwsService(cfg)
    const state = {
      saves: 0,
      updateMode: undefined as unknown,
      updateHeaders: undefined as { inReplyTo: unknown; references: unknown } | undefined,
      sentWith: undefined as "send" | "sendAndSaveCopy" | undefined,
      sentHeaders: undefined as { inReplyTo: unknown; references: unknown } | undefined,
      deletes: 0,
      deleteMode: undefined as unknown,
      bindIds: [] as string[],
    }
    const draft = {
      Id: { UniqueId: "draft=" },
      InReplyTo: "<orig@example.com>" as string | null,
      References: "<orig@example.com>" as string | null,
      Update: async (mode: unknown) => {
        state.updateMode = mode
        state.updateHeaders = { inReplyTo: draft.InReplyTo, references: draft.References }
        if (options.updateError) throw options.updateError
        if (options.keepHeadersAfterUpdate) {
          draft.InReplyTo = "<orig@example.com>"
          draft.References = "<orig@example.com>"
        }
      },
      SendAndSaveCopy: async () => {
        state.sentWith = "sendAndSaveCopy"
        state.sentHeaders = { inReplyTo: draft.InReplyTo, references: draft.References }
        if (options.sendError) throw options.sendError
      },
      Send: async () => {
        state.sentWith = "send"
        state.sentHeaders = { inReplyTo: draft.InReplyTo, references: draft.References }
        if (options.sendError) throw options.sendError
      },
      Delete: async (mode: unknown) => {
        state.deletes++
        state.deleteMode = mode
      },
    }
    const response = {
      BodyPrefix: undefined as unknown,
      Subject: "",
      ToRecipients: { Add: () => {} },
      CcRecipients: { Add: () => {} },
      BccRecipients: { Add: () => {} },
      Save: async () => {
        state.saves++
        if (options.saveError) throw options.saveError
        return options.emptyDraftId ? { ...draft, Id: { UniqueId: "" } } : draft
      },
      SendAndSaveCopy: async () => {
        state.sentWith = "sendAndSaveCopy"
      },
      Send: async () => {
        state.sentWith = "send"
      },
    }
    const source = { Subject: "Hello", CreateForward: () => response }
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async (itemId: { UniqueId: string }) => {
      state.bindIds.push(itemId.UniqueId)
      return itemId.UniqueId === "abc=" ? source : draft
    }
    ;(backend as unknown as { service: unknown }).service = service
    return { backend, state }
  }

  /** Serialized SOAP payload of the forward item: the only view of what EWS will receive. */
  const forwardXml = (service: ReturnType<typeof createEwsService>, message: EmailMessage): string => {
    const writer = new EwsServiceXmlWriter(service)
    ;(message as unknown as { WriteToXml: (target: EwsServiceXmlWriter) => void }).WriteToXml(writer)
    return writer.GetXML(true)
  }

  const expectWellFormed = (xml: string): void => {
    // A malformed request is rejected by Exchange with an opaque SOAP fault.
    const parser = new SaxesParser()
    parser.write(xml).close()
  }

  test("sends a server-side forward with the prefix and recipients; the forward payload sets no reply headers", async () => {
    const cfg = config()
    const { backend, service, captured } = makeForwarder(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => boundSource(service)

    const result = await backend.forward({
      id: "abc=",
      to: ["alice@example.com"],
      cc: ["cc@example.com"],
      bcc: ["bcc@example.com"],
      bodyPrefix: "See below",
      saveCopy: true,
    })
    expect(result).toEqual({ sent: true })

    const sent = captured()
    if (!sent) throw new Error("forward did not reach EWS")
    expect(sent.disposition).toBe(1)
    expect(sent.parentFolderId ?? null).toBeNull()
    const writer = new EwsServiceXmlWriter(service)
    ;(sent.responseObject as unknown as { WriteToXml: (target: EwsServiceXmlWriter) => void }).WriteToXml(writer)
    const xml = writer.GetXML(true)
    expect(xml).toContain('<t:ReferenceItemId Id="abc="></t:ReferenceItemId>')
    expect(xml).toContain('<t:NewBodyContent BodyType="Text">See below</t:NewBodyContent>')
    expect(xml).toContain("<t:Subject>Fwd: Hello</t:Subject>")
    expect(xml).toContain("<t:ToRecipients>")
    expect(xml).toContain("alice@example.com")
    expect(xml).toContain("<t:CcRecipients>")
    expect(xml).toContain("cc@example.com")
    expect(xml).toContain("<t:BccRecipients>")
    expect(xml).toContain("bcc@example.com")
    // Exchange may add In-Reply-To/References to the delivered message to keep the source thread,
    // but the client-built ForwardItem payload must not carry them.
    expect(xml).not.toContain("InReplyTo")
    expect(xml).not.toContain("References")

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("saveCopy: false sends without a saved copy", async () => {
    const cfg = config()
    const { backend, service, captured } = makeForwarder(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => boundSource(service)

    await backend.forward({ id: "abc=", to: ["bot@example.com"], saveCopy: false })
    expect(captured()?.disposition).toBe(2)
    expect(captured()?.parentFolderId ?? null).toBeNull()

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("bodyPrefixType: html keeps the markup and escapes it for SOAP", async () => {
    const cfg = config()
    const { backend, service, captured } = makeForwarder(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => boundSource(service)

    await backend.forward({
      id: "abc=",
      to: ["alice@example.com"],
      bodyPrefix: '<b>x</b> & "q"',
      bodyPrefixType: "html",
    })
    const sent = captured()
    if (!sent) throw new Error("forward did not reach EWS")
    const prefix = (sent.responseObject as unknown as { BodyPrefix: { BodyType: BodyType; Text: string } }).BodyPrefix
    expect(prefix.BodyType).toBe(BodyType.HTML)
    expect(prefix.Text).toBe(escapeXml('<b>x</b> & "q"'))

    const xml = forwardXml(service, sent.responseObject)
    expect(xml).toContain(
      '<t:NewBodyContent BodyType="HTML">&lt;b&gt;x&lt;/b&gt; &amp; &quot;q&quot;</t:NewBodyContent>',
    )
    // Raw markup in the payload would break the request and store an empty body.
    expect(xml).not.toContain("<b>x</b>")
    expectWellFormed(xml)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("escapes an explicit forward subject", async () => {
    const cfg = config()
    const { backend, service, captured } = makeForwarder(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => boundSource(service)

    await backend.forward({ id: "abc=", to: ["alice@example.com"], subject: 'Fwd: a<b & "c"' })
    const sent = captured()
    if (!sent) throw new Error("forward did not reach EWS")
    expect(sent.responseObject.Subject).toBe(escapeXml('Fwd: a<b & "c"'))

    const xml = forwardXml(service, sent.responseObject)
    expect(xml).toContain(`<t:Subject>${escapeXml('Fwd: a<b & "c"')}</t:Subject>`)
    expect(xml).not.toContain("a<b")
    expectWellFormed(xml)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("does not double the Fwd: prefix for an already forwarded subject", async () => {
    for (const [source, expected] of [
      ["Fwd: Hello", "Fwd: Hello"],
      ["FW: Hello", "FW: Hello"],
      ["Hello", "Fwd: Hello"],
    ] as const) {
      const cfg = config()
      const { backend, service, captured } = makeForwarder(cfg)
      ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => boundSource(service, "abc=", source)

      await backend.forward({ id: "abc=", to: ["alice@example.com"] })
      expect(captured()?.responseObject.Subject).toBe(expected)

      backend.close()
      rmSync(cfg.dataDir, { recursive: true, force: true })
    }
  })

  test("thread: new saves a draft, clears and verifies headers, then sends", async () => {
    const cfg = config()
    const { backend, state } = makeDraftForwarder(cfg)

    const result = await backend.forward({ id: "abc=", to: ["alice@example.com"], thread: "new" })
    expect(result).toEqual({ sent: true })
    expect(state.saves).toBe(1)
    expect(state.updateMode).toBe(ConflictResolutionMode.AutoResolve)
    expect(state.updateHeaders).toEqual({ inReplyTo: null, references: null })
    expect(state.bindIds).toEqual(["abc=", "draft="])
    expect(state.sentWith).toBe("sendAndSaveCopy")
    expect(state.sentHeaders).toEqual({ inReplyTo: null, references: null })
    expect(state.deletes).toBe(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("thread: new with saveCopy: false sends with Send()", async () => {
    const cfg = config()
    const { backend, state } = makeDraftForwarder(cfg)

    await backend.forward({ id: "abc=", to: ["alice@example.com"], thread: "new", saveCopy: false })
    expect(state.sentWith).toBe("send")
    expect(state.sentHeaders).toEqual({ inReplyTo: null, references: null })

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("thread: new deletes the draft and rethrows when Update fails", async () => {
    const cfg = config()
    const failure = new Error("update failed")
    const { backend, state } = makeDraftForwarder(cfg, { updateError: failure })

    await expect(backend.forward({ id: "abc=", to: ["alice@example.com"], thread: "new" })).rejects.toThrow(
      "update failed",
    )
    expect(state.deletes).toBe(1)
    expect(state.deleteMode).toBe(DeleteMode.HardDelete)
    expect(state.sentWith).toBeUndefined()

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("thread: new fails closed when Exchange did not clear the headers", async () => {
    const cfg = config()
    const { backend, state } = makeDraftForwarder(cfg, { keepHeadersAfterUpdate: true })

    await expect(backend.forward({ id: "abc=", to: ["alice@example.com"], thread: "new" })).rejects.toThrow(
      /Exchange did not clear In-Reply-To\/References/,
    )
    expect(state.deletes).toBe(1)
    expect(state.deleteMode).toBe(DeleteMode.HardDelete)
    expect(state.sentWith).toBeUndefined()

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("thread: new never deletes the draft once the send has started", async () => {
    const cfg = config()
    const failure = new Error("timeout of 30000ms exceeded")
    const { backend, state } = makeDraftForwarder(cfg, { sendError: failure })

    const error = (await backend
      .forward({ id: "abc=", to: ["alice@example.com"], thread: "new" })
      .catch((caught: unknown) => caught)) as Error
    expect(state.sentWith).toBe("sendAndSaveCopy")
    expect(state.deletes).toBe(0)
    expect(error).toBeInstanceOf(Error)
    expect(error.message).toContain("send outcome unknown")
    expect(error.message).toContain("draft=")
    expect(error.message).toContain("may remain in Drafts")
    expect((error as Error & { cause?: unknown }).cause).toBe(failure)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("thread: new does not send and does not delete when the draft cannot be saved", async () => {
    const cfg = config()
    const failure = new Error("save failed")
    const { backend, state } = makeDraftForwarder(cfg, { saveError: failure })

    await expect(backend.forward({ id: "abc=", to: ["alice@example.com"], thread: "new" })).rejects.toThrow(
      "save failed",
    )
    expect(state.saves).toBe(1)
    expect(state.sentWith).toBeUndefined()
    expect(state.deletes).toBe(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("thread: new fails before sending when Exchange returns no draft id", async () => {
    const cfg = config()
    const { backend, state } = makeDraftForwarder(cfg, { emptyDraftId: true })

    await expect(backend.forward({ id: "abc=", to: ["alice@example.com"], thread: "new" })).rejects.toThrow(
      /did not return an id/,
    )
    expect(state.sentWith).toBeUndefined()
    expect(state.deletes).toBe(0)
    expect(state.bindIds).toEqual(["abc="])

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("thread: new cleanup runs in a signal-free account context even after cancellation", async () => {
    const cfg = config()
    const failure = new Error("update failed")
    const { backend, state } = makeDraftForwarder(cfg, { updateError: failure, probeCleanup: true })
    const probe = backend as CleanupProbeBackend

    // The cancelled tool call leaves an aborted signal in the current ALS context; every EWS
    // request under it is aborted, which is exactly why cleanup needs its own context.
    const controller = new AbortController()
    controller.abort()
    const outer: AccountCredentials = {
      accountId: cfg.id,
      username: cfg.username,
      password: cfg.password,
      timeoutMs: cfg.requestTimeoutMs,
      signal: controller.signal,
    }
    await withAccount(outer, async () => {
      await expect(backend.forward({ id: "abc=", to: ["alice@example.com"], thread: "new" })).rejects.toThrow(
        "update failed",
      )
    })

    expect(probe.contexts).toHaveLength(1)
    const context = probe.contexts[0]
    if (!context) throw new Error("cleanup context was not built")
    expect(context.signal).toBeUndefined()
    expect(context.accountId).toBe(cfg.id)
    expect(context.username).toBe(cfg.username)
    expect(context.timeoutMs).toBe(cfg.requestTimeoutMs)
    // The cleanup really ran: the draft was hard-deleted despite the aborted request context.
    expect(state.deletes).toBe(1)
    expect(state.deleteMode).toBe(DeleteMode.HardDelete)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("thread: keep and the default do not save a draft", async () => {
    const cfg = config()
    const { backend, state } = makeDraftForwarder(cfg)

    await backend.forward({ id: "abc=", to: ["alice@example.com"] })
    expect(state.saves).toBe(0)
    expect(state.sentWith).toBe("sendAndSaveCopy")
    await backend.forward({ id: "abc=", to: ["alice@example.com"], thread: "keep" })
    expect(state.saves).toBe(0)
    expect(state.sentWith).toBe("sendAndSaveCopy")

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects an unknown thread mode before binding the source", async () => {
    const cfg = config()
    const { backend, state } = makeDraftForwarder(cfg)

    await expect(backend.forward({ id: "abc=", to: ["alice@example.com"], thread: "bogus" as never })).rejects.toThrow(
      /thread must be "keep" or "new"/,
    )
    expect(state.bindIds).toEqual([])

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects an unknown bodyPrefixType instead of silently using text", async () => {
    const cfg = config()
    const { backend, state } = makeDraftForwarder(cfg)

    await expect(
      backend.forward({ id: "abc=", to: ["alice@example.com"], bodyPrefixType: "markdown" as never }),
    ).rejects.toThrow(/bodyPrefixType must be "text" or "html"/)
    expect(state.bindIds).toEqual([])

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects an empty recipient list before binding the source", async () => {
    const cfg = config()
    const { backend, state } = makeDraftForwarder(cfg)

    await expect(backend.forward({ id: "abc=", to: [] })).rejects.toThrow("At least one recipient is required")
    expect(state.bindIds).toEqual([])
    expect(state.saves).toBe(0)

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("maps ItemNotFound to an account-aware error", async () => {
    const cfg = config()
    const { backend, service } = makeForwarder(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => {
      throw new ServiceResponseException({
        ErrorCode: ServiceError.ErrorItemNotFound,
        ErrorMessage: "not found",
        ErrorDetails: new Map(),
      } as never)
    }

    await expect(backend.forward({ id: "abc=", to: ["bot@example.com"] })).rejects.toThrow(
      /not found in account bot@example\.com/,
    )

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("warns on a self-send but still forwards", async () => {
    const cfg = config()
    const { backend, service, captured } = makeForwarder(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => boundSource(service)

    const result = await backend.forward({ id: "abc=", to: ["bot@example.com"] })
    expect(result.sent).toBe(true)
    expect(result.warning).toMatch(/self-send/)
    expect(captured()?.responseObject).toBeDefined()

    // Address case and the to/cc/bcc split do not matter: it is the same mailbox.
    const mixed = await backend.forward({ id: "abc=", to: ["BOT@example.com"], cc: ["bot@example.com"] })
    expect(mixed.sent).toBe(true)
    expect(mixed.warning).toMatch(/self-send/)
    expect(mixed.warning).toContain("BOT@example.com")

    const hidden = await backend.forward({ id: "abc=", to: ["alice@example.com"], bcc: ["bot@example.com"] })
    expect(hidden.sent).toBe(true)
    expect(hidden.warning).toMatch(/self-send/)
    expect(hidden.warning).toContain("bot@example.com")

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("rejects a bcc header injection without sending", async () => {
    const cfg = config()
    const { backend, service, captured } = makeForwarder(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => boundSource(service)

    await expect(
      backend.forward({
        id: "abc=",
        to: ["alice@example.com"],
        bcc: ["evil@example.com\r\nTo: x@example.com"],
      }),
    ).rejects.toThrow()
    expect(captured()).toBeUndefined()

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("replyToId maps ItemNotFound to the same account-aware error", async () => {
    const cfg = config()
    const { backend, service } = makeForwarder(cfg)
    ;(service as unknown as { BindToItem: unknown }).BindToItem = async () => {
      throw new ServiceResponseException({
        ErrorCode: ServiceError.ErrorItemNotFound,
        ErrorMessage: "not found",
        ErrorDetails: new Map(),
      } as never)
    }

    await expect(backend.send({ to: ["bot@example.com"], subject: "s", body: "b", replyToId: "abc=" })).rejects.toThrow(
      /not found in account bot@example\.com/,
    )

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})

describe("getMessage threading headers", () => {
  test("fills ids from a live bind and omits them on the cached second call", async () => {
    const cfg = config()
    const store = openStore(cfg)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [message("1")])

    let binds = 0
    const backend = new EwsBackend(cfg, store)
    ;(backend as unknown as { service: unknown }).service = {
      BindToItem: async () => {
        binds++
        return {
          Id: { UniqueId: "1" },
          Subject: "Thread",
          From: { Address: "alice@example.com" },
          ToRecipients: { GetEnumerator: () => [{ Address: "bot@example.com" }] },
          CcRecipients: { GetEnumerator: () => [] },
          DateTimeReceived: { ToISOString: () => "2026-10-23T09:41:32Z" },
          IsRead: false,
          HasAttachments: false,
          Preview: "preview",
          Body: { Text: "body", BodyType: 0 },
          InternetMessageId: "<self@example.com>",
          InReplyTo: "<parent@example.com>",
          References: "<root@example.com> <parent@example.com>",
        }
      },
    }

    const detail = await backend.getMessage({ id: "1" })
    expect(detail.internetMessageId).toBe("<self@example.com>")
    expect(detail.inReplyTo).toBe("<parent@example.com>")
    expect(detail.references).toEqual(["<root@example.com>", "<parent@example.com>"])

    const cached = await backend.getMessage({ id: "1" })
    expect(binds).toBe(1)
    expect(cached.internetMessageId).toBeUndefined()
    expect(cached.inReplyTo).toBeUndefined()
    expect(cached.references).toBeUndefined()

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })

  test("keeps the newest 100 references from a long live thread", async () => {
    const cfg = config()
    const store = openStore(cfg)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [message("2")])

    const backend = new EwsBackend(cfg, store)
    ;(backend as unknown as { service: unknown }).service = {
      BindToItem: async () => ({
        Id: { UniqueId: "2" },
        Subject: "Long thread",
        From: { Address: "alice@example.com" },
        ToRecipients: { GetEnumerator: () => [{ Address: "bot@example.com" }] },
        CcRecipients: { GetEnumerator: () => [] },
        DateTimeReceived: { ToISOString: () => "2026-10-23T09:41:32Z" },
        IsRead: false,
        HasAttachments: false,
        Preview: "preview",
        Body: { Text: "body", BodyType: 0 },
        References: Array.from({ length: 150 }, (_, index) => `<r${index}@example.com>`).join(" "),
      }),
    }

    const detail = await backend.getMessage({ id: "2" })
    expect(detail.references).toHaveLength(100)
    // Ids are zero-based: the last 100 of r0..r149 start at r50.
    expect(detail.references?.[0]).toBe("<r50@example.com>")
    expect(detail.references?.at(-1)).toBe("<r149@example.com>")

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})

describe("send result", () => {
  test("mail_send reports {sent: true} because EWS Send returns no id", async () => {
    const cfg = config()
    const backend = new EwsBackend(cfg, openStore(cfg))
    // A real ExchangeService is needed to build the message; only the wire call is stubbed.
    const service = createEwsService(cfg)
    let created = 0
    const dispositions: unknown[] = []
    const parents: unknown[] = []
    ;(service as unknown as { CreateItem: unknown }).CreateItem = async (...args: unknown[]) => {
      created++
      dispositions.push(args[2])
      parents.push(args[1])
      return args[0]
    }
    ;(backend as unknown as { service: unknown }).service = service

    const result = await backend.send({ to: ["bot@example.com"], subject: "s", body: "b" })
    expect(result).toEqual({ sent: true })
    const plain = await backend.send({ to: ["bot@example.com"], subject: "s", body: "b", saveCopy: false })
    expect(plain).toEqual({ sent: true })
    expect(created).toBe(2)
    // Default: copy in Sent Items; saveCopy:false: SendOnly without a destination.
    expect(dispositions).toEqual([1, 2])
    expect(parents.map((parent) => (parent as { FolderName?: number } | null)?.FolderName ?? null)).toEqual([
      WellKnownFolderName.SentItems,
      null,
    ])

    backend.close()
    rmSync(cfg.dataDir, { recursive: true, force: true })
  })
})
