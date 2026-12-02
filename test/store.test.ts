import { Database } from "bun:sqlite"
import { describe, expect, test } from "bun:test"
import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import path from "node:path"
import { ConfigError, resolveAccounts, resolveConfig } from "../src/config"
import { MailService } from "../src/service"
import { openStore } from "../src/store"
import type { MessageSummary } from "../src/types"

const baseConfig = () => {
  const dataDir = mkdtempSync(path.join(tmpdir(), "mail-store-"))
  return {
    id: "default",
    ewsUrl: "https://mail.example.com/EWS/Exchange.asmx",
    username: "CORP\\bot",
    password: "secret",
    selfAddress: "bot@example.com",
    storage: "metadata" as const,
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

const message = (id: string, subject: string, received: string): MessageSummary => ({
  id,
  subject,
  from: "alice@example.com",
  to: ["bot@example.com"],
  received,
  isRead: false,
  hasAttachments: false,
  preview: `${subject} preview`,
})

describe("resolveConfig", () => {
  test("parses required values and defaults", () => {
    const config = resolveConfig({ ewsUrl: "https://mail/EWS/Exchange.asmx", username: "D\\u", password: "p" }, {})
    expect(config.storage).toBe("metadata")
    expect(config.allowSend).toBe(true)
    expect(config.codemode).toBe(false)
    expect(config.username).toBe("D\\u")
  })

  test("codemode is a global plugin option", () => {
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", username: "D\\u", password: "p" }
    expect(resolveConfig({ ...base, codemode: "TRUE" }, {}).codemode).toBe(true)
    expect(resolveConfig({ ...base, codemode: "false" }, {}).codemode).toBe(false)

    const root = mkdtempSync(path.join(tmpdir(), "mail-codemode-"))
    const accounts = resolveAccounts(
      {
        dataDir: root,
        ewsUrl: "https://mail/EWS/Exchange.asmx",
        password: "p",
        username: "D\\a",
        codemode: true,
        accounts: [{ id: "a", codemode: false }, { id: "b" }],
      },
      {},
    )
    expect(accounts.map((account) => account.codemode)).toEqual([true, true])
    rmSync(root, { recursive: true, force: true })
  })

  test("requires domain in username", () => {
    expect(() =>
      resolveConfig({ ewsUrl: "https://mail/EWS/Exchange.asmx", username: "bot", password: "p" }, {}),
    ).toThrow(ConfigError)
  })

  test("requires ewsUrl", () => {
    expect(() => resolveConfig({}, {})).toThrow(ConfigError)
  })

  test("builds ids and per-account data directories", () => {
    const root = mkdtempSync(path.join(tmpdir(), "mail-accounts-"))
    const accounts = resolveAccounts(
      {
        dataDir: root,
        ewsUrl: "https://mail/EWS/Exchange.asmx",
        password: "p",
        username: "D\\a",
        accounts: [{ id: "a" }, { id: "b", username: "D\\b" }],
      },
      {},
    )
    expect(accounts.map((account) => account.id)).toEqual(["a", "b"])
    expect(accounts[0]?.dataDir).toBe(path.join(root, "a"))
    expect(accounts[1]?.dataDir).toBe(path.join(root, "b"))
    rmSync(root, { recursive: true, force: true })
  })

  test("accounts sharing one username still get separate data directories", () => {
    const accounts = resolveAccounts(
      {
        ewsUrl: "https://mail/EWS/Exchange.asmx",
        password: "p",
        username: "D\\same",
        accounts: [{ id: "one" }, { id: "two" }],
      },
      {},
    )
    expect(accounts[0]?.dataDir).not.toBe(accounts[1]?.dataDir)
    expect(path.basename(accounts[0]?.dataDir ?? "")).toBe("one")
    expect(path.basename(accounts[1]?.dataDir ?? "")).toBe("two")
  })

  test("rejects account ids with traversal or separators", () => {
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", password: "p", username: "D\\a" }
    for (const id of ["../x", "..", "a/b", "a\\b", "/abs", "a b", ".hidden"]) {
      expect(() => resolveAccounts({ ...base, accounts: [{ id }] }, {})).toThrow(ConfigError)
    }
  })

  test("rejects two accounts resolving to the same dataDir (case-folded on win32)", () => {
    const root = mkdtempSync(path.join(tmpdir(), "mail-dup-"))
    const shared = path.join(root, "Same", "mail")
    const other = process.platform === "win32" ? path.join(root, "same", "MAIL") : shared
    expect(() =>
      resolveAccounts(
        {
          ewsUrl: "https://mail/EWS/Exchange.asmx",
          password: "p",
          username: "D\\a",
          accounts: [
            { id: "a", dataDir: shared },
            { id: "b", dataDir: other },
          ],
        },
        {},
      ),
    ).toThrow(ConfigError)
    rmSync(root, { recursive: true, force: true })
  })

  test("rejects a trailing-dot dataDir collision on win32", () => {
    if (process.platform !== "win32") return
    const root = mkdtempSync(path.join(tmpdir(), "mail-dup-dot-"))
    expect(() =>
      resolveAccounts(
        {
          ewsUrl: "https://mail/EWS/Exchange.asmx",
          password: "p",
          username: "D\\a",
          accounts: [
            { id: "a", dataDir: path.join(root, "shared") },
            { id: "b", dataDir: path.join(root, "shared.") },
          ],
        },
        {},
      ),
    ).toThrow(ConfigError)
    rmSync(root, { recursive: true, force: true })
  })

  test("rejects ids that collapse to the same win32 dataDir", () => {
    if (process.platform !== "win32") return
    const root = mkdtempSync(path.join(tmpdir(), "mail-dup-id-"))
    expect(() =>
      resolveAccounts(
        {
          dataDir: root,
          ewsUrl: "https://mail/EWS/Exchange.asmx",
          password: "p",
          username: "D\\a",
          accounts: [{ id: "a" }, { id: "a." }],
        },
        {},
      ),
    ).toThrow(ConfigError)
    rmSync(root, { recursive: true, force: true })
  })

  test("normalizes win32 trailing dots in dataDir", () => {
    if (process.platform !== "win32") return
    const root = mkdtempSync(path.join(tmpdir(), "mail-dot-"))
    const accounts = resolveAccounts(
      {
        dataDir: path.join(root, "mail."),
        ewsUrl: "https://mail/EWS/Exchange.asmx",
        password: "p",
        username: "D\\a",
        accounts: [{ id: "a" }],
      },
      {},
    )
    expect(accounts[0]?.dataDir).toBe(path.join(root, "mail", "a"))
    rmSync(root, { recursive: true, force: true })
  })

  test("rejects extended-length and device dataDir paths", () => {
    if (process.platform !== "win32") return
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", password: "p", username: "D\\a" }
    for (const dataDir of [String.raw`\\?\C:\data\rt-mail`, String.raw`\\.\C:\data\rt-mail`]) {
      expect(() => resolveConfig({ ...base, dataDir }, {})).toThrow(ConfigError)
      expect(() => resolveAccounts({ ...base, accounts: [{ id: "a", dataDir }] }, {})).toThrow(ConfigError)
    }
  })

  test("rejects an extended top-level dataDir even when an account overrides it", () => {
    if (process.platform !== "win32") return
    const base = {
      dataDir: String.raw`\\?\C:\data\rt-mail`,
      ewsUrl: "https://mail/EWS/Exchange.asmx",
      password: "p",
      username: "D\\a",
    }
    for (const override of ["", null, "   ", 0]) {
      expect(() => resolveAccounts({ ...base, accounts: [{ id: "a", dataDir: override }] }, {})).toThrow(ConfigError)
    }
    const root = mkdtempSync(path.join(tmpdir(), "mail-ext-root-"))
    expect(() => resolveAccounts({ ...base, accounts: [{ id: "a", dataDir: path.join(root, "normal") }] }, {})).toThrow(
      ConfigError,
    )
    rmSync(root, { recursive: true, force: true })
  })

  test("rejects a junction that resolves to the same dataDir", () => {
    if (process.platform !== "win32") return
    const root = mkdtempSync(path.join(tmpdir(), "mail-junction-"))
    const real = path.join(root, "real")
    const link = path.join(root, "link")
    mkdirSync(real)
    symlinkSync(real, link, "junction")
    expect(() =>
      resolveAccounts(
        {
          ewsUrl: "https://mail/EWS/Exchange.asmx",
          password: "p",
          username: "D\\a",
          accounts: [
            { id: "a", dataDir: real },
            { id: "b", dataDir: link },
          ],
        },
        {},
      ),
    ).toThrow(ConfigError)
    rmSync(root, { recursive: true, force: true })
  })

  test("resolves MAIL_PASSWORD_<ID> for auto-generated account ids", () => {
    const accounts = resolveAccounts(
      {
        ewsUrl: "https://mail/EWS/Exchange.asmx",
        username: "D\\u",
        accounts: [{}, {}],
      },
      { MAIL_PASSWORD_ACCOUNT_1: "one", MAIL_PASSWORD_ACCOUNT_2: "two" },
    )
    expect(accounts.map((account) => account.id)).toEqual(["account-1", "account-2"])
    expect(accounts.map((account) => account.password)).toEqual(["one", "two"])
  })

  test("rejects an unknown storage mode instead of silently storing metadata", () => {
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", username: "D\\u", password: "p" }
    expect(() => resolveConfig({ ...base, storage: "none" }, {})).toThrow(ConfigError)
    expect(resolveConfig({ ...base, storage: "full" }, {}).storage).toBe("full")
  })

  test("truncates fractional numeric options and keeps them at least 1", () => {
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", username: "D\\u", password: "p" }
    const config = resolveConfig({ ...base, maxMessages: 1.9, requestTimeoutMs: 2.7 }, {})
    expect(config.maxMessages).toBe(1)
    expect(config.requestTimeoutMs).toBe(2)
    const tiny = resolveConfig({ ...base, retentionDays: 0.5, maxBodyBytes: 0.5 }, {})
    expect(tiny.retentionDays).toBe(1)
    expect(tiny.maxBodyBytes).toBe(1)
  })

  test("rejects a missing caFile and reads env fallbacks", () => {
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", username: "D\\u", password: "p" }
    expect(() => resolveConfig({ ...base, caFile: "C:/definitely/missing.pem" }, {})).toThrow(ConfigError)
    const config = resolveConfig(
      {},
      {
        MAIL_EWS_URL: "https://env.example.com/EWS/Exchange.asmx",
        MAIL_USER: "D\\u",
        MAIL_PASSWORD: "p",
        MAIL_SELF: "bot@example.com",
        MAIL_DATA_DIR: "C:/tmp/mail-data",
      },
    )
    expect(config.ewsUrl).toBe("https://env.example.com/EWS/Exchange.asmx")
    expect(config.selfAddress).toBe("bot@example.com")
    expect(config.dataDir).toBe("C:/tmp/mail-data")
  })

  test("parses booleans case-insensitively", () => {
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", username: "D\\u", password: "p" }
    const off = resolveConfig({ ...base, allowSend: "FALSE" }, {})
    expect(off.allowSend).toBe(false)
    expect(resolveConfig({ ...base, allowSend: "Yes" }, {}).allowSend).toBe(true)
    expect(resolveConfig({ ...base, allowSend: "on" }, {}).allowSend).toBe(true)
    expect(resolveConfig({ ...base, allowSend: "0" }, {}).allowSend).toBe(false)
    expect(resolveConfig({ ...base, allowSend: "no" }, {}).allowSend).toBe(false)
  })

  test("rejects an unrecognized allowSend instead of silently enabling sending", () => {
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", username: "D\\u", password: "p" }
    for (const allowSend of ["maybe", "disabled", 2, {}, "true-ish"]) {
      expect(() => resolveConfig({ ...base, allowSend }, {})).toThrow(ConfigError)
    }
  })

  test("attachmentRoots default to dataDir and the working directory", () => {
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", username: "D\\u", password: "p" }
    const dataDir = mkdtempSync(path.join(tmpdir(), "mail-roots-"))
    const config = resolveConfig({ ...base, dataDir }, {})
    expect(config.attachmentRoots).toEqual([path.resolve(dataDir), path.resolve(process.cwd())])
    rmSync(dataDir, { recursive: true, force: true })
  })

  test("attachmentRoots come from an array or a ';'-separated env value", () => {
    const base = { ewsUrl: "https://mail/EWS/Exchange.asmx", username: "D\\u", password: "p" }
    const first = mkdtempSync(path.join(tmpdir(), "mail-root-a-"))
    const second = mkdtempSync(path.join(tmpdir(), "mail-root-b-"))
    try {
      const fromEnv = resolveConfig(base, { MAIL_ATTACHMENT_ROOTS: `${first};${second}` })
      expect(fromEnv.attachmentRoots).toEqual([path.resolve(first), path.resolve(second)])

      const fromOption = resolveConfig(
        { ...base, attachmentRoots: [first, "relative/root"] },
        {
          MAIL_ATTACHMENT_ROOTS: second,
        },
      )
      expect(fromOption.attachmentRoots).toEqual([path.resolve(first), path.resolve("relative/root")])

      expect(() => resolveConfig({ ...base, attachmentRoots: "C:\\one" }, {})).toThrow(ConfigError)
      expect(() => resolveConfig({ ...base, attachmentRoots: [""] }, {})).toThrow(ConfigError)
      expect(() => resolveConfig({ ...base, attachmentRoots: [42] }, {})).toThrow(ConfigError)
    } finally {
      rmSync(first, { recursive: true, force: true })
      rmSync(second, { recursive: true, force: true })
    }
  })

  test("accounts inherit attachmentRoots; defaults follow the per-account dataDir", () => {
    const root = mkdtempSync(path.join(tmpdir(), "mail-roots-accounts-"))
    const shared = mkdtempSync(path.join(tmpdir(), "mail-roots-shared-"))
    const own = mkdtempSync(path.join(tmpdir(), "mail-roots-own-"))
    try {
      const accounts = resolveAccounts(
        {
          dataDir: root,
          ewsUrl: "https://mail/EWS/Exchange.asmx",
          username: "D\\u",
          password: "p",
          attachmentRoots: [shared],
          accounts: [{ id: "a" }, { id: "b", attachmentRoots: [own] }],
        },
        {},
      )
      expect(accounts[0]?.attachmentRoots).toEqual([path.resolve(shared)])
      expect(accounts[1]?.attachmentRoots).toEqual([path.resolve(own)])

      const defaults = resolveAccounts(
        {
          dataDir: root,
          ewsUrl: "https://mail/EWS/Exchange.asmx",
          username: "D\\u",
          password: "p",
          accounts: [{ id: "a" }],
        },
        {},
      )
      expect(defaults[0]?.attachmentRoots).toEqual([path.resolve(path.join(root, "a")), path.resolve(process.cwd())])
    } finally {
      rmSync(root, { recursive: true, force: true })
      rmSync(shared, { recursive: true, force: true })
      rmSync(own, { recursive: true, force: true })
    }
  })
})

describe("store", () => {
  test("keeps metadata, searches and tombstones", () => {
    const config = baseConfig()
    const store = openStore(config)
    expect(store).toBeDefined()
    if (!store) return

    store.upsertMessages("wk:inbox", [
      message("1", "Проверка SMTP", "2026-10-23T09:41:32Z"),
      message("2", "Отчёт за октябрь", "2026-10-22T09:00:00Z"),
    ])

    expect(store.count()).toBe(2)
    expect(store.listMessages({ folderId: "wk:inbox", limit: 10 })[0]?.subject).toBe("Проверка SMTP")
    expect(store.search("провер*", 10)[0]?.id).toBe("1")
    expect(store.search("октябрь", 10)[0]?.id).toBe("2")

    store.putBody("1", "полный текст письма", "text", false)
    expect(store.getMessage("1")?.body).toBe("полный текст письма")
    expect(store.search("полный", 10)[0]?.id).toBe("1")

    store.tombstone(["1"])
    expect(store.getMessage("1")).toBeUndefined()
    expect(store.search("полный", 10)).toHaveLength(0)

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("keeps message body in FTS across metadata upserts", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [message("1", "Subject", "2026-10-23T09:41:32Z")])
    store.putBody("1", "уникальное слово зебра", "text", false)
    expect(store.search("зебра", 10)[0]?.id).toBe("1")

    // A later sync updates headers only; the body must stay searchable.
    store.upsertMessages("wk:inbox", [message("1", "Subject v2", "2026-10-23T09:41:32Z")])
    expect(store.search("зебра", 10)[0]?.id).toBe("1")
    expect(store.getMessage("1")?.body).toBe("уникальное слово зебра")

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("persists size and attachment count and keeps them across sync upserts", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [
      {
        ...message("1", "Subject", "2026-10-23T09:41:32Z"),
        hasAttachments: true,
        size: 1234,
        attachmentCount: 2,
      },
    ])
    const [first] = store.listMessages({ folderId: "wk:inbox", limit: 10 })
    expect(first?.size).toBe(1234)
    expect(first?.attachmentCount).toBe(2)

    // A sync upsert has neither field; the known values must survive.
    store.upsertMessages("wk:inbox", [{ ...message("1", "Subject v2", "2026-10-23T09:41:32Z"), hasAttachments: true }])
    const [second] = store.listMessages({ folderId: "wk:inbox", limit: 10 })
    expect(second?.size).toBe(1234)
    expect(second?.attachmentCount).toBe(2)

    store.updateMetadata("1", { size: 999, attachmentCount: 3 })
    const [third] = store.listMessages({ folderId: "wk:inbox", limit: 10 })
    expect(third?.size).toBe(999)
    expect(third?.attachmentCount).toBe(3)
    expect(store.getMessage("1")?.size).toBe(999)
    expect(store.getMessage("1")?.attachmentCount).toBe(3)

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("opens a pre-size database and adds the new columns", () => {
    const config = baseConfig()
    mkdirSync(config.dataDir, { recursive: true })
    const db = new Database(path.join(config.dataDir, "mail.db"))
    db.run(`
      create table messages (
        id text primary key,
        folder_id text,
        subject text not null default '',
        from_addr text not null default '',
        to_addrs text not null default '',
        cc_addrs text not null default '',
        received text not null default '',
        received_ts integer not null default 0,
        is_read integer not null default 0,
        has_attachments integer not null default 0,
        preview text not null default '',
        conversation_id text,
        deleted integer not null default 0,
        recipients_fetched integer not null default 0,
        updated_ts integer not null default 0
      )
    `)
    db.run(
      "insert into messages (id, folder_id, subject, received, has_attachments, deleted) values ('old', 'wk:inbox', 'Old', '2026-10-23T00:00:00Z', 0, 0)",
    )
    db.close()

    const store = openStore(config)
    if (!store) throw new Error("store expected")
    const [row] = store.listMessages({ folderId: "wk:inbox", limit: 10 })
    expect(row?.id).toBe("old")
    expect(row?.size).toBeUndefined()
    expect(row?.attachmentCount).toBe(0)

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("normalizes invalid size and attachment metadata on every write path", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [
      {
        ...message("bad", "Bad metadata", "2026-10-23T09:41:32Z"),
        hasAttachments: true,
        size: -1,
        attachmentCount: 2.5,
      },
    ])
    const [row] = store.listMessages({ folderId: "wk:inbox", limit: 10 })
    expect(row?.size).toBeUndefined()
    expect(row?.attachmentCount).toBeUndefined()

    store.updateMetadata("bad", { size: Number.POSITIVE_INFINITY, attachmentCount: -2 })
    const [after] = store.listMessages({ folderId: "wk:inbox", limit: 10 })
    expect(after?.size).toBeUndefined()
    expect(after?.attachmentCount).toBeUndefined()

    store.updateMetadata("bad", { attachmentCount: 2_147_483_648 })
    const tooMany = store.listMessages({ folderId: "wk:inbox", limit: 10 })[0]
    expect(tooMany?.attachmentCount).toBeUndefined()

    store.updateMetadata("bad", { hasAttachments: true, attachmentCount: 0 })
    expect(store.listMessages({ folderId: "wk:inbox", limit: 10 })[0]?.attachmentCount).toBeUndefined()
    store.updateMetadata("bad", { hasAttachments: false, attachmentCount: 2 })
    expect(store.listMessages({ folderId: "wk:inbox", limit: 10 })[0]?.attachmentCount).toBe(0)
    store.updateMetadata("bad", { hasAttachments: true })
    expect(store.listMessages({ folderId: "wk:inbox", limit: 10 })[0]?.attachmentCount).toBeUndefined()
    store.updateMetadata("bad", { hasAttachments: false })
    store.updateMetadata("bad", { attachmentCount: 2 })
    expect(store.listMessages({ folderId: "wk:inbox", limit: 10 })[0]?.attachmentCount).toBe(0)

    const db = new Database(path.join(config.dataDir, "mail.db"))
    const stored = db.query("select size, attachment_count from messages where id = 'bad'").get() as {
      size: number | null
      attachment_count: number | null
    }
    expect(stored).toEqual({ size: null, attachment_count: null })
    db.close()

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("resets attachment count when hasAttachments changes", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [
      {
        ...message("1", "Subject", "2026-10-23T09:41:32Z"),
        hasAttachments: true,
        attachmentCount: 2,
      },
    ])
    store.upsertMessages("wk:inbox", [message("1", "Subject", "2026-10-23T09:41:32Z")])
    const [row] = store.listMessages({ folderId: "wk:inbox", limit: 10 })
    expect(row?.hasAttachments).toBe(false)
    expect(row?.attachmentCount).toBe(0)

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("a sync upsert resets metadata_checked", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [message("1", "Subject", "2026-10-23T09:41:32Z")])
    store.markMetadataChecked(["1"])
    expect(store.isMetadataChecked("1")).toBe(true)

    store.upsertMessages("wk:inbox", [message("1", "Subject v2", "2026-10-23T09:41:32Z")])
    expect(store.isMetadataChecked("1")).toBe(false)

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("searches apostrophes and every token, not just the first eight", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("apos", "O'Brien quarterly report", "2026-10-23T09:00:00Z"),
      message("dont", "please don't panic", "2026-10-22T09:00:00Z"),
      message("long", "alpha beta gamma delta epsilon zeta eta theta iota", "2026-10-21T09:00:00Z"),
    ])
    expect(store.search("O'Brien", 10).map((item) => item.id)).toEqual(["apos"])
    expect(store.search("don't", 10).map((item) => item.id)).toEqual(["dont"])
    expect(store.search("alpha beta gamma delta epsilon zeta eta theta iota", 10).map((item) => item.id)).toEqual([
      "long",
    ])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("keeps punctuation-separated words adjacent, even with spaces or partial dates", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("rd", "R&D roadmap review", "2026-10-23T09:00:00Z"),
      message("spaced", "R & D roadmap", "2026-10-22T09:00:00Z"),
      message("noise-1", "Re: Draft agenda", "2026-10-21T09:00:00Z"),
      message("noise-2", "Report data", "2026-10-20T09:00:00Z"),
      message("noise-3", "Risk decision", "2026-10-19T09:00:00Z"),
      message("qa", "Q&A session", "2026-10-18T09:00:00Z"),
      message("quick", "Quick answer", "2026-10-17T09:00:00Z"),
      message("date", "2026-10-23 report", "2026-10-16T09:00:00Z"),
      message("addr", "john.doe@example.com", "2026-10-15T09:00:00Z"),
      message("obrien", "O'Brien report", "2026-10-12T09:00:00Z"),
      message("obriens", "O'Briens report", "2026-10-11T09:00:00Z"),
      message("at", "at the table", "2026-10-14T09:00:00Z"),
      message("ithink", "I think so", "2026-10-13T09:00:00Z"),
    ])
    expect(store.search("R&D", 10).map((item) => item.id)).toEqual(["rd", "spaced"])
    expect(store.search("R & D", 10).map((item) => item.id)).toEqual(["rd", "spaced"])
    expect(store.search("Q&A", 10).map((item) => item.id)).toEqual(["qa"])
    expect(store.search("202-10", 10).map((item) => item.id)).toEqual(["date"])
    expect(store.search("j.doe@example.com", 10).map((item) => item.id)).toEqual(["addr"])
    expect(store.search("j.doe", 10).map((item) => item.id)).toEqual(["addr"])
    expect(store.search("O'Bri", 10).map((item) => item.id)).toEqual(["obrien", "obriens"])
    expect(store.search("O'Brien", 10).map((item) => item.id)).toEqual(["obrien", "obriens"])
    expect(store.search("AT&T", 10)).toEqual([])
    expect(store.search("I&T", 10)).toEqual([])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("dotted initials do not fuzzy-match and numeric versions stay exact", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("report", "Report data", "2026-10-20T09:00:00Z"),
      message("jdot", "J.D. notes", "2026-10-19T09:00:00Z"),
      message("johndoe", "John Doe", "2026-10-18T09:00:00Z"),
      message("numeric", "1.2 release", "2026-10-16T09:00:00Z"),
      message("numnoise", "1 200 units", "2026-10-24T09:00:00Z"),
    ])
    expect(store.search("R.D", 10)).toEqual([])
    expect(store.search("J.D.", 10).map((item) => item.id)).toEqual(["jdot"])
    expect(store.search("j.doe", 10).map((item) => item.id)).toEqual(["johndoe"])
    expect(store.search("1.2", 1).map((item) => item.id)).toEqual(["numeric"])
    expect(store.search("1.2", 10).map((item) => item.id)).toEqual(["numeric"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("dotted versions stay exact in the primary pass", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("v12", "v1.2 release", "2026-10-16T09:00:00Z"),
      message("v123", "v1.2.3 release", "2026-10-15T09:00:00Z"),
      message("v1200", "v1 200 units", "2026-10-24T09:00:00Z"),
    ])
    expect(store.search("v1.2", 1).map((item) => item.id)).toEqual(["v12"])
    expect(store.search("v1.2", 10).map((item) => item.id)).toEqual(["v12", "v123"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("an exact numeric date is not displaced by newer partial-number noise", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("date-true", "2026-10-23 report", "2026-10-16T09:00:00Z"),
      message("noise-num", "2026 plan: 10 hires, 23 desks", "2026-10-24T09:00:00Z"),
    ])
    expect(store.search("2026-10-23", 1).map((item) => item.id)).toEqual(["date-true"])
    expect(store.search("2026-10-23", 3).map((item) => item.id)).toEqual(["date-true"])
    // A partial date falls back to prefixes and may match both; the exact date must be present.
    expect(store.search("202-10", 10).map((item) => item.id)).toContain("date-true")
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("ISO zone and h-suffix times match date and time queries", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("z10", "call 2026-10-23T10Z", "2026-10-18T09:00:00Z"),
      message("z3", "call 2026-10-23T3Z", "2026-10-19T09:00:00Z"),
      message("h10", "time 2026-10-23T10h30", "2026-10-20T09:00:00Z"),
      message("t30", "invalid 2026-10-23T30:00", "2026-10-27T09:00:00Z"),
      message("t3text", "invalid 2026-10-23T3text", "2026-10-29T09:00:00Z"),
    ])
    expect(store.search("2026-10-23", 10).map((item) => item.id)).toEqual(["h10", "z3", "z10"])
    expect(store.search("2026-10-23T3", 10).map((item) => item.id)).toEqual(["z3"])
    expect(store.search("2026-10-23T10Z", 10).map((item) => item.id)).toContain("z10")
    expect(store.search("2026-10-23T10h30", 10).map((item) => item.id)).toEqual(["h10"])
    expect(store.search("2026-10-23T10:30", 10).map((item) => item.id)).toEqual(["h10"])
    expect(store.search("2026-10-23T10h30Z", 10)).toEqual([])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("date search normalizes padding and validates time suffixes", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("padDate", "padded 2026-10-03T10:00:00Z", "2026-10-10T09:00:00Z"),
      message("unpaddedDate", "unpadded 2026-10-3T9:45:00Z", "2026-10-11T09:00:00Z"),
      message("p09", "padded hour 2026-10-23T09:30:00Z", "2026-10-12T09:00:00Z"),
      message("s9", "single hour 2026-10-23T9:45:00Z", "2026-10-13T09:00:00Z"),
      message("t24", "invalid 2026-10-23T24:30", "2026-10-14T09:00:00Z"),
      message("hello", "odd 2026-10-23T3hello", "2026-10-15T09:00:00Z"),
      message("h99", "invalid 2026-10-23T10h99", "2026-10-16T09:00:00Z"),
      message("htext", "invalid 2026-10-23T10h30text", "2026-10-17T09:00:00Z"),
      message("n7", "units 2026 10 2345", "2026-10-18T09:00:00Z"),
      message("h10", "time 2026-10-23T10h30", "2026-10-19T09:00:00Z"),
      message("z10", "call 2026-10-23T10Z", "2026-10-20T09:00:00Z"),
    ])
    expect(store.search("2026-10-3", 10).map((item) => item.id)).toEqual(["unpaddedDate", "padDate"])
    expect(store.search("2026-10-03", 10).map((item) => item.id)).toEqual(["unpaddedDate", "padDate"])
    expect(store.search("2026-10-23T9", 10).map((item) => item.id)).toEqual(["s9", "p09"])
    expect(store.search("2026-10-23T09", 10).map((item) => item.id)).toEqual(["s9", "p09"])
    expect(store.search("2026 10 23", 20).map((item) => item.id)).toEqual(["z10", "h10", "s9", "p09"])
    expect(store.search("2026-10-23T10Z", 10).map((item) => item.id)).toEqual(["z10"])
    expect(store.search("2026-10-23T10h30", 10).map((item) => item.id)).toEqual(["h10"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("date scan handles space, offset, fractional Z and mixed text", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("sp_time", "2026-10-23 10:00", "2026-10-10T09:00:00Z"),
      message("sp_num", "2026-10-23 5 items", "2026-10-11T09:00:00Z"),
      message("sp_full", "2026 10 23 10:30", "2026-10-12T09:00:00Z"),
      message("off", "2026-10-23T10+02:00", "2026-10-13T09:00:00Z"),
      message("fracZ", "2026-10-23T10:00:00.000Z", "2026-10-14T09:00:00Z"),
      message("z10", "2026-10-23T10Z", "2026-10-15T09:00:00Z"),
      message("report", "2026-10-23 report", "2026-10-16T09:00:00Z"),
      message("h99", "2026-10-23T10h99", "2026-10-17T09:00:00Z"),
      message("htext", "2026-10-23T10h30text", "2026-10-18T09:00:00Z"),
    ])
    const all = store.search("2026-10-23", 20).map((item) => item.id)
    expect(all).toContain("sp_time")
    expect(all).toContain("sp_num")
    expect(all).toContain("sp_full")
    expect(all).toContain("off")
    expect(all).toContain("fracZ")
    expect(all).not.toContain("h99")
    expect(all).not.toContain("htext")
    expect(store.search("2026-10-23 10:00", 10).map((item) => item.id)).toContain("sp_time")
    expect(store.search("2026 10 23 10:30", 10).map((item) => item.id)).toEqual(["sp_full"])
    expect(store.search("2026-10-23T10+02:00", 10).map((item) => item.id)).toEqual(["off"])
    expect(store.search("2026-10-23T10Z", 10).map((item) => item.id)).toContain("z10")
    expect(store.search("2026-10-23T10Z", 10).map((item) => item.id)).not.toContain("off")
    expect(store.search("2026-10-23T10:00Z", 10).map((item) => item.id)).toContain("fracZ")
    expect(store.search("2026-10-23 report", 10).map((item) => item.id)).toEqual(["report"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("date+text uses sender, rejects Z-text and accepts space-hour and quotes", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      { ...message("alice", "2026-10-23", "2026-10-10T09:00:00Z"), from: "unique@example.com" },
      message("zebra", "2026-10-23Zebra", "2026-10-11T09:00:00Z"),
      message("zone", "2026-10-23Zone", "2026-10-12T09:00:00Z"),
      message("z10", "2026-10-23Z10", "2026-10-13T09:00:00Z"),
      message("t10", "2026-10-23T10:00", "2026-10-14T09:00:00Z"),
      message("t23", "2026-10-23T23:00", "2026-10-15T09:00:00Z"),
      message("quote", "2026-10-23 quarterly report", "2026-10-16T09:00:00Z"),
      message("amp", "2026-10-23 & report", "2026-10-17T09:00:00Z"),
      message("cpp", "2026-10-23 C++", "2026-10-18T09:00:00Z"),
      message("csharp", "2026-10-23 C#", "2026-10-19T09:00:00Z"),
      message("rT10", "2026-10-23T10:00 report", "2026-10-20T09:00:00Z"),
      message("rT23", "2026-10-23T23:00 report", "2026-10-21T09:00:00Z"),
      message("t0310", "2026-10-23T03:10 report", "2026-10-22T09:00:00Z"),
      message("t23report10", "2026-10-23T23:00 report 10", "2026-10-23T09:00:00Z"),
      message("sp_num", "2026-10-23 5 items", "2026-10-22T09:00:00Z"),
      message("fifteen", "2026-10-23T15:00 items", "2026-10-23T09:00:00Z"),
      message("obrien", "2026-10-23 O'Brien", "2026-10-24T09:00:00Z"),
      message("rd", "2026-10-23 R&D roadmap", "2026-10-25T09:00:00Z"),
      message("rdSpaced", "2026-10-23 R & D roadmap", "2026-10-26T09:00:00Z"),
      message("cppSpaced", "2026-10-23 C + + notes", "2026-10-27T09:00:00Z"),
      message("abcpp", "2026-10-23 abc++", "2026-10-28T09:00:00Z"),
      message("bar", "2026-10-23 bar&doe", "2026-10-29T09:00:00Z"),
      message("abcsharp", "2026-10-23 abc#", "2026-10-30T09:00:00Z"),
      message("dash", "2026-10-23 -report note", "2026-10-31T09:00:00Z"),
      message("ell", "2026-10-23 ...report note", "2026-11-01T09:00:00Z"),
      message("guillemets", "2026-10-23 «report» note", "2026-11-02T09:00:00Z"),
      message("ellipsis", "2026-10-23 report… note", "2026-11-03T09:00:00Z"),
      message("slash", "2026-10-23 report/ note", "2026-11-04T09:00:00Z"),
      message("carbon", "2026-10-23 carbon copy", "2026-11-05T09:00:00Z"),
      message("censored", "2026-10-23 censored", "2026-11-06T09:00:00Z"),
      { ...message("fromDate", "no date in text", "2026-10-28T09:00:00Z"), from: "2026-10-23@example.com" },
    ])
    expect(store.search("2026-10-23 unique", 10).map((item) => item.id)).toEqual(["alice"])
    const all = store.search("2026-10-23", 20).map((item) => item.id)
    expect(all).not.toContain("zebra")
    expect(all).not.toContain("zone")
    expect(all).not.toContain("z10")
    expect(store.search("2026-10-23 10", 10).map((item) => item.id)).toEqual(["rT10", "t10"])
    expect(store.search('2026-10-23 "quarterly report"', 10).map((item) => item.id)).toEqual(["quote"])
    expect(store.search("2026-10-23 & report", 10).map((item) => item.id)).toEqual(["amp"])
    expect(store.search("2026-10-23 C#", 10).map((item) => item.id)).toEqual(["csharp"])
    expect(store.search("2026-10-23 5 items", 10).map((item) => item.id)).toEqual(["sp_num"])
    expect(store.search("2026-10-23 rep", 30).map((item) => item.id)).toContain("quote")
    expect(store.search("2026-10-23 O'Bri", 10).map((item) => item.id)).toEqual(["obrien"])
    expect(store.search("2026-10-23 report,", 30).map((item) => item.id)).toContain("quote")
    expect(store.search("2026-10-23 10:00 report", 10).map((item) => item.id)).toEqual(["rT10"])
    expect(store.search("2026-10-23 10 report", 10).map((item) => item.id)).toEqual(["rT10"])
    expect(store.search("2026-10-23 (report)", 30).map((item) => item.id)).toContain("quote")
    expect(store.search("2026-10-23 report.", 30).map((item) => item.id)).toContain("quote")
    expect(store.search("2026-10-23 R&D", 10).map((item) => item.id)).toEqual(["rdSpaced", "rd"])
    expect(store.search("2026-10-23 C++", 10).map((item) => item.id)).toEqual(["cppSpaced", "cpp"])
    expect(store.search("2026-10-23 C#", 10).map((item) => item.id)).toEqual(["csharp"])
    expect(store.search("2026-10-23 -report", 30).map((item) => item.id)).toContain("quote")
    expect(store.search("2026-10-23 ...report", 30).map((item) => item.id)).toContain("quote")
    expect(store.search("2026-10-23 «report»", 30).map((item) => item.id)).toContain("guillemets")
    expect(store.search("2026-10-23 report…", 30).map((item) => item.id)).toContain("ellipsis")
    expect(store.search("2026-10-23 report/", 30).map((item) => item.id)).toContain("slash")
    expect(store.search("2026-10-23 (C++)", 10).map((item) => item.id)).toEqual(["cppSpaced", "cpp"])
    expect(store.search("2026-10-23 C++.", 10).map((item) => item.id)).toEqual(["cppSpaced", "cpp"])
    expect(store.search("2026-10-23 C#,", 10).map((item) => item.id)).toEqual(["csharp"])
    expect(store.search("2026-10-23", 30).map((item) => item.id)).toContain("fromDate")
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("space h-time, seconds and wide punctuation gaps", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("hSpace", "2026-10-23 10h30", "2026-10-10T09:00:00Z"),
      message("hT", "2026-10-23T10h30", "2026-10-11T09:00:00Z"),
      message("secSpace", "2026-10-23 10:00:00", "2026-10-12T09:00:00Z"),
      message("secT", "2026-10-23T10:00:00", "2026-10-13T09:00:00Z"),
      message("rd3", "2026-10-23 R   &   D roadmap", "2026-10-14T09:00:00Z"),
      message("cpp3", "2026-10-23 C   +   + notes", "2026-10-15T09:00:00Z"),
    ])
    expect(store.search("2026-10-23 10h30", 10).map((item) => item.id)).toEqual(["hT", "hSpace"])
    expect(store.search("2026-10-23T10h30", 10).map((item) => item.id)).toEqual(["hT", "hSpace"])
    expect(store.search("2026-10-23T10:00:00", 10).map((item) => item.id)).toContain("secT")
    expect(store.search("2026-10-23 10:00:00", 10).map((item) => item.id)).toContain("secSpace")
    expect(store.search("2026-10-23 R&D", 10).map((item) => item.id)).toEqual(["rd3"])
    expect(store.search("2026-10-23 C++", 10).map((item) => item.id)).toEqual(["cpp3"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("bare hour after a date filters by hour", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("h10", "2026-10-23T10:00 report", "2026-10-10T09:00:00Z"),
      message("h03", "2026-10-23T03:10 report", "2026-10-11T09:00:00Z"),
      message("h09", "2026-10-23T09:00 report", "2026-10-12T09:00:00Z"),
      message("sp09", "2026-10-23 9:00 report", "2026-10-13T09:00:00Z"),
      message("price", "2026-10-23 price 10 usd", "2026-10-12T09:00:00Z"),
    ])
    expect(store.search("2026-10-23 10", 10).map((item) => item.id)).toEqual(["h10"])
    // A single-digit hour followed by text also filters by hour (09 vs 9).
    expect(
      store
        .search("2026-10-23 9 report", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["h09", "sp09"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("ambiguous count after a date also matches prose", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("prose", "2026-10-23 total 5 items", "2026-10-10T09:00:00Z"),
      message("time5", "2026-10-23 5 items", "2026-10-11T09:00:00Z"),
      message("t15", "2026-10-23T15:00 items", "2026-10-12T09:00:00Z"),
      message("h5only", "2026-10-23T05:00 report", "2026-10-13T09:00:00Z"),
    ])
    expect(
      store
        .search("2026-10-23 5 items", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["prose", "time5"])
    expect(store.search("2026-10-23 15 items", 10).map((item) => item.id)).toEqual(["t15"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("space-form times accept zone and fractional seconds", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("z", "2026-10-23T10:30Z", "2026-10-10T09:00:00Z"),
      message("off", "2026-10-23T10:30+02:00", "2026-10-11T09:00:00Z"),
      message("ms", "2026-10-23T10:30:15.000Z", "2026-10-12T09:00:00Z"),
      message("ms2", "2026-10-23T10:30:15.500Z", "2026-10-13T09:00:00Z"),
    ])
    expect(
      store
        .search("2026-10-23 10:30Z", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["ms", "ms2", "z"])
    expect(store.search("2026-10-23 10:30+02:00", 10).map((item) => item.id)).toEqual(["off"])
    expect(
      store
        .search("2026-10-23 10:30:15.000Z", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["ms", "ms2"])
    // The compact form accepts fractional seconds too.
    expect(
      store
        .search("2026-10-23T10:30:15.000Z", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["ms", "ms2"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("numeric-first terms match inside version tokens", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("v12", "2026-10-23 v1.2 release", "2026-10-10T09:00:00Z"),
      message("v123", "2026-10-23 v1.2.3 release", "2026-10-11T09:00:00Z"),
      message("num", "2026-10-23 1.2", "2026-10-12T09:00:00Z"),
      message("v112", "2026-10-23 11.2 value", "2026-10-13T09:00:00Z"),
      message("v1230", "2026-10-23 v1.2.30 release", "2026-10-14T09:00:00Z"),
    ])
    expect(
      store
        .search("2026-10-23 1.2", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["num", "v12", "v123", "v1230"])
    expect(store.search("2026-10-23 1.2.3", 10).map((item) => item.id)).toEqual(["v123"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("invalid minute/second forms are rejected", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("badMin", "2026-10-23T10:0", "2026-10-10T09:00:00Z"),
      message("badSec", "2026-10-23T10:00:60", "2026-10-11T09:00:00Z"),
    ])
    expect(store.search("2026-10-23", 10)).toEqual([])
    expect(store.search("2026-10-23T10:00", 10)).toEqual([])
    // The whitespace form validates seconds too: parity with the compact form.
    expect(store.search("2026-10-23 10:00:60", 10)).toEqual([])
    expect(store.search("2026-10-23T10:00:60", 10)).toEqual([])
    // A single-digit minute is malformed in both forms.
    expect(store.search("2026-10-23T10:0", 10)).toEqual([])
    expect(store.search("2026-10-23 10:0", 10)).toEqual([])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("one-digit seconds and a minute fraction are not times", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("secbad", "2026-10-23T10:00:0", "2026-10-10T09:00:00Z"),
      message("minfrac", "2026-10-23T24:00.500", "2026-10-11T09:00:00Z"),
      message("dblColon", "2026-10-23T10:00::0", "2026-10-12T09:00:00Z"),
      message("colonDot", "2026-10-23T10:00:.5", "2026-10-13T09:00:00Z"),
      message("minShortFrac", "2026-10-23T10:0.5", "2026-10-14T09:00:00Z"),
      message("secFrac", "2026-10-23T10:00:0.5", "2026-10-15T09:00:00Z"),
      message("spaceDbl", "2026-10-23 10:00::0 doc", "2026-10-16T09:00:00Z"),
      message("spaceColonDot", "2026-10-23 10:00:.5 doc", "2026-10-17T09:00:00Z"),
      message("spaceShort", "2026-10-23 10:00:0 doc", "2026-10-18T09:00:00Z"),
      message("spaceShortMin", "2026-10-23 10:0 note", "2026-10-19T09:00:00Z"),
    ])
    expect(store.search("2026-10-23", 10)).toEqual([])
    for (const query of [
      "2026-10-23T10:00:0",
      "2026-10-23T24:00.500",
      "2026-10-23T10:00::0",
      "2026-10-23T10:00:.5",
      "2026-10-23T10:00:0.5",
      "2026-10-23 10:0.5",
      "2026-10-23 24:00::0",
      "2026-10-23 10:00::0",
      "2026-10-23 10:00:.5",
      "2026-10-23 10:00:0",
      "2026-10-23 10:00::0,",
      "2026-10-23T10:00::0,",
      "2026-10-23 10:00:0 ,",
      "2026-10-23T10:00:0 ,",
      "2026-10-23 10:00:0,Z",
      "2026-10-23 10:00:0+03:00Z",
      "2026-10-23T10:00:0,Z",
      "2026-10-23 10:0",
    ]) {
      expect(store.search(query, 10)).toEqual([])
    }
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("punctuation after a minute-precision time is just punctuation", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("plain", "2026-10-23T10:00", "2026-10-10T09:00:00Z"),
      message("dotEnd", "2026-10-23T10:00. meeting notes", "2026-10-11T09:00:00Z"),
      message("colonText", "2026-10-23T10:00: agenda item", "2026-10-12T09:00:00Z"),
      message("dotNum", "2026-10-23T10:00. 42 items", "2026-10-13T09:00:00Z"),
      message("colonNum", "2026-10-23T10:00: 10 attendees", "2026-10-14T09:00:00Z"),
      message("dotYear", "2026-10-23T10:00. 2027 budget", "2026-10-15T09:00:00Z"),
      message("spaceDotNum", "2026-10-23 10:00. 42 items", "2026-10-16T09:00:00Z"),
      message("nl", "2026-10-23\n10:00 agenda", "2026-10-17T09:00:00Z"),
      message("tab", "2026-10-23\t10:00 agenda", "2026-10-18T09:00:00Z"),
      message("twoSpaces", "2026-10-23  10:00 agenda", "2026-10-19T09:00:00Z"),
      message("malformedNl", "2026-10-23\n10:00::0 agenda", "2026-10-20T09:00:00Z"),
      message("ampm", "2026-10-23 10:00am agenda", "2026-10-21T09:00:00Z"),
      message("utc", "2026-10-23 10:00UTC agenda", "2026-10-22T09:00:00Z"),
      message("ratio", "2026-10-23 1:2 ratio", "2026-10-23T09:00:00Z"),
      message("malComma", "2026-10-23 10:00::0, broken", "2026-10-24T09:00:00Z"),
      message("malZone", "2026-10-23 10:00:0Z agenda", "2026-10-25T09:00:00Z"),
      message("malOffset", "2026-10-23 10:00:0+03:00 agenda", "2026-10-26T09:00:00Z"),
      message("malCommaZone", "2026-10-23 10:00:0,Z broken", "2026-10-27T09:00:00Z"),
      message("malZoneOffset", "2026-10-23 10:00:0+03:00Z broken", "2026-10-28T09:00:00Z"),
    ])
    const expected = [
      "ampm",
      "colonNum",
      "colonText",
      "dotEnd",
      "dotNum",
      "dotYear",
      "nl",
      "plain",
      "ratio",
      "spaceDotNum",
      "tab",
      "twoSpaces",
      "utc",
    ]
    expect(
      store
        .search("2026-10-23", 30)
        .map((item) => item.id)
        .sort(),
    ).toEqual(expected)
    expect(
      store
        .search("2026-10-23T10:00", 30)
        .map((item) => item.id)
        .sort(),
    ).toEqual(expected.filter((id) => !["nl", "tab", "twoSpaces", "ampm", "utc", "ratio"].includes(id)))
    // A ratio is not a time, so a date+ratio query finds the prose.
    expect(store.search("2026-10-23 1:2", 30).map((item) => item.id)).toEqual(["ratio"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("a malformed time inside date+text stays textual", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("textMin", "2026-10-23 report T10:0 note", "2026-10-10T09:00:00Z"),
      message("badReport", "2026-10-23T10:00:0 badliteral", "2026-10-11T09:00:00Z"),
    ])
    expect(store.search("2026-10-23 report T10:0", 10).map((item) => item.id)).toEqual(["textMin"])
    expect(store.search("2026-10-23T10:00:0 badliteral", 10).map((item) => item.id)).toEqual(["badReport"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("ISO end-of-day 24:00 matches its date", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("t24", "2026-10-23T24:00", "2026-10-10T09:00:00Z"),
      message("t2430", "2026-10-23T24:30", "2026-10-11T09:00:00Z"),
      message("t24frac", "2026-10-23T24:00:00.500Z", "2026-10-12T09:00:00Z"),
      message("bare24", "2026-10-23T24", "2026-10-13T09:00:00Z"),
    ])
    expect(store.search("2026-10-23", 10).map((item) => item.id)).toEqual(["t24"])
    expect(store.search("2026-10-23T24:00", 10).map((item) => item.id)).toEqual(["t24"])
    // 24:30 and a non-zero fraction are not valid ISO times; a bare hour is not 24:00.
    expect(store.search("2026-10-23T24:30", 10)).toEqual([])
    expect(store.search("2026-10-23T24:00:00.500Z", 10)).toEqual([])
    expect(store.search("2026-10-23T24", 10)).toEqual([])
    // A non-finite limit must not return everything.
    expect(store.search("2026-10-23", Number.NaN)).toEqual([])
    expect(store.search("2026-10-23", undefined as unknown as number)).toEqual([])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("seconds are compared in both forms", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("s15", "2026-10-23T10:00:15", "2026-10-10T09:00:00Z"),
      message("s30", "2026-10-23 10:00:30", "2026-10-11T09:00:00Z"),
      message("z30", "2026-10-23T10:00:30Z", "2026-10-14T09:00:00Z"),
      message("off30", "2026-10-23T10:00:30+03:00", "2026-10-15T09:00:00Z"),
      message("ztrap", "2026-10-23T09:00 start, literal 10:00:30Z in notes", "2026-10-16T09:00:00Z"),
      message("offtrap", "2026-10-23T09:00 start, literal 10:00:30+03:00 in notes", "2026-10-17T09:00:00Z"),
      message("plain", "2026-10-23T10:00", "2026-10-12T09:00:00Z"),
      // A literal time in prose must not satisfy a time filter (discriminates text fallback).
      message("literal", "2026-10-23 09:00 start, literal 10:00:30 in notes", "2026-10-13T09:00:00Z"),
    ])
    expect(store.search("2026-10-23T10:00:15", 10).map((item) => item.id)).toEqual(["s15"])
    expect(store.search("2026-10-23 10:00:15", 10).map((item) => item.id)).toEqual(["s15"])
    // Sentence punctuation after a valid time is not a text query.
    expect(
      store
        .search("2026-10-23 10:00:30,", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["off30", "s30", "z30"])
    expect(
      store
        .search("2026-10-23 10:00:30.", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["off30", "s30", "z30"])
    expect(
      store
        .search("2026-10-23 10:00:30 ,", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["off30", "s30", "z30"])
    expect(store.search("2026-10-23T10:00:15,", 10).map((item) => item.id)).toEqual(["s15"])
    expect(store.search("2026-10-23T10:00:15 ,", 10).map((item) => item.id)).toEqual(["s15"])
    expect(store.search("2026-10-23T10:00:30Z,", 10).map((item) => item.id)).toEqual(["z30"])
    expect(store.search("2026-10-23T10:00:30+03:00,", 10).map((item) => item.id)).toEqual(["off30"])
    // Zone traps in prose must not satisfy the time filter (text fallback would include them).
    expect(store.search("2026-10-23 10:00:30Z,", 10).map((item) => item.id)).toEqual(["z30"])
    expect(store.search("2026-10-23 10:00:30+03:00,", 10).map((item) => item.id)).toEqual(["off30"])
    expect(
      store
        .search("2026-10-23 10:00", 10)
        .map((item) => item.id)
        .sort(),
    ).toEqual(["off30", "plain", "s15", "s30", "z30"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("mixed terms keep their symbols adjacent", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("cpp", "2026-10-23 C++ notes", "2026-10-10T09:00:00Z"),
      message("cppSpaced", "2026-10-23 C + + notes", "2026-10-11T09:00:00Z"),
      message("cpp11", "2026-10-23 C++11 notes", "2026-10-12T09:00:00Z"),
      message("cpp11Spaced", "2026-10-23 C + + 11 notes", "2026-10-13T09:00:00Z"),
      message("csharpPlus", "2026-10-23 C# + notes", "2026-10-14T09:00:00Z"),
      message("cplusD", "2026-10-23 C + D notes", "2026-10-15T09:00:00Z"),
      message("rd", "2026-10-23 R&D roadmap", "2026-10-16T09:00:00Z"),
      message("rdSpaced", "2026-10-23 R & D roadmap", "2026-10-17T09:00:00Z"),
      message("rdPlain", "2026-10-23 R D roadmap", "2026-10-18T09:00:00Z"),
      message("email", "2026-10-23 e-mail support", "2026-10-19T09:00:00Z"),
      message("emailSpaced", "2026-10-23 e mailserver", "2026-10-20T09:00:00Z"),
    ])
    const ids = (query: string): string[] =>
      store
        .search(query, 20)
        .map((item) => item.id)
        .sort()
    expect(ids("2026-10-23 C++")).toEqual(["cpp", "cpp11", "cpp11Spaced", "cppSpaced"])
    expect(ids("2026-10-23 C++11")).toEqual(["cpp11", "cpp11Spaced"])
    expect(ids("2026-10-23 R&D")).toEqual(["rd", "rdSpaced"])
    expect(ids("2026-10-23 e-mail")).toEqual(["email"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("date scan stays within a generous budget on a larger index", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    const rows = Array.from({ length: 5000 }, (_, index) => ({
      ...message(
        `m${index}`,
        `2026-10-23 report ${index}`,
        `2026-10-${String(10 + (index % 18)).padStart(2, "0")}T09:00:00Z`,
      ),
    }))
    store.upsertMessages("wk:inbox", rows)
    const timeOf = (action: () => void): number => {
      const started = performance.now()
      action()
      return performance.now() - started
    }
    expect(store.search("2026-10-23", 20)).toHaveLength(20)
    // Median of three runs: a single GC pause must not fail the catastrophe cap.
    const denseMs =
      [0, 1, 2].map(() => timeOf(() => store.search("2026-10-23", 20))).sort((left, right) => left - right)[1] ?? 0
    const sparseStarted = performance.now()
    expect(store.search("2026-12-31", 20)).toHaveLength(0)
    const sparseMs = performance.now() - sparseStarted
    // Early exit must not be slower than a full scan; absolute CI speed cancels out.
    expect(denseMs).toBeLessThanOrEqual(sparseMs + 5)
    // Catastrophe cap: a synchronous date scan must never block for long.
    expect(denseMs).toBeLessThan(10)
    // Normalization must stay linear: 64 KB costs at most a small multiple of 4 KB.
    // On the quadratic revision this ratio is ~250x (6 s vs 25 ms).
    const poison4 = `2026-10-23 x${",Z".repeat(2000)}`
    const poison64 = `2026-10-23 x${",Z".repeat(32000)}`
    store.upsertMessages("wk:inbox", [{ ...message("poison4", poison4, "2026-12-31T09:00:00Z") }])
    const scan4 = timeOf(() => store.search("2026-10-23", 20))
    const query4 = timeOf(() => store.search(poison4, 20))
    store.upsertMessages("wk:inbox", [{ ...message("poison64", poison64, "2026-12-31T10:00:00Z") }])
    const poisoned = store.search("2026-10-23", 20)
    expect(poisoned[0]?.id).toBe("poison64")
    const scan64 = timeOf(() => store.search("2026-10-23", 20))
    const query64 = timeOf(() => store.search(poison64, 20))
    expect(scan64).toBeLessThanOrEqual(scan4 * 4 + 10)
    expect(query64).toBeLessThanOrEqual(query4 * 3 + 20)
    // Catastrophe caps: the quadratic revision took seconds here.
    expect(scan64).toBeLessThan(150)
    expect(query64).toBeLessThan(150)
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("a long punctuation needle is rejected without throw", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [message("p", `2026-10-23 ${"!-".repeat(300)}`, "2026-10-10T09:00:00Z")])
    // 300 '!' exceed the 256-char cap, so the linear `includes` path is used: the
    // symbols are not contiguous in the text, hence no match.
    expect(store.search(`2026-10-23 ${"!".repeat(300)}`, 5)).toEqual([])
    expect(store.search(`2026-10-23 ${"!".repeat(30000)}`, 5)).toEqual([])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("a single-digit ISO hour still matches the date", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [message("single", "2026-10-23T3:00:00Z meeting", "2026-10-18T09:00:00Z")])
    expect(store.search("2026-10-23", 10).map((item) => item.id)).toEqual(["single"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("a date does not match a longer numeric suffix", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("exact", "2026-10-23 report", "2026-10-16T09:00:00Z"),
      message("iso", "2026-10-23T10:00 meeting", "2026-10-17T09:00:00Z"),
      message("long-suffix", "units 2026 10 2345 total", "2026-10-24T09:00:00Z"),
      message("txn", "order 2026-10-23TXN-9", "2026-10-25T09:00:00Z"),
      message("text", "note 2026-10-23text", "2026-10-26T09:00:00Z"),
      message("t30", "invalid 2026-10-23T30:00", "2026-10-27T09:00:00Z"),
      message("t99", "invalid 2026-10-23T99:00", "2026-10-28T09:00:00Z"),
      message("t3text", "invalid 2026-10-23T3text", "2026-10-29T09:00:00Z"),
    ])
    expect(store.search("2026-10-23", 10).map((item) => item.id)).toEqual(["iso", "exact"])
    expect(store.search("2026-10-23", 1).map((item) => item.id)).toEqual(["iso"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("an ISO timestamp matches the date phrase", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")
    store.upsertMessages("wk:inbox", [
      message("exact", "2026-10-23 report", "2026-10-16T09:00:00Z"),
      message("iso", "2026-10-23T10:00 meeting", "2026-10-24T09:00:00Z"),
    ])
    expect(store.search("2026-10-23", 10).map((item) => item.id)).toEqual(["iso", "exact"])
    expect(store.search("2026-10-23", 1).map((item) => item.id)).toEqual(["iso"])
    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("applies read flags", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [
      message("1", "One", "2026-10-23T09:41:32Z"),
      message("2", "Two", "2026-10-22T09:41:32Z"),
    ])
    expect(store.getMessage("1")?.isRead).toBe(false)

    store.markRead(["1", "2"], true)
    expect(store.getMessage("1")?.isRead).toBe(true)
    expect(store.getMessage("2")?.isRead).toBe(true)

    store.markRead(["1"], false)
    expect(store.getMessage("1")?.isRead).toBe(false)
    expect(store.getMessage("2")?.isRead).toBe(true)

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("stores CC recipients and can refresh them after a bind", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [{ ...message("1", "One", "2026-10-23T09:41:32Z"), cc: ["cc@example.com"] }])
    expect(store.getMessage("1")?.cc).toEqual(["cc@example.com"])

    store.updateRecipients("1", ["to@example.com"], ["cc2@example.com", "cc3@example.com"])
    const detail = store.getMessage("1")
    expect(detail?.to).toEqual(["to@example.com"])
    expect(detail?.cc).toEqual(["cc2@example.com", "cc3@example.com"])

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("an empty recipient list is stored as known and survives a header-only upsert", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [{ ...message("1", "One", "2026-10-23T09:41:32Z"), to: [] }])
    expect(store.getMessage("1")?.recipientsKnown).toBe(false)

    store.updateRecipients("1", [], [])
    expect(store.getMessage("1")?.recipientsKnown).toBe(true)
    expect(store.getMessage("1")?.to).toEqual([])

    // Sync payloads carry no recipients at all: the "known empty" flag must not be erased.
    store.upsertMessages("wk:inbox", [{ ...message("1", "One", "2026-10-23T09:41:32Z"), to: [] }])
    expect(store.getMessage("1")?.recipientsKnown).toBe(true)

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("prune drops bodies that have no message row", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.upsertMessages("wk:inbox", [message("1", "One", "2026-10-23T09:41:32Z")])
    store.putBody("1", "body", "text", false)
    // Orphan left behind by an older version (before putBody refused unindexed messages).
    const file = path.join(config.dataDir, "mail.db")
    const db = new Database(file)
    db.run("insert into bodies (message_id, body, body_type, truncated, fetched_ts) values (?, ?, ?, 0, ?)", [
      "ghost",
      "orphan",
      "text",
      Date.now(),
    ])
    db.close()

    store.prune(100, 365)

    const check = new Database(file)
    const rows = check.query("select message_id from bodies order by message_id").all() as Array<{ message_id: string }>
    check.close()
    expect(rows.map((row) => row.message_id)).toEqual(["1"])
    expect(store.getMessage("1")?.body).toBe("body")

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })

  test("clears sync state", () => {
    const config = baseConfig()
    const store = openStore(config)
    if (!store) throw new Error("store expected")

    store.setSyncState("wk:inbox", "token-1")
    expect(store.getSyncState("wk:inbox")?.token).toBe("token-1")

    store.clearSyncState("wk:inbox")
    expect(store.getSyncState("wk:inbox")).toBeUndefined()

    store.close()
    rmSync(config.dataDir, { recursive: true, force: true })
  })
})

describe("MailService degradation", () => {
  test("keeps serving EWS when the local index cannot be opened", () => {
    const dir = mkdtempSync(path.join(tmpdir(), "mail-degrade-"))
    const blocker = path.join(dir, "blocked")
    writeFileSync(blocker, "not a directory")

    const service = new MailService([{ ...baseConfig(), dataDir: blocker }])
    expect(service.ids()).toEqual(["default"])
    service.close()

    rmSync(dir, { recursive: true, force: true })
  })
})
