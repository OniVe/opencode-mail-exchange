import { AsyncLocalStorage } from "node:async_hooks"
import { sanitizeText } from "./attachments"
import type { MailService } from "./service"
import type { ForwardMessage, MailBackend, OutgoingMessage } from "./types"

const json = (value: unknown): string => JSON.stringify(value, null, 2)

const textOf = (value: unknown): string | undefined =>
  typeof value === "string" && value.trim() !== "" ? value.trim() : undefined

/**
 * EWS errors arrive as `ServiceResponseException` (`Message`/`ErrorCode`, HTTP status on
 * `response`), plain `Error`, or anything else. Surface message + code only — never a stack trace.
 */
const describeError = (error: unknown): string => {
  const typed = (error ?? {}) as {
    message?: unknown
    Message?: unknown
    HttpStatusCode?: unknown
    status?: unknown
    ErrorCode?: unknown
    code?: unknown
    response?: { HttpStatusCode?: unknown; status?: unknown; ErrorCode?: unknown }
  }
  const status = [typed.HttpStatusCode, typed.status, typed.response?.HttpStatusCode, typed.response?.status].find(
    (candidate): candidate is number => typeof candidate === "number",
  )
  if (status === 413)
    return "attachment too large (HTTP 413: request exceeded the EWS/IIS limit, ~40 MB per attachment)"
  const rawCode = typed.ErrorCode ?? typed.response?.ErrorCode
  const rawCodeText = textOf(typed.code) ?? (typeof rawCode === "number" ? `ErrorCode ${rawCode}` : textOf(rawCode))
  const code = rawCodeText ? [...sanitizeText(rawCodeText)].slice(0, 80).join("") : undefined
  const raw =
    textOf(typed.Message) ??
    textOf(typed.message) ??
    (error instanceof Error ? error.message : typeof error === "string" ? error : "")
  // Some library errors carry a stack in `message`/String(); never leak paths, frames or control chars.
  const cleaned = sanitizeText(raw.split(/\r?\n/)[0] ?? "")
    .replace(/\s+/g, " ")
    .trim()
  // Slice by Unicode code points so a surrogate pair is never split.
  const message = [...cleaned].slice(0, 500).join("") || "EWS error"
  return code ? `${message} (${code})` : message
}

const failure = (error: unknown): { content: string; metadata: { error: true } } => ({
  content: `ERROR: ${describeError(error)}`,
  metadata: { error: true },
})

/** Tool schemas advertise ranges, but models send anything: clamp server-side too. */
const clampInt = (value: unknown, fallback: number, min: number, max: number): number => {
  const n = typeof value === "number" ? value : typeof value === "string" ? Number(value) : Number.NaN
  if (!Number.isFinite(n)) return fallback
  return Math.min(Math.max(Math.trunc(n), min), max)
}

const accountField = {
  type: "string",
  description: "Account id (see mail_accounts); default is the first configured account",
} as const

const attachmentSchema = {
  type: "object",
  properties: {
    name: { type: "string", description: "File name with extension" },
    contentBase64: { type: "string", description: "Base64-encoded file content (max ~40 MB decoded)" },
    contentId: {
      type: "string",
      description: "Content-ID for inline images, referenced as cid:<contentId> in an HTML body",
    },
    isInline: { type: "boolean", description: "Mark as inline (referenced by cid:, hidden from the attachment list)" },
  },
  required: ["name", "contentBase64"],
  additionalProperties: false,
} as const

const outgoingSchema = {
  type: "object",
  properties: {
    account: accountField,
    to: { type: "array", items: { type: "string" }, minItems: 1, description: "Recipient addresses" },
    cc: { type: "array", items: { type: "string" }, description: "CC addresses" },
    bcc: { type: "array", items: { type: "string" }, description: "BCC addresses (hidden from other recipients)" },
    subject: { type: "string", maxLength: 512 },
    body: { type: "string", maxLength: 1_000_000 },
    bodyType: { type: "string", enum: ["text", "html"], description: "Body format, default text" },
    attachments: { type: "array", items: attachmentSchema, maxItems: 10 },
    attachmentPaths: {
      type: "array",
      items: { type: "string", maxLength: 4096 },
      maxItems: 10,
      description:
        "local files to attach; must be under dataDir/attachmentRoots; max 40 MB each (10 files total with `attachments`)",
    },
    inReplyTo: {
      type: "string",
      maxLength: 998,
      description: "RFC 5322 Message-ID, на который отвечаем; используйте replyToId, если исходное письмо есть в ящике",
    },
    references: {
      type: "array",
      items: { type: "string", maxLength: 998 },
      maxItems: 100,
      description: "Message-ID предков, старые первыми",
    },
    replyToId: {
      type: "string",
      maxLength: 2048,
      description:
        "EWS id исходного письма из mail_list/mail_get: заполняет In-Reply-To/References и добавляет Re:, если нужно; не сочетать с inReplyTo/references",
    },
  },
  required: ["to", "subject", "body"],
  additionalProperties: false,
} as const

const forwardSchema = {
  type: "object",
  properties: {
    account: accountField,
    id: {
      type: "string",
      minLength: 1,
      maxLength: 2048,
      description: "EWS item id of the source message from mail_list/mail_get",
    },
    to: { type: "array", items: { type: "string" }, minItems: 1, description: "Recipient addresses" },
    cc: { type: "array", items: { type: "string" }, description: "CC addresses" },
    bcc: { type: "array", items: { type: "string" }, description: "BCC addresses (hidden from other recipients)" },
    subject: {
      type: "string",
      maxLength: 512,
      description: "Forward subject; default is `Fwd: <original subject>`",
    },
    bodyPrefix: {
      type: "string",
      maxLength: 1_000_000,
      description: "Text inserted above the quoted original",
    },
    bodyPrefixType: { type: "string", enum: ["text", "html"], description: "Prefix format, default text" },
    thread: {
      type: "string",
      enum: ["keep", "new"],
      description: "keep (default) preserves the source conversation; new clears In-Reply-To/References before sending",
    },
    saveCopy: { type: "boolean", description: "Save a copy in Sent Items (SendAndSaveCopy); default true" },
  },
  required: ["id", "to"],
  additionalProperties: false,
} as const

type AccountInput = { account?: string }

/** Set per tool call so `run` can hand `context.signal` to the EWS layer. */
const currentSignal = new AsyncLocalStorage<AbortSignal | undefined>()

export async function registerTools(
  ctx: import("@opencode/plugin").Plugin.Context,
  service: MailService,
): Promise<Awaited<ReturnType<import("@opencode/plugin").Plugin.Context["tool"]["transform"]>>> {
  const run = <T>(input: AccountInput, action: (backend: MailBackend) => Promise<T>) =>
    service.run(input.account, action, currentSignal.getStore())
  // Global tool visibility: false = direct calls, true = only via Code Mode `execute`.
  const codemode = service.config().codemode

  const registration = await ctx.tool.transform((tools) => {
    tools.namespace({ name: "mail", description: "Exchange mailbox, calendar and contacts (EWS)" })

    // Wrap every executor so `run` can see the tool-call AbortSignal.
    type ToolLike = {
      [key: string]: unknown
      execute: (input: unknown, context?: { signal?: AbortSignal }) => Promise<unknown>
    }
    const add = (tool: ToolLike): void => {
      tools.add({
        ...tool,
        execute: (input: unknown, context?: { signal?: AbortSignal }) =>
          currentSignal.run(context?.signal, () => tool.execute(input, context)),
      } as never)
    }

    add({
      name: "accounts",
      description: "List configured mailbox accounts. Use the id in the `account` argument of other mail tools.",
      input: { type: "object", properties: {}, additionalProperties: false },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async () => ({
        content: json(
          service.accounts.map((account) => ({
            id: account.id,
            address: account.selfAddress,
            ewsUrl: account.ewsUrl,
            storage: account.storage,
          })),
        ),
      }),
    })

    add({
      name: "folders",
      description: "List mailbox folders with unread and total counts.",
      input: { type: "object", properties: { account: accountField }, additionalProperties: false },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async (input) => {
        try {
          return { content: json(await run(input as AccountInput, (backend) => backend.listFolders())) }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "list",
      description:
        "List recent messages in a folder (metadata incl. size in bytes and attachmentCount when known, newest first). Folder accepts inbox/sent/drafts/deleted or a display name; default inbox.",
      input: {
        type: "object",
        properties: {
          account: accountField,
          folder: { type: "string", description: "Folder name, default inbox" },
          limit: { type: "integer", minimum: 1, maximum: 100, description: "Page size, default 20" },
          offset: { type: "integer", minimum: 0, description: "Offset for paging" },
        },
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async (input) => {
        const typed = input as AccountInput & { folder?: string; limit?: number; offset?: number }
        try {
          return {
            content: json(
              await run(typed, (backend) =>
                backend.listMessages({
                  folder: typed.folder,
                  limit: clampInt(typed.limit, 20, 1, 100),
                  offset: clampInt(typed.offset, 0, 0, 1_000_000),
                }),
              ),
            ),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "search",
      description:
        "Search messages by text (local FTS index when available, otherwise EWS subject/body search); same metadata as mail_list.",
      input: {
        type: "object",
        properties: {
          account: accountField,
          query: { type: "string", minLength: 1, maxLength: 512 },
          limit: { type: "integer", minimum: 1, maximum: 50, description: "Default 20" },
        },
        required: ["query"],
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async (input) => {
        const typed = input as AccountInput & { query: string; limit?: number }
        try {
          // Schema advertises maxLength, but execute receives a cast: enforce it here too.
          if (typeof typed.query !== "string") throw new Error("query must be a string")
          if (typed.query.length > 512) throw new Error("query is too long (max 512 characters)")
          return {
            content: json(
              await run(typed, (backend) =>
                backend.searchMessages({ query: typed.query, limit: clampInt(typed.limit, 20, 1, 50) }),
              ),
            ),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "get",
      description:
        "Read one message by id, including the body (truncated), size in bytes and attachment count when known.",
      input: {
        type: "object",
        properties: {
          account: accountField,
          id: { type: "string", minLength: 1, maxLength: 2048, description: "EWS item id from mail_list/mail_search" },
        },
        required: ["id"],
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async (input) => {
        const typed = input as AccountInput & { id: string }
        try {
          return { content: json(await run(typed, (backend) => backend.getMessage({ id: typed.id }))) }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "read_attachment",
      description:
        "List attachments of one message, or read an attachment as text. Without attachmentId/index returns the attachment metadata list; with index (position in the current list) or attachmentId extracts text from .doc/.docx, .xls/.xlsx, .pdf or plain text. For Excel, pass sheet (name or 1-based index) to extract one worksheet fully. Scanned PDFs are not OCRed; use attachmentId for stable re-reads.",
      input: {
        type: "object",
        properties: {
          account: accountField,
          messageId: {
            type: "string",
            minLength: 1,
            maxLength: 2048,
            description: "EWS item id from mail_list/mail_search",
          },
          attachmentId: {
            type: "string",
            minLength: 1,
            maxLength: 8192,
            description: "Attachment id from the metadata list (alternative to index)",
          },
          index: {
            type: "integer",
            minimum: 0,
            maximum: 999,
            description: "Zero-based position in the current attachment list (use attachmentId for stable re-reads)",
          },
          maxChars: {
            type: "integer",
            minimum: 1000,
            maximum: 1000000,
            description: "Maximum extracted text length in characters (default 100000)",
          },
          sheet: {
            type: "string",
            minLength: 1,
            maxLength: 200,
            description: "Excel only: worksheet name or 1-based index to extract instead of all sheets",
          },
        },
        required: ["messageId"],
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async (input) => {
        const typed = input as AccountInput & {
          messageId?: unknown
          attachmentId?: unknown
          index?: unknown
          maxChars?: unknown
          sheet?: unknown
        }
        try {
          if (typeof typed.messageId !== "string" || typed.messageId.trim() === "") {
            throw new Error("messageId must be a non-empty string")
          }
          const messageId = typed.messageId
          const attachmentId =
            typeof typed.attachmentId === "string" && typed.attachmentId.trim() !== "" ? typed.attachmentId : undefined
          if (typed.attachmentId !== undefined && attachmentId === undefined) {
            throw new Error("attachmentId must be a non-empty string")
          }
          const hasIndex = typed.index !== undefined
          if (attachmentId && hasIndex) throw new Error("provide either attachmentId or index, not both")
          if (!attachmentId && !hasIndex) {
            return { content: json(await run(typed, (backend) => backend.listAttachments({ id: messageId }))) }
          }
          let index: number | undefined
          if (hasIndex) {
            const value =
              typeof typed.index === "number"
                ? typed.index
                : typeof typed.index === "string"
                  ? Number(typed.index)
                  : Number.NaN
            if (!Number.isInteger(value) || value < 0 || value > 999) {
              throw new Error("index must be an integer from 0 to 999")
            }
            index = value
          }
          const maxChars = clampInt(typed.maxChars, 100_000, 1_000, 1_000_000)
          const sheet =
            typeof typed.sheet === "string" && typed.sheet.trim() !== "" ? typed.sheet.trim().slice(0, 200) : undefined
          if (typed.sheet !== undefined && sheet === undefined) throw new Error("sheet must be a non-empty string")
          return {
            content: json(
              await run(typed, (backend) =>
                backend.readAttachment({
                  id: messageId,
                  attachmentId,
                  index,
                  maxChars,
                  sheet,
                  signal: currentSignal.getStore(),
                }),
              ),
            ),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "save_attachment",
      description:
        "Download one file attachment from a message to the plugin data directory and return its absolute path, size and sha256. Use this when the agent needs the original file (for example, to parse a large Excel workbook with its own code). Only file attachments; max 20 MiB.",
      input: {
        type: "object",
        properties: {
          account: accountField,
          messageId: {
            type: "string",
            minLength: 1,
            maxLength: 2048,
            description: "EWS item id from mail_list/mail_search",
          },
          attachmentId: {
            type: "string",
            minLength: 1,
            maxLength: 8192,
            description: "Attachment id from the metadata list (alternative to index)",
          },
          index: {
            type: "integer",
            minimum: 0,
            maximum: 999,
            description: "Zero-based position in the current attachment list",
          },
        },
        required: ["messageId"],
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async (input) => {
        const typed = input as AccountInput & {
          messageId?: unknown
          attachmentId?: unknown
          index?: unknown
        }
        try {
          if (typeof typed.messageId !== "string" || typed.messageId.trim() === "") {
            throw new Error("messageId must be a non-empty string")
          }
          const messageId = typed.messageId
          const attachmentId =
            typeof typed.attachmentId === "string" && typed.attachmentId.trim() !== "" ? typed.attachmentId : undefined
          if (typed.attachmentId !== undefined && attachmentId === undefined) {
            throw new Error("attachmentId must be a non-empty string")
          }
          const hasIndex = typed.index !== undefined
          if (attachmentId && hasIndex) throw new Error("provide either attachmentId or index, not both")
          if (!attachmentId && !hasIndex) throw new Error("provide either attachmentId or index")
          let index: number | undefined
          if (hasIndex) {
            const value =
              typeof typed.index === "number"
                ? typed.index
                : typeof typed.index === "string"
                  ? Number(typed.index)
                  : Number.NaN
            if (!Number.isInteger(value) || value < 0 || value > 999) {
              throw new Error("index must be an integer from 0 to 999")
            }
            index = value
          }
          return {
            content: json(
              await run(typed, (backend) =>
                backend.saveAttachment({ id: messageId, attachmentId, index, signal: currentSignal.getStore() }),
              ),
            ),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "delete",
      description:
        "Delete mail items by id. Soft by default (move to Deleted Items; the old id becomes invalid, run mail_sync for deleted before re-listing); hard=true permanently deletes them. Ids go to EWS DeleteItem, so pass only mail ids (a meeting id would be deleted with SendToNone).",
      input: {
        type: "object",
        properties: {
          account: accountField,
          ids: {
            type: "array",
            items: { type: "string", minLength: 1, maxLength: 2048 },
            minItems: 1,
            maxItems: 100,
            description: "EWS item ids from mail_list/mail_search/mail_get",
          },
          hard: {
            type: "boolean",
            description: "Permanently delete instead of moving to Deleted Items (irreversible)",
          },
        },
        required: ["ids"],
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.delete" },
      execute: async (input) => {
        const typed = input as AccountInput & { ids: string[]; hard?: boolean }
        try {
          if (!Array.isArray(typed.ids) || typed.ids.length === 0 || typed.ids.length > 100) {
            throw new Error("ids must be an array of 1..100 item ids")
          }
          return {
            content: json(await run(typed, (backend) => backend.deleteMessages({ ids: typed.ids, hard: typed.hard }))),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "empty_deleted",
      description:
        "Permanently empty the top-level items of Deleted Items (subfolders remain). Irreversible; requires confirm: true. Use only after an explicit user confirmation.",
      input: {
        type: "object",
        properties: {
          account: accountField,
          confirm: {
            type: "boolean",
            description:
              "Must be true: this permanently deletes every top-level item in Deleted Items (subfolders remain)",
          },
        },
        required: ["confirm"],
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.delete" },
      execute: async (input) => {
        const typed = input as AccountInput & { confirm?: boolean }
        try {
          if (typed.confirm !== true) throw new Error("confirm: true is required to empty Deleted Items")
          return { content: json(await run(typed, (backend) => backend.emptyDeleted())) }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "sync",
      description: "Refresh the local index for a mail folder (inbox/sent/drafts/deleted) using EWS SyncFolderItems.",
      input: {
        type: "object",
        properties: { account: accountField, folder: { type: "string", description: "Default inbox" } },
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async (input) => {
        const typed = input as AccountInput & { folder?: string }
        try {
          return { content: json(await run(typed, (backend) => backend.syncFolder(typed.folder ?? "inbox"))) }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "draft",
      description:
        "Create a draft (does not send). Pass replyToId (EWS id from mail_list/mail_get) to keep the thread and add Re:, or explicit inReplyTo/references (RFC 5322 Message-IDs). Use this when the user has not explicitly confirmed sending.",
      input: outgoingSchema,
      options: { namespace: "mail", codemode, permission: "mail.draft" },
      execute: async (input) => {
        try {
          return {
            content: json(await run(input as AccountInput, (backend) => backend.saveDraft(input as OutgoingMessage))),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "send",
      description:
        "Send an email immediately. Requires the `mail.send` permission to be allowed by the user's rules. A copy is kept in Sent Items by default (EWS SendAndSaveCopy); set saveCopy: false to send without a copy. Pass replyToId (EWS id from mail_list/mail_get) to keep the thread and add Re:, or explicit inReplyTo/references (RFC 5322 Message-IDs).",
      input: {
        ...outgoingSchema,
        properties: {
          ...outgoingSchema.properties,
          saveCopy: {
            type: "boolean",
            description: "Save a copy in Sent Items (SendAndSaveCopy); default true",
          },
        },
      },
      options: { namespace: "mail", codemode, permission: "mail.send" },
      execute: async (input) => {
        const typed = input as AccountInput & OutgoingMessage
        try {
          // Inside try: a misconfigured account should be an ERROR result, not a thrown tool.
          if (!service.config(typed.account).allowSend) {
            return { content: "ERROR: sending is disabled (allowSend=false)", metadata: { error: true } }
          }
          const requested = (typed as { saveCopy?: unknown }).saveCopy
          if (requested !== undefined && typeof requested !== "boolean") {
            throw new Error("saveCopy must be a boolean")
          }
          const saveCopy = requested !== false
          return {
            content: json(await run(typed, (backend) => backend.send({ ...typed, saveCopy }))),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "forward",
      description:
        "Forward an email immediately, preserving the original body and attachments (server-side EWS forward). `bodyPrefix` is prepended above the quoted original. `thread` defaults to keep (preserve the source conversation); new saves a draft, clears In-Reply-To/References, verifies the server cleared them, then sends. Requires the `mail.send` permission. A copy is kept in Sent Items by default (SendAndSaveCopy); set saveCopy: false to send without a copy.",
      input: forwardSchema,
      options: { namespace: "mail", codemode, permission: "mail.send" },
      execute: async (input) => {
        const typed = input as AccountInput & ForwardMessage
        try {
          // Inside try: a misconfigured account should be an ERROR result, not a thrown tool.
          if (!service.config(typed.account).allowSend) {
            return { content: "ERROR: sending is disabled (allowSend=false)", metadata: { error: true } }
          }
          const requested = (typed as { saveCopy?: unknown }).saveCopy
          if (requested !== undefined && typeof requested !== "boolean") {
            throw new Error("saveCopy must be a boolean")
          }
          const saveCopy = requested !== false
          return {
            content: json(await run(typed, (backend) => backend.forward({ ...typed, saveCopy }))),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "calendar",
      description:
        "List calendar events in a time range (ISO 8601). Default range: now .. +14 days. Use ISO timestamps with explicit offsets.",
      input: {
        type: "object",
        properties: {
          account: accountField,
          from: { type: "string", description: "ISO start, default now" },
          to: { type: "string", description: "ISO end, default +14 days" },
          limit: { type: "integer", minimum: 1, maximum: 200, description: "Default 50" },
        },
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async (input) => {
        const typed = input as AccountInput & { from?: string; to?: string; limit?: number }
        try {
          return {
            content: json(
              await run(typed, (backend) =>
                backend.listCalendar({
                  from: typed.from,
                  to: typed.to,
                  limit: clampInt(typed.limit, 50, 1, 200),
                }),
              ),
            ),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })

    add({
      name: "contacts",
      description: "List or filter contacts from the mailbox Contacts folder.",
      input: {
        type: "object",
        properties: {
          account: accountField,
          query: { type: "string", description: "Substring of display name or email" },
          limit: { type: "integer", minimum: 1, maximum: 200, description: "Default 50" },
        },
        additionalProperties: false,
      },
      options: { namespace: "mail", codemode, permission: "mail.read" },
      execute: async (input) => {
        const typed = input as AccountInput & { query?: string; limit?: number }
        try {
          return {
            content: json(
              await run(typed, (backend) =>
                backend.listContacts({ query: typed.query, limit: clampInt(typed.limit, 50, 1, 200) }),
              ),
            ),
          }
        } catch (error) {
          return failure(error)
        }
      },
    })
  })

  return registration
}
