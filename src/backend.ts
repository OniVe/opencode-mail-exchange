import { createHash } from "node:crypto"
import { mkdir, readFile, realpath, stat, writeFile } from "node:fs/promises"
import path from "node:path"
import {
  AffectedTaskOccurrence,
  type Attachment,
  BasePropertySet,
  BatchServiceResponseException,
  BodyType,
  CalendarView,
  ChangeType,
  ConflictResolutionMode,
  ContactSchema,
  DateTime,
  DeleteMode,
  EmailAddress,
  EmailMessage,
  EmailMessageSchema,
  FileAttachment,
  FolderId,
  FolderSchema,
  FolderView,
  ItemId,
  ItemSchema,
  ItemView,
  LogicalOperator,
  MessageBody,
  PropertySet,
  SearchFilter,
  SendCancellationsMode,
  ServiceError,
  ServiceResponseException,
  ServiceResult,
  SortDirection,
  SyncFolderItemsScope,
  WellKnownFolderName,
} from "ews-javascript-api"
import {
  DEFAULT_MAX_CHARS,
  displayAttachmentName,
  extractAttachmentText,
  MAX_MAX_CHARS,
  MAX_READ_ATTACHMENT_BYTES,
  MIN_MAX_CHARS,
  safeAttachmentName,
  truncateAttachmentText,
} from "./attachments"
import type { MailConfig } from "./config"
import {
  address,
  addressList,
  createEwsService,
  iso,
  MESSAGE_DETAIL_PROPERTY_SET,
  MESSAGE_PROPERTY_SET,
  resolveFolderId,
  SYNC_PROPERTY_SET,
  toSummary,
  wellKnownFolder,
} from "./ews"
import type { Store } from "./store"
import { isImpossibleDateQuery } from "./store"
import type {
  AttachmentInfo,
  AttachmentText,
  CalendarEvent,
  ContactDto,
  DeleteResult,
  FolderDto,
  ForwardMessage,
  MailBackend,
  MessageDetail,
  MessageSummary,
  OutgoingAttachment,
  OutgoingMessage,
  SavedAttachment,
  SyncResult,
} from "./types"
import { type AccountCredentials, withAccount } from "./xhr-router"

const CONTACT_PROPERTY_SET = new PropertySet(BasePropertySet.FirstClassProperties, [
  ContactSchema.DisplayName,
  ContactSchema.EmailAddresses,
  ContactSchema.CompanyName,
])

const CALENDAR_PROPERTY_SET = new PropertySet(BasePropertySet.FirstClassProperties)

/** Recipients are not part of `SYNC_PROPERTY_SET`, so cached pages bind them in one batch. */
const DETAILS_PROPERTY_SET = new PropertySet(BasePropertySet.IdOnly, [
  EmailMessageSchema.ToRecipients,
  EmailMessageSchema.CcRecipients,
  ItemSchema.Size,
  ItemSchema.HasAttachments,
  ItemSchema.Attachments,
])

const ATTACHMENT_PROPERTY_SET = new PropertySet(BasePropertySet.IdOnly, [ItemSchema.Attachments])

/** Threading headers of the message being replied to (oldest-first chain is assembled in memory). */
const REPLY_PROPERTY_SET = new PropertySet(BasePropertySet.IdOnly, [
  EmailMessageSchema.InternetMessageId,
  EmailMessageSchema.References,
  ItemSchema.InReplyTo,
])

/** A forward only needs the source subject: body and attachments stay on the server. */
const FORWARD_PROPERTY_SET = new PropertySet(BasePropertySet.IdOnly, [ItemSchema.Subject])

/** RFC 5322 caps a header line at 998 characters. */
const MAX_MESSAGE_ID_LENGTH = 998
const MAX_REFERENCES = 100

const MAX_ATTACHMENTS = 10
const MAX_ATTACHMENT_BYTES = 40 * 1024 * 1024

/** Recipient enrichment is a page nicety: it gets its own small budget and a cool-down. */
const ENRICHMENT_BUDGET_MIN_MS = 500
const ENRICHMENT_BUDGET_MAX_MS = 2_000
const ENRICHMENT_COOLDOWN_MS = 60_000

const bodyTypeOf = (value: unknown): "html" | "text" =>
  (value as number | undefined) === (BodyType.HTML as unknown as number) ? "html" : "text"

const folderKey = (folder: string | undefined): string => {
  const known = wellKnownFolder(folder)
  switch (known) {
    case WellKnownFolderName.SentItems:
      return "wk:sent"
    case WellKnownFolderName.Drafts:
      return "wk:drafts"
    case WellKnownFolderName.DeletedItems:
      return "wk:deleted"
    case WellKnownFolderName.Calendar:
      return "wk:calendar"
    case WellKnownFolderName.Contacts:
      return "wk:contacts"
    case WellKnownFolderName.Tasks:
      return "wk:tasks"
    case WellKnownFolderName.Inbox:
      return "wk:inbox"
    default:
      return `wk:${folder?.trim().toLowerCase() ?? "inbox"}`
  }
}

/**
 * `LoadPropertiesForItems` uses ReturnErrors: an item deleted between FindItems and the
 * batch load comes back as an empty stub. Drop those rather than emitting a fake message.
 */
const dropFailedLoads = <T>(items: T[], responses: Array<{ Result: ServiceResult }> | undefined): T[] => {
  if (!responses || responses.length !== items.length) return items
  // A Warning response may be a not-processed stub (ErrorBatchProcessingStopped); only
  // an explicit Success proves the item properties were populated.
  return items.filter((_, index) => responses[index]?.Result === ServiceResult.Success)
}

const MAIL_FOLDERS = new Set(["wk:inbox", "wk:sent", "wk:drafts", "wk:deleted"])

/**
 * Local FTS covers four indexed folders; the EWS fallback covers Inbox subject/body.
 * Merge both so a cached body cannot hide an uncached match.
 */
export function mergeSearchResults(
  local: readonly MessageSummary[],
  remote: readonly MessageSummary[],
  limit: number,
): MessageSummary[] {
  const byId = new Map<string, MessageSummary>()
  for (const message of local) byId.set(message.id, message)
  for (const message of remote) {
    const existing = byId.get(message.id)
    if (!existing) {
      byId.set(message.id, message)
      continue
    }
    byId.set(message.id, {
      ...existing,
      // EWS is the live source: prefer it for mutable metadata, keep richer local extras.
      subject: message.subject || existing.subject,
      from: message.from || existing.from,
      received: message.received || existing.received,
      isRead: message.isRead,
      conversationId: message.conversationId ?? existing.conversationId,
      folderId: existing.folderId ?? message.folderId,
      to: existing.to.length > 0 ? existing.to : message.to,
      cc: existing.cc && existing.cc.length > 0 ? existing.cc : message.cc,
      recipientsKnown: existing.recipientsKnown === true || message.recipientsKnown === true,
      preview: existing.preview || message.preview,
      hasAttachments: existing.hasAttachments || message.hasAttachments,
      size: message.size ?? existing.size,
      attachmentCount: message.attachmentCount ?? existing.attachmentCount,
      attachmentMatch: existing.attachmentMatch ?? message.attachmentMatch,
    })
  }
  return [...byId.values()]
    .sort((a, b) => (Date.parse(b.received) || 0) - (Date.parse(a.received) || 0) || a.id.localeCompare(b.id))
    .slice(0, Math.max(0, Math.trunc(limit)))
}

const safe = <T>(read: () => T, fallback: T): T => {
  try {
    return read() ?? fallback
  } catch {
    return fallback
  }
}

/** XML 1.0 forbids most C0 controls; keeping them in a SOAP text node breaks the request. */
const XML_ALLOWED_CONTROLS = new Set([0x09, 0x0a, 0x0d])

/** XML 1.0 also forbids non-characters and unpaired surrogates. */
const isXmlNonChar = (code: number): boolean =>
  (code & 0xffff) === 0xfffe ||
  (code & 0xffff) === 0xffff ||
  (code >= 0xfdd0 && code <= 0xfdef) ||
  (code >= 0xd800 && code <= 0xdfff)

const stripControlChars = (value: string): string => {
  let clean = ""
  for (const char of value) {
    const code = char.codePointAt(0) ?? 0
    if (isXmlNonChar(code)) continue
    if (code >= 0x20 && code !== 0x7f) clean += char
    else if (XML_ALLOWED_CONTROLS.has(code)) clean += char
  }
  return clean
}

/**
 * ews-javascript-api writes body/subject/recipient text into SOAP without XML-escaping:
 * raw `<` breaks the request and the server silently stores an empty body.
 */
export const escapeXml = (value: string): string =>
  stripControlChars(value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")

export interface ParsedRecipient {
  name?: string
  address: string
}

const hasControlChars = (value: string): boolean => {
  for (const char of value) {
    const code = char.codePointAt(0) ?? 0
    if (code < 0x20 || code === 0x7f) return true
  }
  return false
}
const ADDRESS_PATTERN = /^[^\s@]+@[^\s@]+$/

const checkAddress = (address: string): string => {
  if (!ADDRESS_PATTERN.test(address)) throw new Error(`Invalid recipient address: ${JSON.stringify(address)}`)
  return address
}

/**
 * Accepts `addr@example.com` and `Name <addr@example.com>`.
 * Rejects control characters and stray angle brackets so a recipient can never inject a
 * second mailbox or extra SOAP markup.
 */
export function parseRecipient(value: string): ParsedRecipient {
  const raw = typeof value === "string" ? value.trim() : ""
  if (!raw) throw new Error("Recipient address is empty")
  if (hasControlChars(raw)) {
    throw new Error(`Recipient contains forbidden characters: ${JSON.stringify(raw)}`)
  }
  const bracketed = /^(.*?)\s*<([^<>]*)>$/.exec(raw)
  if (bracketed) {
    const name = (bracketed[1] ?? "").trim()
    if (name.includes("<") || name.includes(">")) {
      throw new Error(`Recipient contains forbidden characters: ${JSON.stringify(raw)}`)
    }
    const address = checkAddress((bracketed[2] ?? "").trim())
    return name ? { name, address } : { address }
  }
  if (raw.includes("<") || raw.includes(">")) {
    throw new Error(`Recipient contains forbidden characters: ${JSON.stringify(raw)}`)
  }
  return { address: checkAddress(raw) }
}

/**
 * Both the display name and the address itself end up as SOAP text: `a&b@example.com`
 * is a legal address and must be escaped like any other text node.
 */
const toEmailAddress = (value: string): EmailAddress => {
  const parsed = parseRecipient(value)
  return parsed.name
    ? new EmailAddress(escapeXml(parsed.name), escapeXml(parsed.address))
    : new EmailAddress(escapeXml(parsed.address))
}

/** Truncation is a byte budget (`maxBodyBytes`), not a UTF-16 length budget. */
const truncateToBytes = (text: string, maxBytes: number): { body: string; truncated: boolean } => {
  const buffer = Buffer.from(text, "utf8")
  if (buffer.byteLength <= maxBytes) return { body: text, truncated: false }
  const cut = buffer.subarray(0, maxBytes).toString("utf8")
  return { body: cut.replace(/\uFFFD+$/, ""), truncated: true }
}

const errorText = (error: unknown): string => {
  const typed = error as { Message?: unknown; message?: unknown } | null
  if (typeof typed?.Message === "string") return typed.Message
  if (typeof typed?.message === "string") return typed.message
  return String(error)
}

/** EWS `UniqueId` is base64-like; anything else cannot be an item id and must not reach SOAP. */
const ITEM_ID_PATTERN = /^[A-Za-z0-9+/=_-]+$/
const MAX_ITEM_ID_LENGTH = 2048

const checkItemId = (id: unknown): string => {
  const value = typeof id === "string" ? id.trim() : ""
  if (!value || !ITEM_ID_PATTERN.test(value)) throw new Error(`invalid item id: ${JSON.stringify(id)}`)
  if (value.length > MAX_ITEM_ID_LENGTH) {
    throw new Error(`item id is too long: ${value.length} > ${MAX_ITEM_ID_LENGTH}`)
  }
  return value
}

const MAX_ATTACHMENT_ID_LENGTH = 8_192
const ATTACHMENT_ID_PATTERN = /^[A-Za-z0-9+/=_-]+$/

const checkAttachmentId = (id: unknown): string => {
  const value = typeof id === "string" ? id.trim() : ""
  if (!value || !ATTACHMENT_ID_PATTERN.test(value)) {
    throw new Error(`invalid attachment id: ${JSON.stringify(id)}`)
  }
  if (value.length > MAX_ATTACHMENT_ID_LENGTH) {
    throw new Error(`attachment id is too long: ${value.length} > ${MAX_ATTACHMENT_ID_LENGTH}`)
  }
  return value
}

/**
 * A Message-ID lands in a SOAP text node and in a mail header: only a bounded, printable
 * `<local@domain>` token is allowed. CR/LF and other controls are rejected outright so a
 * crafted value cannot inject a header (the EWS writer does not escape these properties).
 */
export function normalizeMessageId(value: unknown): string {
  if (typeof value !== "string") throw new Error(`invalid Message-ID: ${JSON.stringify(value)}`)
  const raw = value.trim()
  if (!raw) throw new Error("Message-ID is empty")
  if (hasControlChars(raw)) {
    throw new Error(`Message-ID contains forbidden control characters: ${JSON.stringify(value)}`)
  }
  const bracketed = raw.startsWith("<") || raw.endsWith(">")
  if (bracketed) {
    if (!raw.startsWith("<") || !raw.endsWith(">") || raw.length <= 2) {
      throw new Error(`invalid Message-ID: ${JSON.stringify(value)} (unbalanced angle brackets)`)
    }
  }
  const inner = bracketed ? raw.slice(1, -1) : raw
  // `References` is whitespace-separated: a space inside one id would silently become two.
  if (inner.includes("<") || inner.includes(">") || /\s/.test(inner)) {
    throw new Error(`invalid Message-ID: ${JSON.stringify(value)}`)
  }
  const normalized = `<${inner}>`
  if (normalized.length > MAX_MESSAGE_ID_LENGTH) {
    throw new Error(`Message-ID is too long: ${normalized.length} > ${MAX_MESSAGE_ID_LENGTH}`)
  }
  return normalized
}

export interface NormalizeReferencesOptions {
  /** Explicit input over the limit is an error; a chain read from EWS keeps its newest ids. */
  overflow?: "error" | "tail"
}

/**
 * Accepts a whitespace-separated chain or an array, normalizes every id and removes duplicates
 * while keeping the oldest-first order. Control characters are rejected before splitting so a
 * value cannot smuggle a newline into the `References` header.
 */
export function normalizeReferences(value: unknown, options: NormalizeReferencesOptions = {}): string[] {
  if (value === undefined || value === null) return []
  let parts: string[]
  if (typeof value === "string") {
    if (hasControlChars(value)) {
      throw new Error(`References contain forbidden control characters: ${JSON.stringify(value)}`)
    }
    parts = value.split(/\s+/).filter(Boolean)
  } else if (Array.isArray(value)) {
    parts = value.map((entry) => {
      if (typeof entry !== "string") throw new Error(`invalid Message-ID: ${JSON.stringify(entry)}`)
      if (hasControlChars(entry)) {
        throw new Error(`References contain forbidden control characters: ${JSON.stringify(entry)}`)
      }
      return entry.trim()
    })
  } else {
    throw new Error("references must be a string or an array of strings")
  }

  const ids: string[] = []
  const seen = new Set<string>()
  for (const part of parts) {
    if (!part) continue
    const id = normalizeMessageId(part)
    if (seen.has(id)) continue
    seen.add(id)
    ids.push(id)
  }
  if (ids.length > MAX_REFERENCES) {
    if (options.overflow === "tail") return ids.slice(-MAX_REFERENCES)
    throw new Error(`too many references: ${ids.length} (max ${MAX_REFERENCES})`)
  }
  return ids
}

/** Best-effort read for `mail_get`: a partially loaded or malformed header must not fail the bind. */
const messageIdOrUndefined = (value: unknown): string | undefined => {
  if (typeof value !== "string" || value.trim() === "") return undefined
  try {
    return normalizeMessageId(value)
  } catch {
    return undefined
  }
}

const messageIdList = (value: unknown): string[] => {
  if (typeof value !== "string" || value.trim() === "") return []
  const ids: string[] = []
  const seen = new Set<string>()
  for (const part of value.split(/\s+/).filter(Boolean)) {
    const id = messageIdOrUndefined(part)
    if (!id || seen.has(id)) continue
    seen.add(id)
    ids.push(id)
  }
  // Keep the result usable as `mail_send.references`: the newest ancestors win.
  return ids.length > MAX_REFERENCES ? ids.slice(-MAX_REFERENCES) : ids
}

interface EwsAttachmentInfo {
  Id?: string
  Name?: string
  FileName?: string
  ContentType?: string
  Size?: number
  IsInline?: boolean
}

export const attachmentInfo = (attachment: EwsAttachmentInfo, kind: "file" | "item"): AttachmentInfo => {
  const size = safe(() => Number(attachment.Size), 0)
  return {
    id: safe(() => attachment.Id ?? "", ""),
    name: displayAttachmentName(safe(() => attachment.FileName || attachment.Name || "", "")),
    contentType: displayAttachmentName(safe(() => attachment.ContentType ?? "", "")),
    size: Number.isFinite(size) && size > 0 ? size : 0,
    isInline: attachment.IsInline === true,
    kind,
  }
}

const attachmentKind = (attachment: Attachment): "file" | "item" => {
  if (attachment instanceof FileAttachment) return "file"
  const file = attachment as Attachment & { FileName?: string }
  return safe(() => typeof file.FileName === "string" && file.FileName !== "", false) ? "file" : "item"
}

/** Deterministic, sanitized save location under the plugin data directory. */
export const attachmentSavePath = (dataDir: string, messageId: string, attachmentKey: string, name: string): string => {
  const digest = createHash("sha256")
    .update(messageId)
    .update("\u0000")
    .update(attachmentKey)
    .digest("hex")
    .slice(0, 16)
  const cleaned = displayAttachmentName(name)
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/^\.+/, "")
    .trim()
  const extension = /\.[A-Za-z0-9]{1,16}$/.exec(cleaned)?.[0] ?? ""
  let base =
    (extension ? cleaned.slice(0, -extension.length) : cleaned)
      .replace(/[. ]+$/, "")
      .slice(0, Math.max(1, 120 - extension.length)) || "attachment"
  // Windows device names are not files: prefix them so the saved path is real.
  if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9]|conin\$|conout\$)$/i.test(base)) base = `_${base}`
  return path.join(dataDir, "attachments", digest, `${base}${extension}`)
}

/** Windows paths are case-insensitive; `path.relative` already compares them that way. */
const isInsideRoot = (root: string, target: string): boolean => {
  const relative = path.relative(root, target)
  return relative !== "" && relative !== ".." && !relative.startsWith(`..${path.sep}`) && !path.isAbsolute(relative)
}

/** Symlinks/junctions are resolved before the comparison; a missing root stays lexical. */
const physicalRoot = async (root: string): Promise<string> => {
  try {
    return await realpath(root)
  } catch {
    return path.resolve(root)
  }
}

/**
 * Turns `OutgoingMessage.attachmentPaths` into regular base64 attachments. Only files that
 * resolve inside `attachmentRoots` are read: an arbitrary absolute path is not accepted, and a
 * symlink pointing outside a root is rejected after `realpath`. Every file is capped at 40 MB
 * (also re-checked after the read in case it grew between `stat` and `readFile`).
 */
export async function resolveAttachmentPaths(
  input: Pick<OutgoingMessage, "attachmentPaths">,
  config: Pick<MailConfig, "attachmentRoots">,
): Promise<OutgoingAttachment[]> {
  const paths = input.attachmentPaths
  if (paths === undefined) return []
  if (!Array.isArray(paths)) throw new Error("attachmentPaths must be an array of file paths")
  if (paths.length === 0) return []

  const roots: string[] = []
  for (const root of config.attachmentRoots ?? []) roots.push(await physicalRoot(root))

  const result: OutgoingAttachment[] = []
  for (const entry of paths) {
    if (typeof entry !== "string" || entry.trim() === "") {
      throw new Error("attachmentPaths must contain non-empty strings")
    }
    const requested = entry.trim()
    let realPath: string
    try {
      realPath = await realpath(requested)
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code
      if (code === "ENOENT") throw new Error(`attachment not found: ${requested}`)
      throw new Error(`cannot resolve attachment path ${requested}: ${errorText(error)}`)
    }
    let stats: Awaited<ReturnType<typeof stat>>
    try {
      stats = await stat(realPath)
    } catch (error) {
      throw new Error(`cannot read attachment ${requested}: ${errorText(error)}`)
    }
    if (!stats.isFile()) throw new Error(`attachment is not a file: ${requested}`)
    if (!roots.some((root) => isInsideRoot(root, realPath))) {
      throw new Error(`attachment path is outside allowed roots: ${requested}`)
    }
    if (stats.size > MAX_ATTACHMENT_BYTES) {
      throw new Error(
        `attachment is too large: ${requested} is ${Math.ceil(stats.size / 1024 / 1024)} MB ` +
          `(max ${MAX_ATTACHMENT_BYTES / 1024 / 1024} MB)`,
      )
    }
    let data: Buffer
    try {
      data = await readFile(realPath)
    } catch (error) {
      throw new Error(`cannot read attachment ${requested}: ${errorText(error)}`)
    }
    if (data.length > MAX_ATTACHMENT_BYTES) {
      throw new Error(
        `attachment is too large: ${requested} is ${Math.ceil(data.length / 1024 / 1024)} MB ` +
          `(max ${MAX_ATTACHMENT_BYTES / 1024 / 1024} MB)`,
      )
    }
    const name = safeAttachmentName(path.basename(realPath)) || "attachment"
    result.push({ name, contentBase64: data.toString("base64") })
  }
  return result
}

const limitAttachment = (value: AttachmentText, maxChars: number): AttachmentText => {
  const cut = truncateAttachmentText(value.text, maxChars)
  return { ...value, text: cut.text, truncated: value.truncated || cut.truncated }
}

const resultLabel = (result: ServiceResult): string =>
  result === ServiceResult.Success ? "success" : result === ServiceResult.Warning ? "warning" : "error"

/** A server-side rejection is definite; transport/parse errors may leave the outcome unknown. */
const isExplicitServiceError = (error: unknown): boolean =>
  error instanceof ServiceResponseException || error instanceof BatchServiceResponseException

/** An id from another mailbox looks like "not found" in the current account. */
const isItemNotFound = (error: unknown): boolean =>
  error instanceof ServiceResponseException && error.ErrorCode === ServiceError.ErrorItemNotFound

/**
 * ErrorInvalidSyncStateData (237) or a message that explicitly ties a *synchronization
 * state* to corruption. A bare "поврежден" (e.g. about an attachment) must not reset tokens.
 */
const INVALID_SYNC_STATE_PATTERN =
  /(?:(?:sync(?:hronization)?\s*state|состояни[а-яё]*\s+синхронизации)[\s\S]{0,80}?(?:invalid|corrupt|поврежд[а-яё]*|недействительн[а-яё]*)|(?:invalid|corrupt|поврежд[а-яё]*|недействительн[а-яё]*)[\s\S]{0,40}?(?:sync(?:hronization)?\s*state|состояни[а-яё]*\s+синхронизации))/i

const isInvalidSyncState = (error: unknown): boolean => {
  const typed = error as { ErrorCode?: unknown } | null
  if (typed?.ErrorCode === 237) return true
  return INVALID_SYNC_STATE_PATTERN.test(errorText(error))
}

export class EwsBackend implements MailBackend {
  private readonly service: ReturnType<typeof createEwsService>
  private readonly inflight = new Map<string, Promise<SyncResult>>()
  /** After one enrichment overruns its budget, pages are served envelope-only for a minute. */
  private readonly enrichmentBlockedUntil = new Map<string, number>()

  constructor(
    private readonly config: MailConfig,
    private readonly store?: Store,
  ) {
    this.service = createEwsService(config)
  }

  async listFolders(): Promise<FolderDto[]> {
    const view = new FolderView(300)
    view.PropertySet = new PropertySet(BasePropertySet.FirstClassProperties, [
      FolderSchema.UnreadCount,
      FolderSchema.TotalCount,
    ])
    const result = await this.service.FindFolders(new FolderId(WellKnownFolderName.MsgFolderRoot), view)
    return result.Folders.map((folder) => ({
      id: safe(() => folder.Id?.UniqueId ?? "", ""),
      name: safe(() => folder.DisplayName ?? "", ""),
      unread: safe(() => folder.UnreadCount, 0),
      total: safe(() => folder.TotalCount, 0),
    }))
  }

  /**
   * Single-flight per folder: concurrent callers (e.g. two tool calls during one
   * stale window) share one SyncFolderItems run instead of racing on the token.
   */
  async syncFolder(folder: string): Promise<SyncResult> {
    const store = this.store
    // Not a silent success: the caller needs to know the folder was not indexed at all.
    if (!store) return { synced: 0, complete: true, skipped: "storage-off" }
    const key = folderKey(folder)
    if (!MAIL_FOLDERS.has(key)) return { synced: 0, complete: true, skipped: "not-indexed" }

    const running = this.inflight.get(key)
    if (running) return running

    const task = this.runSync(folder, key, store).finally(() => this.inflight.delete(key))
    this.inflight.set(key, task)
    return task
  }

  async listMessages(input: { folder?: string; limit: number; offset?: number }): Promise<MessageSummary[]> {
    const key = folderKey(input.folder)
    if (this.store && MAIL_FOLDERS.has(key)) {
      await this.ensureFresh(input.folder)
      const cached = this.store.listMessages({ folderId: key, limit: input.limit, offset: input.offset ?? 0 })
      if (cached.length > 0) return this.withDetails(cached, key)
    }

    const folderId = await resolveFolderId(this.service, input.folder)
    const page = await this.service.FindItems(folderId, new ItemView(input.limit, input.offset ?? 0))
    // LoadPropertiesForItems throws "The collection is empty." on an empty page.
    if (page.Items.length === 0) return []
    let loaded: { Responses?: Array<{ Result: ServiceResult }> } | undefined
    try {
      loaded = await this.service.LoadPropertiesForItems(page.Items, MESSAGE_PROPERTY_SET)
    } catch (error) {
      // The FindItems envelope is still useful if the batch property load failed.
      console.warn(`[mail.exchange] ${this.config.id}: message property load failed: ${errorText(error)}`)
    }
    const responses = loaded?.Responses
    const attachmentsKnown = responses !== undefined && responses.length === page.Items.length
    return dropFailedLoads(page.Items, responses).map((item) =>
      toSummary(item, key, attachmentsKnown, attachmentsKnown),
    )
  }

  async searchMessages(input: { query: string; limit: number }): Promise<MessageSummary[]> {
    const local = this.store && this.store.count() > 0 ? this.store.search(input.query, input.limit) : []

    // The filter value lands in a SOAP text node: `R&D` breaks the request unless escaped.
    const query = escapeXml(input.query.trim())
    // A query made only of whitespace/controls/non-characters cannot be sent: the SOAP
    // element would have no value (or a blank one). There is nothing to search for.
    if (query === "") return this.withDetails(local, "search")
    // An impossible date-time ("2026-10-23T10:00:60") has no local results; sending the
    // raw string to EWS could return a literal match, so skip the remote half too.
    if (isImpossibleDateQuery(input.query)) return this.withDetails(local, "search")
    let remote: MessageSummary[] = []
    try {
      const filter = new SearchFilter.SearchFilterCollection(LogicalOperator.Or, [
        new SearchFilter.ContainsSubstring(ItemSchema.Subject, query),
        new SearchFilter.ContainsSubstring(ItemSchema.Body, query),
      ])
      const view = new ItemView(input.limit)
      // Both halves select the newest matches; merge then keeps the global newest `limit`.
      view.OrderBy.Add(ItemSchema.DateTimeReceived, SortDirection.Descending)
      const page = await this.service.FindItems(WellKnownFolderName.Inbox, filter, view)
      if (page.Items.length > 0) {
        let loaded: { Responses?: Array<{ Result: ServiceResult }> } | undefined
        try {
          loaded = await this.service.LoadPropertiesForItems(page.Items, MESSAGE_PROPERTY_SET)
        } catch (error) {
          console.warn(`[mail.exchange] ${this.config.id}: message property load failed: ${errorText(error)}`)
        }
        const responses = loaded?.Responses
        const attachmentsKnown = responses !== undefined && responses.length === page.Items.length
        remote = dropFailedLoads(page.Items, responses).map((item) =>
          toSummary(item, undefined, attachmentsKnown, attachmentsKnown),
        )
      }
    } catch (error) {
      // Local FTS may still have useful results when EWS search is unavailable.
      if (local.length === 0) throw error
      console.warn(`[mail.exchange] EWS search failed; returning local FTS results: ${String(error)}`)
    }

    return this.withDetails(mergeSearchResults(local, remote, input.limit), "search")
  }

  async getMessage(input: { id: string }): Promise<MessageDetail> {
    const id = checkItemId(input.id)
    const cached = this.store?.getMessage(id)
    // A cached body is still a body obtained by this call; `bodyCached` reports the index row.
    if (cached?.fetched === true) return { ...cached, cc: cached.cc ?? [], fetched: true }

    const message = await EmailMessage.Bind(this.service, new ItemId(id), MESSAGE_DETAIL_PROPERTY_SET)
    const raw = message.Body?.Text ?? ""
    const { body, truncated } = truncateToBytes(raw, this.config.maxBodyBytes)
    const bodyType = bodyTypeOf(message.Body?.BodyType)
    const summary = toSummary(message, undefined, true, true)
    const cc = addressList(message.CcRecipients)
    const rawHasAttachments = safe(() => message.HasAttachments, undefined)
    if (typeof rawHasAttachments === "boolean") summary.hasAttachments = rawHasAttachments
    else if (summary.attachmentCount !== undefined && summary.attachmentCount > 0) summary.hasAttachments = true
    else if (cached?.hasAttachments !== undefined) summary.hasAttachments = cached.hasAttachments

    let bodyCached = false
    if (this.store && this.config.storage === "full") {
      // `putBody` refuses unindexed messages, so the flag reflects what is really stored.
      bodyCached = this.store.putBody(id, body, bodyType, truncated)
    }
    // Recipients are not part of the sync property set; keep the cached row in sync.
    this.persistRecipients(id, summary.to, cc)
    // `mail_get` is a bind: size and attachment count are now known even if sync omitted them.
    const clearDerivedZero =
      rawHasAttachments === true && summary.attachmentCount === undefined && cached?.attachmentCount === 0
    const persistedHasAttachments =
      typeof rawHasAttachments === "boolean"
        ? rawHasAttachments
        : summary.hasAttachments && summary.attachmentCount !== undefined
          ? true
          : undefined
    const metadataPersisted = this.persistMetadata(id, {
      size: summary.size,
      attachmentCount: clearDerivedZero ? null : summary.attachmentCount,
      hasAttachments: persistedHasAttachments,
    })
    if (metadataPersisted) this.markMetadataChecked([id])

    const detail: MessageDetail = { ...summary, cc, body, bodyType, truncated, fetched: true, bodyCached }
    // Live bind only: the index does not persist threading headers. A cached body (early
    // return above) therefore may omit these fields.
    const internetMessageId = messageIdOrUndefined(safe(() => message.InternetMessageId, ""))
    const inReplyTo = messageIdOrUndefined(safe(() => message.InReplyTo, ""))
    const references = messageIdList(safe(() => message.References, ""))
    if (internetMessageId) detail.internetMessageId = internetMessageId
    if (inReplyTo) detail.inReplyTo = inReplyTo
    if (references.length > 0) detail.references = references

    return detail
  }

  private async loadAttachmentCollection(id: string): Promise<Attachment[]> {
    const message = await EmailMessage.Bind(this.service, new ItemId(id), ATTACHMENT_PROPERTY_SET)
    try {
      const collection = message.Attachments
      if (!collection) throw new Error("attachments property is unavailable")
      return collection.GetEnumerator()
    } catch (error) {
      throw new Error(`cannot read attachments: ${errorText(error)}`)
    }
  }

  private async loadFileBytes(selected: Attachment, info: AttachmentInfo, signal?: AbortSignal): Promise<Buffer> {
    if (info.size > MAX_READ_ATTACHMENT_BYTES) {
      throw new Error(
        `attachment is too large to read: ${safeAttachmentName(info.name)} is ${Math.ceil(info.size / 1024 / 1024)} MB ` +
          `(max ${MAX_READ_ATTACHMENT_BYTES / 1024 / 1024} MB)`,
      )
    }
    const file = selected as FileAttachment
    await file.Load()
    signal?.throwIfAborted()
    const content = safe(() => file.Base64Content ?? "", "")
    if (content === "") throw new Error("attachment content is empty or unavailable")
    if (content.length > Math.ceil(MAX_READ_ATTACHMENT_BYTES / 3) * 4 + 8) {
      throw new Error(
        `attachment is too large to read: ${Math.ceil((content.length * 3) / 4 / 1024 / 1024)} MB ` +
          `(max ${MAX_READ_ATTACHMENT_BYTES / 1024 / 1024} MB)`,
      )
    }
    const data = Buffer.from(content, "base64")
    if (data.length > MAX_READ_ATTACHMENT_BYTES) {
      throw new Error(
        `attachment is too large to read: ${Math.ceil(data.length / 1024 / 1024)} MB ` +
          `(max ${MAX_READ_ATTACHMENT_BYTES / 1024 / 1024} MB)`,
      )
    }
    return data
  }

  async saveAttachment(input: {
    id: string
    attachmentId?: string
    index?: number
    signal?: AbortSignal
  }): Promise<SavedAttachment> {
    const id = checkItemId(input.id)
    if (input.attachmentId !== undefined && input.index !== undefined) {
      throw new Error("provide either attachmentId or index, not both")
    }
    const attachments = await this.loadAttachmentCollection(id)
    if (attachments.length === 0) throw new Error("message has no attachments")
    let position = -1
    if (input.attachmentId !== undefined) {
      const wanted = checkAttachmentId(input.attachmentId)
      position = attachments.findIndex(
        (attachment) => safe(() => (attachment as unknown as EwsAttachmentInfo).Id ?? "", "") === wanted,
      )
      if (position < 0) throw new Error(`attachment not found: ${wanted}`)
    } else {
      const index = input.index
      if (index === undefined || !Number.isInteger(index) || index < 0 || index >= attachments.length) {
        throw new Error(`attachment index must be an integer from 0 to ${attachments.length - 1}`)
      }
      position = index
    }
    const selected = attachments[position]
    if (!selected) throw new Error("attachment not found")
    const info = attachmentInfo(selected as unknown as EwsAttachmentInfo, attachmentKind(selected))
    if (info.kind !== "file") throw new Error("attachment is an embedded message, not a file")
    const data = await this.loadFileBytes(selected, info, input.signal)
    const key = info.id === "" ? `index:${position}` : info.id
    const target = attachmentSavePath(this.config.dataDir, id, key, info.name || "attachment")
    await mkdir(path.dirname(target), { recursive: true })
    await writeFile(target, data)
    return {
      path: target,
      // The written name may be shortened/sanitized; `path` is authoritative.
      name: path.basename(target),
      size: data.length,
      sha256: createHash("sha256").update(data).digest("hex"),
    }
  }

  async listAttachments(input: { id: string }): Promise<AttachmentInfo[]> {
    const id = checkItemId(input.id)
    const attachments = await this.loadAttachmentCollection(id)
    return attachments.map((attachment) =>
      attachmentInfo(attachment as unknown as EwsAttachmentInfo, attachmentKind(attachment)),
    )
  }

  async readAttachment(input: {
    id: string
    attachmentId?: string
    index?: number
    maxChars?: number
    sheet?: string
    signal?: AbortSignal
  }): Promise<AttachmentText> {
    const id = checkItemId(input.id)
    if (input.attachmentId !== undefined && input.index !== undefined) {
      throw new Error("provide either attachmentId or index, not both")
    }
    const cacheEnabled = this.store !== undefined && this.config.storage === "full"
    const requested = Math.min(
      Math.max(Math.trunc(input.maxChars ?? DEFAULT_MAX_CHARS) || DEFAULT_MAX_CHARS, MIN_MAX_CHARS),
      MAX_MAX_CHARS,
    )
    if (cacheEnabled && input.sheet === undefined && input.attachmentId !== undefined) {
      const cached = this.store?.getAttachmentText(id, checkAttachmentId(input.attachmentId))
      if (cached) {
        input.signal?.throwIfAborted()
        return limitAttachment(cached, requested)
      }
    }
    const attachments = await this.loadAttachmentCollection(id)
    if (attachments.length === 0) throw new Error("message has no attachments")

    let position = -1
    if (input.attachmentId !== undefined) {
      const wanted = checkAttachmentId(input.attachmentId)
      position = attachments.findIndex(
        (attachment) => safe(() => (attachment as unknown as EwsAttachmentInfo).Id ?? "", "") === wanted,
      )
      if (position < 0) throw new Error(`attachment not found: ${wanted}`)
    } else {
      const index = input.index
      if (index === undefined || !Number.isInteger(index) || index < 0 || index >= attachments.length) {
        throw new Error(`attachment index must be an integer from 0 to ${attachments.length - 1}`)
      }
      position = index
    }

    const selected = attachments[position]
    if (!selected) throw new Error("attachment not found")
    const info = attachmentInfo(selected as unknown as EwsAttachmentInfo, attachmentKind(selected))
    if (info.kind !== "file") throw new Error("attachment is an embedded message, not a file")
    if (cacheEnabled && input.sheet === undefined) {
      const cached = info.id === "" ? undefined : this.store?.getAttachmentText(id, info.id)
      if (cached) {
        input.signal?.throwIfAborted()
        return limitAttachment(cached, requested)
      }
    }
    if (info.size > MAX_READ_ATTACHMENT_BYTES) {
      throw new Error(
        `attachment is too large to read: ${safeAttachmentName(info.name)} is ${Math.ceil(info.size / 1024 / 1024)} MB ` +
          `(max ${MAX_READ_ATTACHMENT_BYTES / 1024 / 1024} MB)`,
      )
    }

    const data = await this.loadFileBytes(selected, info, input.signal)
    const extracted = await extractAttachmentText({
      filename: info.name || "attachment",
      contentType: info.contentType,
      data,
      maxChars: cacheEnabled ? MAX_MAX_CHARS : requested,
      ...(input.sheet ? { sheet: input.sheet } : {}),
      ...(input.signal ? { signal: input.signal } : {}),
    })
    if (input.sheet !== undefined && extracted.kind !== "excel") {
      throw new Error("sheet is only supported for Excel attachments")
    }
    const result: AttachmentText = {
      messageId: id,
      attachment: info,
      kind: extracted.kind,
      text: extracted.text,
      truncated: extracted.truncated,
      ...(extracted.pages !== undefined ? { pages: extracted.pages } : {}),
      ...(extracted.sheets ? { sheets: extracted.sheets } : {}),
      ...(extracted.note ? { note: extracted.note } : {}),
    }
    if (cacheEnabled && input.sheet === undefined && info.id !== "") this.store?.putAttachmentText(result)
    return limitAttachment(result, requested)
  }

  async deleteMessages(input: { ids: string[]; hard?: boolean }): Promise<DeleteResult> {
    // EWS replies per item and rejects a duplicate ItemId in the same batch; dedupe before
    // the request so a repeated id is not reported as a partial failure.
    const ids: string[] = []
    const seen = new Set<string>()
    for (const raw of input.ids) {
      const id = checkItemId(raw)
      if (seen.has(id)) continue
      seen.add(id)
      ids.push(id)
    }
    const hard = input.hard === true
    let responses: { Responses: Array<{ Result: ServiceResult; ErrorMessage?: string }> }
    try {
      responses = await this.service.DeleteItems(
        ids.map((id) => new ItemId(id)),
        hard ? DeleteMode.HardDelete : DeleteMode.MoveToDeletedItems,
        SendCancellationsMode.SendToNone,
        AffectedTaskOccurrence.AllOccurrences,
      )
    } catch (error) {
      if (isExplicitServiceError(error)) throw new Error(`EWS delete failed: ${errorText(error)}`)
      // The server may have applied a batch before the transport failed. Do not guess:
      // the next sync reconciles the index, and a retry without it can hit ItemNotFound.
      throw new Error(`EWS delete failed; the server may have applied it, run mail_sync first: ${errorText(error)}`)
    }

    // Only an explicit per-item Success confirms a deletion. `Warning` (including
    // ErrorBatchProcessingStopped) and a missing/short `Responses` array do not.
    const results = responses.Responses ?? []
    const confirmed: string[] = []
    const unconfirmed: string[] = []
    let firstReason = ""
    for (let index = 0; index < ids.length; index++) {
      const result = results[index]
      if (result?.Result === ServiceResult.Success) {
        confirmed.push(ids[index])
        continue
      }
      unconfirmed.push(ids[index])
      if (firstReason === "") {
        firstReason = result
          ? `result ${resultLabel(result.Result)}${result.ErrorMessage ? `: ${result.ErrorMessage}` : ""}`
          : "no per-item response"
      }
    }
    if (this.store && confirmed.length > 0) this.store.tombstone(confirmed)
    if (unconfirmed.length > 0) {
      throw new Error(
        `EWS delete incomplete: ${confirmed.length} of ${ids.length} confirmed, ${unconfirmed.length} not confirmed (${firstReason})`,
      )
    }
    return { deleted: confirmed.length, mode: hard ? "hard" : "soft" }
  }

  async emptyDeleted(): Promise<{ emptied: true }> {
    // `ews-javascript-api` ships `EmptyFolder` in JS but omits it from the TypeScript surface.
    const service = this.service as unknown as {
      EmptyFolder: (
        folderId: unknown,
        deleteMode: DeleteMode,
        deleteSubFolders: boolean,
      ) => Promise<{
        Responses: Array<{ Result: ServiceResult; ErrorMessage?: string }>
      }>
    }
    let responses: { Responses: Array<{ Result: ServiceResult; ErrorMessage?: string }> }
    try {
      responses = await service.EmptyFolder(
        new FolderId(WellKnownFolderName.DeletedItems),
        DeleteMode.HardDelete,
        false,
      )
    } catch (error) {
      if (isExplicitServiceError(error)) throw new Error(`EWS empty folder failed: ${errorText(error)}`)
      throw new Error(
        `EWS empty folder failed; the server may have applied it, run mail_sync first: ${errorText(error)}`,
      )
    }
    const results = responses.Responses ?? []
    if (results.length !== 1 || results[0]?.Result !== ServiceResult.Success) {
      const first = results[0]
      const reason = first
        ? `result ${resultLabel(first.Result)}${first.ErrorMessage ? `: ${first.ErrorMessage}` : ""}`
        : "no response"
      throw new Error(`EWS empty folder was not confirmed (${reason}); run mail_sync to reconcile`)
    }
    this.store?.tombstoneFolder("wk:deleted")
    return { emptied: true }
  }

  async send(input: OutgoingMessage & { saveCopy?: boolean }): Promise<{ sent: true }> {
    const outgoing = await this.withResolvedAttachments(input)
    const message = this.buildMessage(await this.resolveThreading(outgoing))
    // EWS does not return an item id for `Send`: only the acceptance of the request is known.
    if (input.saveCopy !== false) await message.SendAndSaveCopy()
    else await message.Send()
    return { sent: true }
  }

  async forward(input: ForwardMessage & { saveCopy?: boolean }): Promise<{ sent: true; warning?: string }> {
    const id = checkItemId(input.id)
    if (input.to.length === 0) throw new Error("At least one recipient is required")
    if (input.thread !== undefined && input.thread !== "keep" && input.thread !== "new") {
      throw new Error('thread must be "keep" or "new"')
    }
    // An unknown format must not silently become `text`: the caller asked for markup that
    // would then be shown literally, with no signal that the request was downgraded.
    if (input.bodyPrefixType !== undefined && input.bodyPrefixType !== "text" && input.bodyPrefixType !== "html") {
      throw new Error('bodyPrefixType must be "text" or "html"')
    }

    let source: EmailMessage
    try {
      source = await EmailMessage.Bind(this.service, new ItemId(id), FORWARD_PROPERTY_SET)
    } catch (error) {
      if (isItemNotFound(error)) throw this.itemNotFound(id)
      throw error
    }

    const response = source.CreateForward()
    if (typeof input.bodyPrefix === "string" && input.bodyPrefix !== "") {
      response.BodyPrefix = new MessageBody(
        input.bodyPrefixType === "html" ? BodyType.HTML : BodyType.Text,
        escapeXml(input.bodyPrefix),
      )
    }

    const original = source.Subject ?? ""
    const subject = input.subject?.trim()
      ? input.subject
      : /^\s*fwd?:/i.test(original)
        ? original
        : original
          ? `Fwd: ${original}`
          : "Fwd:"
    response.Subject = escapeXml(subject)
    for (const recipient of input.to) response.ToRecipients.Add(toEmailAddress(recipient))
    for (const recipient of input.cc ?? []) response.CcRecipients.Add(toEmailAddress(recipient))
    for (const recipient of input.bcc ?? []) response.BccRecipients.Add(toEmailAddress(recipient))

    const self = this.config.selfAddress.toLowerCase()
    const selfRecipient = [...input.to, ...(input.cc ?? []), ...(input.bcc ?? [])]
      .map(parseRecipient)
      .find((recipient) => recipient.address.toLowerCase() === self)
    const warning = selfRecipient
      ? `recipient ${selfRecipient.address} is the connected account (self-send); ` +
        "if you meant to send from another mailbox, check the account"
      : undefined

    if (input.thread === "new") {
      let draftId = ""
      // Set right before `Send`/`SendAndSaveCopy`: from that point the message may have been
      // delivered (and the copy saved), so a failed call has an unknown outcome. Hard-deleting
      // the draft then could delete the item Exchange actually sent or its saved copy.
      let sendStarted = false
      try {
        const draft = await response.Save()
        draftId = draft.Id?.UniqueId ?? ""
        if (!draftId) throw new Error("Exchange did not return an id for the forward draft")
        // Exchange copies the source threading headers into the forward draft; clear them and
        // verify the server-side values before sending, so "new" never silently keeps a thread.
        draft.InReplyTo = null as unknown as string
        draft.References = null as unknown as string
        await draft.Update(ConflictResolutionMode.AutoResolve)
        const check = await EmailMessage.Bind(
          this.service,
          new ItemId(draftId),
          new PropertySet(BasePropertySet.IdOnly, [ItemSchema.InReplyTo, EmailMessageSchema.References]),
        )
        if (check.InReplyTo || check.References) {
          throw new Error(
            "Exchange did not clear In-Reply-To/References; new-thread forward is not supported on this server",
          )
        }
        sendStarted = true
        if (input.saveCopy !== false) await draft.SendAndSaveCopy()
        else await draft.Send()
      } catch (error) {
        if (sendStarted) {
          // No cleanup: the request reached the server but the answer did not come back.
          throw new Error(
            `forward failed after Send started (send outcome unknown; draft ${draftId} may remain in Drafts): ` +
              errorText(error),
            { cause: error },
          )
        }
        await this.discardDraft(draftId)
        throw error
      }
    } else if (input.saveCopy !== false) {
      await response.SendAndSaveCopy()
    } else {
      await response.Send()
    }

    return { sent: true, ...(warning ? { warning } : {}) }
  }

  /**
   * Cleanup must survive the failure that triggered it: a cancelled tool call leaves an
   * aborted signal in the current AsyncLocalStorage context, and the router aborts every
   * EWS request made under it, so `Delete` would never reach the server and the draft would
   * stay in Drafts. The cleanup therefore runs in a fresh account context without the
   * caller's signal (the call deadline is kept).
   */
  protected cleanupContext(): AccountCredentials {
    return {
      accountId: this.config.id,
      username: this.config.username,
      password: this.config.password,
      timeoutMs: this.config.requestTimeoutMs,
      signal: undefined,
    }
  }

  /** Runs cleanup under a fresh account context; split out so tests can see the context. */
  protected runCleanup<T>(run: () => Promise<T>): Promise<T> {
    return withAccount(this.cleanupContext(), run)
  }

  /** Best-effort cleanup for a new-thread draft; never masks the original error. */
  private async discardDraft(id: string): Promise<void> {
    if (!id) return
    try {
      await this.runCleanup(async () => {
        const draft = await EmailMessage.Bind(this.service, new ItemId(id), new PropertySet(BasePropertySet.IdOnly))
        await draft.Delete(DeleteMode.HardDelete)
      })
    } catch {
      // The draft may already be gone (for example, the send reached the server before the error).
    }
  }

  async saveDraft(input: OutgoingMessage): Promise<{ id: string }> {
    const outgoing = await this.withResolvedAttachments(input)
    const message = this.buildMessage(await this.resolveThreading(outgoing))
    await message.Save()
    return { id: message.Id?.UniqueId ?? "" }
  }

  private async loadPageProperties<T>(items: T[], propertySet: PropertySet, label: string): Promise<T[]> {
    if (items.length === 0) return items
    try {
      const loaded = await this.service.LoadPropertiesForItems(items as never[], propertySet)
      return dropFailedLoads(items, loaded?.Responses)
    } catch (error) {
      console.warn(`[mail.exchange] ${this.config.id}: ${label} property load failed: ${errorText(error)}`)
      return items
    }
  }

  async listCalendar(input: { from?: string; to?: string; limit: number }): Promise<CalendarEvent[]> {
    const start = input.from ? DateTime.Parse(input.from) : DateTime.Now
    const end = input.to ? DateTime.Parse(input.to) : start.AddDays(14)
    const result = await this.service.FindAppointments(
      WellKnownFolderName.Calendar,
      new CalendarView(start, end, input.limit),
    )
    const items = await this.loadPageProperties(result.Items, CALENDAR_PROPERTY_SET, "calendar")
    return items.map((appointment) => ({
      id: safe(() => appointment.Id?.UniqueId ?? "", ""),
      subject: safe(() => appointment.Subject ?? "", ""),
      start: safe(() => iso(appointment.Start), ""),
      end: safe(() => iso(appointment.End), ""),
      location: safe(() => appointment.Location ?? "", ""),
      isAllDay: safe(() => appointment.IsAllDayEvent === true, false),
      organizer: safe(() => address(appointment.Organizer), ""),
    }))
  }

  async listContacts(input: { query?: string; limit: number }): Promise<ContactDto[]> {
    const map = (contact: unknown): ContactDto => {
      const typed = contact as {
        Id?: { UniqueId?: string }
        DisplayName?: string
        CompanyName?: string
        EmailAddresses?: { GetEnumerator?: () => Array<{ Address?: string }> }
      }
      return {
        id: safe(() => typed.Id?.UniqueId ?? "", ""),
        displayName: safe(() => typed.DisplayName ?? "", ""),
        company: safe(() => typed.CompanyName ?? "", ""),
        email: safe(() => typed.EmailAddresses?.GetEnumerator?.()[0]?.Address ?? "", ""),
      }
    }
    const query = input.query?.toLowerCase()
    if (!query) {
      const page = await this.service.FindItems(WellKnownFolderName.Contacts, new ItemView(input.limit))
      const items = await this.loadPageProperties(page.Items, CONTACT_PROPERTY_SET, "contacts")
      return items.map(map)
    }

    // EWS cannot filter on EmailAddresses, so scan pages (bounded) and filter locally
    // instead of silently losing matches outside the first page.
    const pageSize = Math.min(Math.max(input.limit, 50), 200)
    const maxScan = 500
    const matches: ContactDto[] = []
    for (let offset = 0; offset < maxScan; offset += pageSize) {
      // The last page is clipped so the scan stops at exactly `maxScan` contacts, not at the
      // next page boundary (limit 200 → 200 + 200 + 100).
      const size = Math.min(pageSize, maxScan - offset)
      const page = await this.service.FindItems(WellKnownFolderName.Contacts, new ItemView(size, offset))
      if (page.Items.length === 0) break
      const items = await this.loadPageProperties(page.Items, CONTACT_PROPERTY_SET, "contacts")
      for (const contact of items.map(map)) {
        if (`${contact.displayName} ${contact.email}`.toLowerCase().includes(query)) matches.push(contact)
        if (matches.length >= input.limit) return matches
      }
      if (page.Items.length < size) break
    }
    return matches
  }

  close(): void {
    this.store?.close()
  }

  /**
   * Enrichment must never become the page's critical path: it runs with its own budget
   * (`min(2 s, max(500 ms, requestTimeoutMs / 5))`), and an overrun parks it for a minute.
   */
  private enrichmentBudgetMs(): number {
    const share = Math.round(this.config.requestTimeoutMs / 5)
    return Math.min(ENRICHMENT_BUDGET_MAX_MS, Math.max(ENRICHMENT_BUDGET_MIN_MS, share))
  }

  /** The index is a cache: failing to persist recipients must not fail the read path. */
  private persistRecipients(id: string, to: string[], cc: string[]): void {
    try {
      this.store?.updateRecipients(id, to, cc)
    } catch (error) {
      console.warn(`[mail.exchange] ${this.config.id}: could not cache recipients for ${id}: ${errorText(error)}`)
    }
  }

  private persistMetadata(
    id: string,
    input: { size?: number; attachmentCount?: number | null; hasAttachments?: boolean },
  ): boolean {
    try {
      this.store?.updateMetadata(id, input)
      return true
    } catch (error) {
      console.warn(`[mail.exchange] ${this.config.id}: could not cache metadata for ${id}: ${errorText(error)}`)
      return false
    }
  }

  private markMetadataChecked(ids: string[]): void {
    try {
      this.store?.markMetadataChecked(ids)
    } catch (error) {
      console.warn(`[mail.exchange] ${this.config.id}: could not mark metadata checked: ${errorText(error)}`)
    }
  }

  /**
   * Fill recipients and missing size/attachment count for a cached page in one
   * `BindToItems` call. The request is IdOnly + To/Cc + Size/HasAttachments/Attachments;
   * Body is not requested. Failures are non-fatal: unknown fields stay unknown.
   */
  private async withDetails(page: MessageSummary[], key: string): Promise<MessageSummary[]> {
    const store = this.store
    if (!store) return page
    const needsMetadata = (message: MessageSummary): boolean =>
      message.size === undefined || (message.hasAttachments && message.attachmentCount === undefined)
    let pending: MessageSummary[]
    try {
      pending = page.filter(
        (message) =>
          message.id !== "" &&
          (message.recipientsKnown !== true || (needsMetadata(message) && !store.isMetadataChecked(message.id))),
      )
    } catch (error) {
      console.warn(`[mail.exchange] ${this.config.id}: metadata state read failed: ${errorText(error)}`)
      return page
    }
    if (pending.length === 0) return page

    const envelopeOnly = (): MessageSummary[] =>
      page.map((message) => (message.recipientsKnown === true ? message : { ...message, recipientsKnown: false }))
    // A previous bind overran its budget: serve the envelope instead of stalling again.
    if (Date.now() < (this.enrichmentBlockedUntil.get(key) ?? 0)) return envelopeOnly()

    const budget = this.enrichmentBudgetMs()
    const bind = this.service.BindToItems(
      pending.map((message) => new ItemId(message.id)),
      DETAILS_PROPERTY_SET,
    )
    // The raced-out request may still settle later; its rejection is already accounted for.
    bind.catch(() => {})
    let timer: ReturnType<typeof setTimeout> | undefined
    const expired = new Promise<undefined>((resolve) => {
      timer = setTimeout(() => resolve(undefined), budget)
    })

    let responses: Array<{ Item?: unknown; Result?: ServiceResult }>
    try {
      const bound = await Promise.race([bind, expired])
      if (bound === undefined) {
        this.enrichmentBlockedUntil.set(key, Date.now() + ENRICHMENT_COOLDOWN_MS)
        console.warn(
          `[mail.exchange] ${this.config.id}: detail enrichment overran ${budget} ms, returning envelope only`,
        )
        return envelopeOnly()
      }
      responses = bound.Responses ?? []
    } catch (error) {
      this.enrichmentBlockedUntil.set(key, Date.now() + ENRICHMENT_COOLDOWN_MS)
      console.warn(
        `[mail.exchange] ${this.config.id}: detail enrichment failed, returning envelope only: ${errorText(error)}`,
      )
      return envelopeOnly()
    } finally {
      if (timer !== undefined) clearTimeout(timer)
    }

    const fresh = new Map<
      string,
      { to: string[]; cc: string[]; size?: number; attachmentCount?: number; hasAttachments?: boolean }
    >()
    const successIds = new Set<string>()
    for (const response of responses) {
      // Warning may be an unprocessed stub; only Success proves the properties were read.
      if (response.Result !== ServiceResult.Success) continue
      const item = response.Item
      const details = toSummary(item, undefined, true, true)
      if (!details.id) continue
      const rawHasAttachments = safe(
        () => (item as { HasAttachments?: boolean } | undefined)?.HasAttachments,
        undefined,
      )
      successIds.add(details.id)
      fresh.set(details.id, {
        to: details.to,
        cc: details.cc ?? [],
        size: details.size,
        attachmentCount: details.attachmentCount,
        hasAttachments:
          typeof rawHasAttachments === "boolean"
            ? rawHasAttachments
            : details.attachmentCount !== undefined && details.attachmentCount > 0
              ? true
              : undefined,
      })
    }
    // Only confirmed items count as checked; an Error/empty batch is retried after cooldown.
    if (successIds.size < pending.length) {
      this.enrichmentBlockedUntil.set(key, Date.now() + ENRICHMENT_COOLDOWN_MS)
    }

    const checkedIds: string[] = []
    const enrichedPage = page.map((message) => {
      const found = fresh.get(message.id)
      if (!found) return message.recipientsKnown === true ? message : { ...message, recipientsKnown: false }
      const recipientsUnknown = message.recipientsKnown !== true
      if (recipientsUnknown) this.persistRecipients(message.id, found.to, found.cc)
      const clearDerivedZero =
        found.hasAttachments === true && found.attachmentCount === undefined && message.attachmentCount === 0
      if (
        this.persistMetadata(message.id, {
          size: found.size,
          attachmentCount: clearDerivedZero ? null : found.attachmentCount,
          hasAttachments: found.hasAttachments,
        })
      ) {
        checkedIds.push(message.id)
      }
      const enriched: MessageSummary = { ...message }
      if (recipientsUnknown) {
        enriched.to = found.to
        enriched.recipientsKnown = true
        if (found.cc.length > 0) enriched.cc = found.cc
        else delete enriched.cc
      }
      if (found.size !== undefined) enriched.size = found.size
      if (found.attachmentCount !== undefined) enriched.attachmentCount = found.attachmentCount
      if (found.hasAttachments !== undefined) {
        enriched.hasAttachments = found.hasAttachments
        // A positive flag without a loaded Attachments collection must not keep a derived 0.
        if (clearDerivedZero) delete enriched.attachmentCount
      }
      return enriched
    })
    this.markMetadataChecked(checkedIds)
    return enrichedPage
  }

  private async runSync(folder: string, key: string, store: Store): Promise<SyncResult> {
    const folderId = await resolveFolderId(this.service, folder)
    try {
      return await this.syncRounds(folderId, key, store, store.getSyncState(key)?.token ?? null)
    } catch (error) {
      if (!isInvalidSyncState(error)) throw error
      // The token is unusable (server-side state expired/corrupted): drop it and do one full sync.
      store.clearSyncState(key)
      console.warn(
        `[mail.exchange] ${this.config.id}: invalid sync state for ${key}, resetting token: ${errorText(error)}`,
      )
      return await this.syncRounds(folderId, key, store, null)
    }
  }

  private async syncRounds(
    folderId: FolderId,
    key: string,
    store: Store,
    initialState: string | null,
  ): Promise<SyncResult> {
    let state = initialState
    let synced = 0
    // `false` only when the round budget runs out while EWS still has changes.
    let complete = false

    for (let round = 0; round < 50; round++) {
      const changes = await this.service.SyncFolderItems(
        folderId,
        SYNC_PROPERTY_SET,
        [],
        256,
        SyncFolderItemsScope.NormalItems,
        state ?? (null as unknown as string),
      )
      const upserts: MessageSummary[] = []
      const removed: string[] = []
      const readFlags = new Map<boolean, string[]>()

      for (const change of changes.GetEnumerator()) {
        if (change.ChangeType === ChangeType.ReadFlagChange) {
          // ReadFlagChange carries only ItemId + IsRead: no Item object, no other properties.
          const uniqueId = change.ItemId?.UniqueId
          if (uniqueId) {
            const ids = readFlags.get(change.IsRead === true) ?? []
            ids.push(uniqueId)
            readFlags.set(change.IsRead === true, ids)
          }
          continue
        }
        if (change.ChangeType === ChangeType.Create || change.ChangeType === ChangeType.Update) {
          if (change.Item) {
            upserts.push(toSummary(change.Item, key))
            synced++
          }
        } else if (change.ChangeType === ChangeType.Delete) {
          const uniqueId = change.ItemId?.UniqueId
          if (uniqueId) removed.push(uniqueId)
        }
      }

      // Apply every change of this round before advancing the token: a crash after
      // setSyncState would otherwise skip the round permanently.
      if (upserts.length > 0) store.upsertMessages(key, upserts)
      if (removed.length > 0) store.tombstone(removed)
      for (const [isRead, ids] of readFlags) store.markRead(ids, isRead)

      state = changes.SyncState
      if (state) store.setSyncState(key, state)
      if (!changes.MoreChangesAvailable) {
        complete = true
        break
      }
    }

    store.prune(this.config.maxMessages, this.config.retentionDays)
    return { synced, complete }
  }

  private async ensureFresh(folder: string | undefined): Promise<void> {
    const store = this.store
    if (!store) return
    const key = folderKey(folder)
    if (!MAIL_FOLDERS.has(key)) return
    const state = store.getSyncState(key)
    const stale = !state || Date.now() - state.lastSync > this.config.syncIntervalMinutes * 60_000
    if (!stale) return
    try {
      await this.syncFolder(folder ?? "inbox")
    } catch (error) {
      // A broken index must not break reading mail: serve the cache and keep going.
      console.warn(
        `[mail.exchange] ${this.config.id}: sync failed for ${key}, serving cached index: ${errorText(error)}`,
      )
    }
  }

  /** The raw EWS ItemNotFound does not say which mailbox was searched, so spell it out. */
  private itemNotFound(id: string): Error {
    return new Error(
      `message ${id} not found in account ${this.config.selfAddress}; ` +
        "check the account/folder (the id must belong to this mailbox)",
    )
  }

  /**
   * Reads `attachmentPaths` before any EWS call (including the `replyToId` bind) and merges
   * them with the already-base64 `attachments`, enforcing the per-message count once.
   */
  private async withResolvedAttachments(input: OutgoingMessage): Promise<OutgoingMessage> {
    const declared =
      (Array.isArray(input.attachmentPaths) ? input.attachmentPaths.length : 0) + (input.attachments?.length ?? 0)
    // Reject an over-limit request before reading any file into memory; the merged check below
    // stays authoritative (resolveAttachmentPaths adds exactly one entry per path).
    if (declared > MAX_ATTACHMENTS) {
      throw new Error(`Too many attachments: ${declared} (max ${MAX_ATTACHMENTS} per message)`)
    }
    const fromPaths = await resolveAttachmentPaths(input, this.config)
    const attachments = [...(input.attachments ?? []), ...fromPaths]
    if (attachments.length > MAX_ATTACHMENTS) {
      throw new Error(`Too many attachments: ${attachments.length} (max ${MAX_ATTACHMENTS} per message)`)
    }
    return { ...input, attachments }
  }

  /**
   * Fills `inReplyTo`/`references` from an EWS item id or normalizes explicitly supplied ids.
   * `replyToId` binds the source message once and also adds `Re:` to a non-reply subject.
   */
  private async resolveThreading(input: OutgoingMessage): Promise<OutgoingMessage> {
    if (input.replyToId !== undefined && typeof input.replyToId !== "string") {
      throw new Error("replyToId must be a string")
    }
    if (input.inReplyTo !== undefined && typeof input.inReplyTo !== "string") {
      throw new Error("inReplyTo must be a string")
    }

    const replyToId = typeof input.replyToId === "string" ? input.replyToId.trim() : ""
    // Validate both fields even when replyToId will fail the conflict check: a non-string
    // entry must not be silently dropped.
    const references = normalizeReferences(input.references)
    const explicitInReplyTo =
      input.inReplyTo !== undefined && input.inReplyTo.trim() !== "" ? normalizeMessageId(input.inReplyTo) : undefined

    if (!replyToId) {
      if (explicitInReplyTo && !references.includes(explicitInReplyTo)) {
        if (references.length >= MAX_REFERENCES) {
          throw new Error(`too many references: ${references.length + 1} (max ${MAX_REFERENCES})`)
        }
        references.push(explicitInReplyTo)
      }
      // References alone: the nearest ancestor is the parent we reply to.
      const inReplyTo = explicitInReplyTo ?? references[references.length - 1]
      return { ...input, inReplyTo, references: references.length > 0 ? references : undefined }
    }

    if (explicitInReplyTo !== undefined || references.length > 0) {
      throw new Error("replyToId cannot be combined with inReplyTo/references")
    }

    const id = checkItemId(replyToId)
    let source: EmailMessage
    try {
      source = await EmailMessage.Bind(this.service, new ItemId(id), REPLY_PROPERTY_SET)
    } catch (error) {
      if (isItemNotFound(error)) throw this.itemNotFound(id)
      throw error
    }
    const parent = messageIdOrUndefined(safe(() => source.InternetMessageId, ""))
    if (!parent) throw new Error(`cannot reply to ${id}: the source message has no InternetMessageId`)

    const chain = messageIdList(safe(() => source.References, ""))
    const sourceInReplyTo = messageIdOrUndefined(safe(() => source.InReplyTo, ""))
    if (sourceInReplyTo) chain.push(sourceInReplyTo)
    chain.push(parent)
    // An over-long thread keeps the newest ids; the parent (`parent`) is always last.
    const replyReferences = normalizeReferences(chain, { overflow: "tail" })
    const subject = /^\s*re:/i.test(input.subject) ? input.subject : `Re: ${input.subject}`
    return { ...input, subject, inReplyTo: parent, references: replyReferences }
  }

  private buildMessage(input: OutgoingMessage): EmailMessage {
    if (input.to.length === 0) throw new Error("At least one recipient is required")
    const message = new EmailMessage(this.service)
    message.Subject = escapeXml(input.subject)
    message.Body = new MessageBody(input.bodyType === "html" ? BodyType.HTML : BodyType.Text, escapeXml(input.body))
    // The EWS writer inserts property values into SOAP verbatim (no XML escaping), so the
    // angle brackets of a Message-ID have to be escaped here or the request becomes invalid XML.
    if (input.inReplyTo) message.InReplyTo = escapeXml(input.inReplyTo)
    const references = input.references ?? []
    if (references.length > 0) message.References = escapeXml(references.join(" "))
    for (const recipient of input.to) message.ToRecipients.Add(toEmailAddress(recipient))
    for (const recipient of input.cc ?? []) message.CcRecipients.Add(toEmailAddress(recipient))
    for (const recipient of input.bcc ?? []) message.BccRecipients.Add(toEmailAddress(recipient))
    const attachments = input.attachments ?? []
    if (attachments.length > MAX_ATTACHMENTS) {
      throw new Error(`Too many attachments: ${attachments.length} (max ${MAX_ATTACHMENTS} per message)`)
    }
    for (const attachment of attachments) {
      // Fail before the request: EWS answers a >40 MB attachment with an opaque HTTP 413.
      const bytes = Buffer.byteLength(attachment.contentBase64, "base64")
      if (bytes > MAX_ATTACHMENT_BYTES) {
        throw new Error(
          `Attachment too large: ${attachment.name} is ${Math.round(bytes / 1024 / 1024)} MB decoded ` +
            `(max ${MAX_ATTACHMENT_BYTES / 1024 / 1024} MB per attachment)`,
        )
      }
      const file = message.Attachments.AddFileAttachment(escapeXml(attachment.name), attachment.contentBase64)
      if (attachment.contentId) file.ContentId = escapeXml(attachment.contentId)
      if (attachment.isInline) file.IsInline = true
    }
    return message
  }
}
