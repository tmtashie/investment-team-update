const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";
const TOKEN_BASE_URL = "https://login.microsoftonline.com";
const MAX_ATTACHMENT_FILE_BYTES = 10 * 1024 * 1024;
const MAX_ATTACHMENT_PDF_BYTES = 25 * 1024 * 1024;
const MAX_ATTACHMENT_MESSAGE_BYTES = 30 * 1024 * 1024;
const MAX_ATTACHMENT_RUN_BYTES = 50 * 1024 * 1024;
const MAX_ATTACHMENTS_PER_MESSAGE = 20;
const SUPPORTED_ATTACHMENT_EXTENSIONS = new Set([
  ".pdf", ".doc", ".docx", ".ppt", ".pptx", ".xls", ".xlsx", ".csv", ".txt", ".jpg", ".jpeg", ".png"
]);

function cleanString(value, maxLength = 2000) {
  return String(value || "").trim().slice(0, maxLength);
}

function graphError(message, statusCode, details = {}) {
  const error = new Error(message);
  error.statusCode = statusCode || 500;
  error.details = details;
  return error;
}

function parseGraphCollection(payload) {
  return payload && Array.isArray(payload.value) ? payload.value : [];
}

function isPdfAttachment(attachment) {
  const name = cleanString(attachment && attachment.name, 500).toLowerCase();
  const contentType = cleanString(attachment && attachment.contentType, 200).toLowerCase();
  return name.endsWith(".pdf") || contentType === "application/pdf";
}

function attachmentExtension(name) {
  const match = cleanString(name, 500).toLowerCase().match(/(\.[a-z0-9]+)$/);
  return match ? match[1] : "";
}

function isSupportedAttachment(attachment) {
  return SUPPORTED_ATTACHMENT_EXTENSIONS.has(attachmentExtension(attachment && attachment.name));
}

function maxAttachmentBytes(attachment) {
  return isPdfAttachment(attachment) ? MAX_ATTACHMENT_PDF_BYTES : MAX_ATTACHMENT_FILE_BYTES;
}

function attachmentLimitReason(attachment) {
  const limitMb = maxAttachmentBytes(attachment) / (1024 * 1024);
  return `Attachment exceeds the ${limitMb} MB per-file limit.`;
}

function normalizeMaxMessagesPerRun(value) {
  const numeric = Number(value);
  const wholeNumber = numeric ? Math.trunc(numeric) : 10;
  return Math.max(1, Math.min(50, wholeNumber));
}

function attachmentSize(attachment) {
  const size = attachment && attachment.size;
  return typeof size === "number" && Number.isSafeInteger(size) && size >= 0
    ? size
    : null;
}

function invalidAttachmentSizeReason() {
  return "Attachment size metadata is missing or invalid; attachment was not downloaded.";
}

function decodedByteLength(contentBytes) {
  try {
    return Buffer.from(String(contentBytes || ""), "base64").length;
  } catch (error) {
    return 0;
  }
}

function attachmentPreviewOutcome(attachment, messageBytes, runBytes) {
  if (attachment.isInline) {
    return { status: "skipped", reason: "Inline attachment would be ignored.", countedBytes: 0 };
  }
  if (!attachment.isSupported) {
    return { status: "unresolved", reason: "Unsupported attachment type would not be downloaded.", countedBytes: 0 };
  }
  if (attachmentSize(attachment) === null) {
    return { status: "unresolved", reason: invalidAttachmentSizeReason(), countedBytes: 0 };
  }
  if (attachment.size > maxAttachmentBytes(attachment)) {
    return { status: "unresolved", reason: attachmentLimitReason(attachment), countedBytes: 0 };
  }
  if (messageBytes + attachment.size > MAX_ATTACHMENT_MESSAGE_BYTES) {
    return { status: "unresolved", reason: "Attachment would exceed the 30 MB per-message limit.", countedBytes: 0 };
  }
  if (runBytes + attachment.size > MAX_ATTACHMENT_RUN_BYTES) {
    return { status: "unresolved", reason: "Attachment would exceed the 50 MB per-run limit.", countedBytes: 0 };
  }
  return {
    status: "eligible",
    reason: "Attachment metadata is within configured limits; actual decoded bytes would be validated during intake.",
    countedBytes: attachment.size
  };
}

function createMicrosoftGraphMailService({
  tenantId,
  clientId,
  clientSecret,
  mailboxUser,
  folderName = "AI Investment Updates",
  maxMessagesPerRun = 10,
  fetchImpl = global.fetch,
  graphBaseUrl = GRAPH_BASE_URL,
  tokenBaseUrl = TOKEN_BASE_URL,
  sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))
} = {}) {
  const config = {
    tenantId: cleanString(tenantId, 200),
    clientId: cleanString(clientId, 200),
    clientSecret: cleanString(clientSecret, 2000),
    mailboxUser: cleanString(mailboxUser, 320),
    folderName: cleanString(folderName, 200) || "AI Investment Updates",
    maxMessagesPerRun: normalizeMaxMessagesPerRun(maxMessagesPerRun)
  };

  function isConfigured() {
    return Boolean(
      config.tenantId &&
      config.clientId &&
      config.clientSecret &&
      config.mailboxUser &&
      config.folderName &&
      fetchImpl
    );
  }

  function getSafeConfigStatus() {
    return {
      configured: isConfigured(),
      mailboxUser: config.mailboxUser,
      folderName: config.folderName,
      maxMessagesPerRun: config.maxMessagesPerRun
    };
  }

  async function requestJson(url, options = {}) {
    let response = await fetchImpl(url, options);
    // Retry only idempotent Graph reads, never the token POST. Keep retries bounded
    // and do not shorten a server-specified delay to fit our request budget.
    for (let attempt = 0; response.status === 429 && options.method === "GET" && attempt < 2; attempt++) {
      const retryAfter = response.headers && response.headers.get ? response.headers.get("retry-after") : "";
      const raw = String(retryAfter || "").trim();
      const delayMs = raw ? (/^\d+$/.test(raw) ? Number(raw) * 1000 : NaN) : 1000 * (2 ** attempt);
      if (!Number.isFinite(delayMs) || delayMs > 10000) break;
      // Drain the failed response before making another request.
      await response.text();
      await sleep(Math.max(1000, delayMs));
      response = await fetchImpl(url, options);
    }
    const text = await response.text();
    let payload = null;
    if (text) {
      try {
        payload = JSON.parse(text);
      } catch (error) {
        payload = { raw: text };
      }
    }
    if (!response.ok) {
      const retryAfter = response.headers && response.headers.get
        ? response.headers.get("retry-after")
        : "";
      throw graphError(
        retryAfter
          ? `Microsoft Graph request was throttled. Retry after ${retryAfter} seconds.`
          : (payload && payload.error && payload.error.message) || "Microsoft Graph request failed.",
        response.status,
        { retryAfter }
      );
    }
    return payload || {};
  }

  async function getAccessToken() {
    if (!isConfigured()) {
      throw graphError("Microsoft 365 email intake is not configured.", 400);
    }
    const params = new URLSearchParams();
    params.set("client_id", config.clientId);
    params.set("client_secret", config.clientSecret);
    params.set("scope", "https://graph.microsoft.com/.default");
    params.set("grant_type", "client_credentials");

    const payload = await requestJson(
      `${tokenBaseUrl}/${encodeURIComponent(config.tenantId)}/oauth2/v2.0/token`,
      {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: params.toString()
      }
    );
    if (!payload.access_token) {
      throw graphError("Microsoft Graph token response did not include an access token.", 502);
    }
    return payload.access_token;
  }

  async function graphGet(path, token) {
    return requestJson(`${graphBaseUrl}${path}`, {
      method: "GET",
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: "application/json"
      }
    });
  }

  function mailboxMailApiPath() {
    return `/users/${encodeURIComponent(config.mailboxUser)}`;
  }

  // Graph may serialize the same OData resource with literal rather than
  // percent-encoded keys, lower-case route names, or parenthesized keys.
  // Compare decoded segments, never an entire decoded pathname.
  function extractCollectionKey(segments, name) {
    const segment = segments.shift() || "";
    if (segment.toLowerCase() === name.toLowerCase()) return segments.shift() || "";
    const prefix = name.toLowerCase() + "('";
    if (!segment.toLowerCase().startsWith(prefix) || !segment.endsWith("')")) return "";
    const key = segment.slice(prefix.length, -2);
    if (key.replace(/''/g, "").includes("'")) return "";
    return key.replace(/''/g, "'");
  }

  function mailboxMatches(actual, canonicalMailboxId) {
    return Boolean(actual) && (
      actual.toLowerCase() === config.mailboxUser.toLowerCase() ||
      (canonicalMailboxId && actual.toLowerCase() === canonicalMailboxId.toLowerCase())
    );
  }

  // Only an authenticated response from the configured mailbox's own folder
  // listing can establish a canonical user ID. Never infer it from nextLink.
  function canonicalMailboxFromFolderContext(value) {
    try {
      const context = new URL(value);
      const base = new URL(graphBaseUrl);
      if (context.origin !== base.origin || context.username || context.password ||
          context.pathname !== base.pathname.replace(/\/$/, "") + "/$metadata" ||
          context.search) return "";
      const match = decodeURIComponent(context.hash).match(/^#users\('([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})'\)\/mailFolders$/i);
      return match ? match[1] : "";
    } catch (error) {
      return "";
    }
  }

  function validateContinuationUrl(value, folderId, { canonicalMailboxId = "", routingOnly = false, scheduledSince = "", discoveryOnly = false, discoveryUntil = "" } = {}) {
    const raw = String(value || "").trim();
    if (!raw) return "";
    const reject = (reason) => graphError(
      `Microsoft Graph returned an untrusted continuation cursor (${reason}).`, 502
    );
    let candidate;
    let base;
    let segments;
    try {
      // Do not let URL normalization silently reinterpret slash or dot segments.
      if (raw.length > 8000 || /[\\\x00-\x20\x7f]/.test(raw) ||
          /(?:^|\/)(?:\.|%2e){1,2}(?:\/|\?|$)/i.test(raw.split("?")[0])) throw new Error("invalid URL");
      candidate = new URL(raw);
      base = new URL(graphBaseUrl);
      segments = candidate.pathname.split("/").map(decodeURIComponent);
    } catch (error) {
      throw graphError("Microsoft Graph returned an invalid continuation cursor.", 502);
    }
    if (candidate.origin !== base.origin || candidate.username || candidate.password || candidate.hash) {
      throw reject("origin");
    }
    const baseSegments = base.pathname.replace(/\/$/, "").split("/").map(decodeURIComponent);
    if (!baseSegments.every((segment, index) => segments[index] === segment)) {
      throw reject("API version");
    }
    segments = segments.slice(baseSegments.length);
    const mailbox = extractCollectionKey(segments, "users");
    const folder = extractCollectionKey(segments, "mailFolders");
    if (!mailboxMatches(mailbox, canonicalMailboxId)) throw reject("mailbox");
    if (folder !== folderId) throw reject("folder");
    if (segments.length !== 1 || segments[0].toLowerCase() !== "messages") throw reject("resource");

    if (routingOnly) {
      const parameters = candidate.searchParams;
      const allowed = new Set(["$select", "$top", "$orderby", "$skip", "$skiptoken", ...(scheduledSince ? ["$filter"] : [])]);
      const seen = new Set();
      for (const [name] of parameters) {
        const normalized = name.toLowerCase();
        if (!allowed.has(normalized) || seen.has(normalized)) throw reject("routing query");
        seen.add(normalized);
      }
      const selected = [...parameters].find(([name]) => name.toLowerCase() === "$select");
      const fields = selected ? selected[1].split(",").map((field) => field.trim().toLowerCase()).sort() : [];
      const expectedFields = (discoveryOnly ? discoveryFields : routingFields).toLowerCase().split(",").sort();
      if (fields.join(",") !== expectedFields.join(",")) throw reject("routing fields");
      const topParameter = [...parameters].find(([name]) => name.toLowerCase() === "$top");
      if (topParameter && (!/^\d+$/.test(topParameter[1]) || Number(topParameter[1]) < 1 || Number(topParameter[1]) > 50)) {
        throw reject("page size");
      }
      if (!seen.has("$skip") && !seen.has("$skiptoken")) throw reject("paging token");
      if (scheduledSince) {
        const filter = [...parameters].find(([name]) => name.toLowerCase() === "$filter");
        const order = [...parameters].find(([name]) => name.toLowerCase() === "$orderby");
        const match = discoveryOnly && discoveryUntil
          ? filter?.[1].match(/^receivedDateTime\s+ge\s+(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?Z)\s+and\s+receivedDateTime\s+lt\s+(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?Z)$/i)
          : filter?.[1].match(/^receivedDateTime\s+ge\s+(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?Z)$/i);
        if (!match || Date.parse(match[1]) !== Date.parse(scheduledSince) ||
            (discoveryOnly && discoveryUntil && Date.parse(match[2]) !== Date.parse(discoveryUntil)) ||
            order?.[1].trim().toLowerCase() !== "receiveddatetime asc") throw reject("scheduled checkpoint query");
      }
    }
    return candidate.toString();
  }

  async function graphGetContinuation(value, token, folderId, options) {
    const url = validateContinuationUrl(value, folderId, options);
    return requestJson(url, {
      method: "GET",
      redirect: "error",
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: "application/json"
      }
    });
  }

  function normalizeGraphMessage(message) {
    return {
      id: cleanString(message.id, 500),
      internetMessageId: cleanString(message.internetMessageId, 500),
      conversationId: cleanString(message.conversationId, 500),
      subject: cleanString(message.subject, 500),
      sender: cleanString(
        (message.from && message.from.emailAddress && message.from.emailAddress.address) ||
          (message.sender && message.sender.emailAddress && message.sender.emailAddress.address),
        320
      ),
      senderName: cleanString(
        (message.from && message.from.emailAddress && message.from.emailAddress.name) ||
          (message.sender && message.sender.emailAddress && message.sender.emailAddress.name),
        320
      ),
      receivedDateTime: cleanString(message.receivedDateTime, 80),
      sentDateTime: cleanString(message.sentDateTime, 80),
      webLink: cleanString(message.webLink, 4000),
      hasAttachments: Boolean(message.hasAttachments),
      bodyContentType: cleanString(message.body && message.body.contentType, 40),
      body: cleanString(message.body && message.body.content, 60000),
      bodyPreview: cleanString(message.bodyPreview, 1000)
    };
  }

  async function resolveFolder(token) {
    const payload = await graphGet(`${mailboxMailApiPath()}/mailFolders?$top=100`, token);
    const folders = parseGraphCollection(payload);
    const folder = folders.find(
      (item) => cleanString(item.displayName, 200).toLowerCase() === config.folderName.toLowerCase()
    );
    if (!folder || !folder.id) {
      throw graphError(`Microsoft mail folder not found: ${config.folderName}`, 404);
    }
    return {
      id: cleanString(folder.id, 500),
      displayName: cleanString(folder.displayName, 200),
      canonicalMailboxId: canonicalMailboxFromFolderContext(payload["@odata.context"])
    };
  }

  async function listMessagesInFolder(token, folderId) {
    const select = [
      "id",
      "internetMessageId",
      "conversationId",
      "subject",
      "from",
      "sender",
      "receivedDateTime",
      "sentDateTime",
      "webLink",
      "hasAttachments",
      "body",
      "bodyPreview"
    ].join(",");
    const path = `${mailboxMailApiPath()}/mailFolders/${encodeURIComponent(folderId)}/messages?$top=${config.maxMessagesPerRun}&$orderby=receivedDateTime desc&$select=${select}`;
    return parseGraphCollection(await graphGet(path, token)).map(normalizeGraphMessage);
  }

  // Manual intake scans only routing/deduplication metadata before selecting messages.
  // Never ask Graph for bodies, subjects or attachments of unselected messages.
  const routingFields = "id,internetMessageId,from,sender,receivedDateTime";
  const previewFields = routingFields + ",conversationId,subject,sentDateTime,webLink,hasAttachments,parentFolderId";
  const discoveryFields = previewFields + ",body,bodyPreview";

  async function listSelectedMessagesInFolder(token, folderId, selectMessage, canonicalMailboxId) {
    const cursorOptions = { canonicalMailboxId, routingOnly: true };
    const path = `${mailboxMailApiPath()}/mailFolders/${encodeURIComponent(folderId)}/messages?$top=50&$orderby=receivedDateTime desc&$select=${routingFields}`;
    const messages = [];
    const seen = new Set();
    let next = "";
    let scannedMessages = 0;
    let scanLimitReached = false;
    for (let page = 0; page < 20; page++) {
      const payload = page === 0 ? await graphGet(path, token) : await graphGetContinuation(next, token, folderId, cursorOptions);
      for (const raw of parseGraphCollection(payload)) {
        const message = normalizeGraphMessage(raw);
        scannedMessages++;
        const key = message.internetMessageId || message.id;
        if (!message.id || !key || seen.has(key)) continue;
        seen.add(key);
        if (selectMessage(message)) messages.push(message);
        if (messages.length >= config.maxMessagesPerRun) return { messages, scannedMessages, scanLimitReached };
      }
      next = payload && payload["@odata.nextLink"] ? validateContinuationUrl(payload["@odata.nextLink"], folderId, cursorOptions) : "";
      if (!next) break;
      if (page === 19) scanLimitReached = true;
    }
    return { messages, scannedMessages, scanLimitReached };
  }

  async function readSelectedMessage(token, folderId, candidate, selectMessage, includeBody = false) {
    const fields = previewFields + (includeBody ? ",body,bodyPreview" : "");
    const payload = await graphGet(
      `${mailboxMailApiPath()}/messages/${encodeURIComponent(candidate.id)}?$select=${fields}`,
      token
    );
    const message = normalizeGraphMessage(payload);
    if (cleanString(payload.parentFolderId, 500) !== folderId ||
        message.id !== candidate.id ||
        (candidate.internetMessageId && message.internetMessageId !== candidate.internetMessageId) ||
        message.sender.toLowerCase() !== candidate.sender.toLowerCase() ||
        !selectMessage(message)) {
      throw graphError("Selected source message is no longer eligible in the configured intake folder.", 409);
    }
    return message;
  }

  // Scheduled intake observes the same metadata-only selection boundary as
  // manual intake, while preserving the chronological checkpoint and cursor.
  async function listScheduledMessages(token, folderId, { since, continuationCursor, canonicalMailboxId, selectMessage, routingPageSize = config.maxMessagesPerRun } = {}) {
    if (!Number.isSafeInteger(routingPageSize) || routingPageSize < 1 || routingPageSize > 50) throw graphError("Invalid routing page size.",400);
    const sinceDate = new Date(since || "");
    if (!Number.isFinite(sinceDate.getTime())) {
      throw graphError("Scheduled intake requires a valid checkpoint timestamp.", 400);
    }
    const scheduledSince = sinceDate.toISOString();
    const cursorOptions = { canonicalMailboxId, routingOnly: true, scheduledSince };
    let payload;
    if (continuationCursor) {
      payload = await graphGetContinuation(continuationCursor, token, folderId, cursorOptions);
    } else {
      const query = new URLSearchParams();
      query.set("$top", String(routingPageSize));
      query.set("$orderby", "receivedDateTime asc");
      query.set("$filter", `receivedDateTime ge ${scheduledSince}`);
      query.set("$select", routingFields);
      payload = await graphGet(
        `${mailboxMailApiPath()}/mailFolders/${encodeURIComponent(folderId)}/messages?${query.toString()}`, token
      );
    }
    const raw = parseGraphCollection(payload);
    const messages = [];
    const seen = new Set();
    for (const item of raw) {
      const message = normalizeGraphMessage(item);
      const key = message.internetMessageId || message.id;
      if (!message.id || !key || seen.has(key)) continue;
      seen.add(key);
      if (selectMessage(message)) messages.push(message);
    }
    // Never truncate a page: advancing a cursor past eligible messages would
    // lose coverage. A malformed oversized response fails closed.
    if (messages.length > routingPageSize) throw graphError("Scheduled routing page exceeded the configured intake limit.", 502);
    const nextLink = payload && payload["@odata.nextLink"]
      ? validateContinuationUrl(payload["@odata.nextLink"], folderId, cursorOptions)
      : "";
    return { messages, scannedMessages: raw.length, continuationCursor: nextLink };
  }

  // Separate, read-only discovery scope: the configured business mailbox's
  // well-known Inbox, not the existing trusted portfolio folder or other folders.
  // Bodies are bounded locally and never persisted by this Graph reader.
  async function fetchOpportunityInboxPage({since, until = "", continuationCursor = ""} = {}) {
    const date = new Date(since || "");
    if (!Number.isFinite(date.getTime())) throw graphError("Discovery requires a valid checkpoint.",400);
    const scheduledSince = date.toISOString();
    const end = until ? new Date(until) : null;
    if (end && (!Number.isFinite(end.getTime()) || end <= date || end.getTime() - date.getTime() > 31*86400000)) throw graphError("Discovery requires a valid bounded date window.",400);
    const discoveryUntil=end ? end.toISOString() : "";
    const token = await getAccessToken();
    const {canonicalMailboxId} = await resolveFolder(token);
    const folder = await graphGet(mailboxMailApiPath()+"/mailFolders/inbox?$select=id,displayName",token);
    const folderId = cleanString(folder?.id,500);
    if (!folderId) throw graphError("Business Inbox unavailable.",502);
    const options = {canonicalMailboxId,routingOnly:true,scheduledSince,discoveryOnly:true,discoveryUntil};
    const filter="receivedDateTime ge "+scheduledSince+(discoveryUntil?" and receivedDateTime lt "+discoveryUntil:"");
    const query = new URLSearchParams({"$top":"25","$orderby":"receivedDateTime asc","$filter":filter,"$select":discoveryFields});
    const payload = continuationCursor
      ? await graphGetContinuation(continuationCursor,token,folderId,options)
      : await graphGet(mailboxMailApiPath()+"/mailFolders/"+encodeURIComponent(folderId)+"/messages?"+query.toString(),token);
    if (!Array.isArray(payload?.value) || payload.value.length>25) throw graphError("Invalid Inbox discovery page.",502);
    const messages = [];
    const seen = new Set();
    for (const raw of payload.value) {
      const message=normalizeGraphMessage(raw);
      if (!message.id || !message.internetMessageId || raw.parentFolderId!==folderId ||
          !Number.isFinite(Date.parse(message.receivedDateTime)) || Date.parse(message.receivedDateTime)<date.getTime() ||
          (end && Date.parse(message.receivedDateTime)>=end.getTime())) {
        throw graphError("Inbox discovery source identity or date could not be verified.",502);
      }
      if (seen.has(message.internetMessageId)) continue;
      seen.add(message.internetMessageId);
      // Attachment names can identify an otherwise terse deal introduction.
      // Only bounded metadata is read, never attachment bytes or links.
      if(message.hasAttachments) {
        const attachments=await listAttachments(token,message.id);
        message.attachments=attachments.filter(a=>!a.isInline).map(a=>({name:a.name}));
        message.attachmentsTruncated=attachments.truncated===true;
      }
      messages.push(message);
    }
    const next=payload["@odata.nextLink"] ? validateContinuationUrl(payload["@odata.nextLink"],folderId,options) : "";
    return {messages,continuationCursor:next,scannedMessages:payload.value.length};
  }

  async function listAttachments(token, messageId) {
    const payload = await graphGet(
      `${mailboxMailApiPath()}/messages/${encodeURIComponent(messageId)}/attachments?$top=${MAX_ATTACHMENTS_PER_MESSAGE + 1}&$select=id,name,contentType,size,isInline`,
      token
    );
    const allAttachments = parseGraphCollection(payload);
    const attachments = allAttachments.slice(0, MAX_ATTACHMENTS_PER_MESSAGE).map((attachment) => {
      const size = attachmentSize(attachment);
      return {
        id: cleanString(attachment.id, 500),
        name: cleanString(attachment.name, 500),
        contentType: cleanString(attachment.contentType, 200),
        size,
        isInline: Boolean(attachment.isInline),
        contentBytes: "",
        attachmentType: cleanString(attachment["@odata.type"], 120),
        isPdf: isPdfAttachment(attachment),
        isSupported: isSupportedAttachment(attachment)
      };
    });
    attachments.truncated = Boolean(payload["@odata.nextLink"] || allAttachments.length > MAX_ATTACHMENTS_PER_MESSAGE);
    return attachments;
  }

  async function fetchAttachment(token, messageId, attachment) {
    let fullAttachment = attachment;
    if (!fullAttachment.contentBytes && attachment.id) {
      const payload = await graphGet(
        `${mailboxMailApiPath()}/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachment.id)}`,
        token
      );
      fullAttachment = {
        ...attachment,
        contentBytes: String(payload.contentBytes || ""),
        contentType: cleanString(payload.contentType, 200),
        name: cleanString(payload.name, 500),
        size: Number(payload.size) || attachment.size || 0,
        isInline: Boolean(payload.isInline),
        isPdf: isPdfAttachment(payload),
        isSupported: isSupportedAttachment(payload)
      };
    }
    if (!fullAttachment.contentBytes) {
      throw graphError(`Attachment data was not available for ${attachment.name || "attachment"}.`, 502);
    }
    return {
      id: fullAttachment.id,
      name: fullAttachment.name,
      contentType: fullAttachment.contentType || "application/octet-stream",
      size: fullAttachment.size,
      contentBytes: fullAttachment.contentBytes,
      isInline: fullAttachment.isInline,
      isPdf: Boolean(fullAttachment.isPdf),
      isSupported: Boolean(fullAttachment.isSupported)
    };
  }

  async function previewIntakeMessages({ selectMessage } = {}) {
    const token = await getAccessToken();
    const { canonicalMailboxId, ...folder } = await resolveFolder(token);
    const selection = selectMessage ? await listSelectedMessagesInFolder(token, folder.id, selectMessage, canonicalMailboxId) : null;
    // Resolve eligible message details serially so one preview cannot burst Graph
    // with up to maxMessagesPerRun concurrent requests.
    const messages = [];
    if (selection) {
      for (const candidate of selection.messages) {
        messages.push(await readSelectedMessage(token, folder.id, candidate, selectMessage));
      }
    } else {
      messages.push(...await listMessagesInFolder(token, folder.id));
    }
    const previews = [];
    let projectedRunBytes = 0;
    for (const message of messages) {
      const attachments = message.hasAttachments ? await listAttachments(token, message.id) : [];
      let projectedMessageBytes = 0;
      const attachmentPreviews = attachments.map((attachment) => {
        const outcome = attachmentPreviewOutcome(attachment, projectedMessageBytes, projectedRunBytes);
        projectedMessageBytes += outcome.countedBytes;
        projectedRunBytes += outcome.countedBytes;
        return {
          id: attachment.id,
          name: attachment.name,
          contentType: attachment.contentType,
          size: attachment.size,
          isInline: attachment.isInline,
          isPdf: attachment.isPdf,
          isSupported: attachment.isSupported,
          status: outcome.status,
          reason: outcome.reason,
          projectedCountedBytes: outcome.countedBytes
        };
      });
      previews.push({
        graphMessageId: message.id,
        internetMessageId: message.internetMessageId,
        conversationId: message.conversationId,
        sender: message.sender,
        senderName: message.senderName,
        subject: message.subject,
        receivedDateTime: message.receivedDateTime,
        attachmentCount: attachments.length,
        attachmentCountTruncated: Boolean(attachments.truncated),
        attachments: attachmentPreviews,
        projectedMessageAttachmentBytes: projectedMessageBytes,
        projectedRunAttachmentBytesAfterMessage: projectedRunBytes
      });
    }
    return {
      mailbox: config.mailboxUser,
      folder,
      maxMessagesPerRun: config.maxMessagesPerRun,
      limits: {
        maxPdfBytes: MAX_ATTACHMENT_PDF_BYTES,
        maxOtherFileBytes: MAX_ATTACHMENT_FILE_BYTES,
        maxMessageBytes: MAX_ATTACHMENT_MESSAGE_BYTES,
        maxRunBytes: MAX_ATTACHMENT_RUN_BYTES,
        maxAttachmentsPerMessage: MAX_ATTACHMENTS_PER_MESSAGE
      },
      ...(selection ? { scannedMessages: selection.scannedMessages, scanLimitReached: selection.scanLimitReached } : {}),
      messages: previews
    };
  }


  // Bounded historical discovery. Reuse the validated chronological routing
  // cursor in memory only; never hand a historical cursor to the live poller.
  async function previewHistoricalIntakeMessages({ since, until, selectMessage } = {}) {
    const start=Date.parse(since), end=Date.parse(until);
    if (typeof selectMessage!=="function" || !Number.isFinite(start) || !Number.isFinite(end) ||
        end<=start || end-start>31*86400000) throw graphError("A bounded historical window and scoped selector are required.",400);
    const token=await getAccessToken();
    const {canonicalMailboxId,...folder}=await resolveFolder(token);
    const selected=[],seen=new Set(),seenCursors=new Set();
    const maxPages=12,maxCandidates=20,routingPageSize=50;
    let continuationCursor="",scannedMessages=0,pagesScanned=0,scanLimitReached=false,reachedEnd=false;
    const inWindow=message=>{
      const stamp=Date.parse(message.receivedDateTime);
      return Number.isFinite(stamp) && stamp>=start && stamp<end &&
        Boolean(message.id && message.internetMessageId);
    };
    const eligible=message=>inWindow(message) && selectMessage(message);
    for (let index=0;index<maxPages;index++) {
      const page=await listScheduledMessages(token,folder.id,{since:new Date(start).toISOString(),continuationCursor,canonicalMailboxId,routingPageSize,
        selectMessage:message=>{
          const stamp=Date.parse(message.receivedDateTime);
          if (Number.isFinite(stamp) && stamp>=end) reachedEnd=true;
          return eligible(message);
        }});
      if (page.scannedMessages>routingPageSize) throw graphError("Historical routing page exceeded its configured limit.",502);
      pagesScanned++;
      scannedMessages+=page.scannedMessages;
      for (const candidate of page.messages) {
        if (seen.has(candidate.internetMessageId)) continue;
        seen.add(candidate.internetMessageId);
        if (selected.length>=maxCandidates) {scanLimitReached=true;break;}
        selected.push(candidate);
      }
      continuationCursor=page.continuationCursor;
      // Ascending Graph query: the end of the chosen window has been reached.
      if (scanLimitReached || !continuationCursor || reachedEnd) break;
      if (selected.length>=maxCandidates || index===maxPages-1) {scanLimitReached=true;break;}
      if (seenCursors.has(continuationCursor)) throw graphError("Historical routing returned a repeated cursor.",502);
      seenCursors.add(continuationCursor);
    }
    const messages=[];
    for (const candidate of selected) {
      // Revalidate folder, both identities, sender, date, and current state.
      // The detail request explicitly excludes body and attachment contents.
      const message=await readSelectedMessage(token,folder.id,candidate,eligible,false);
      messages.push({graphMessageId:message.id,internetMessageId:message.internetMessageId,sender:message.sender,
        subject:message.subject,receivedDateTime:message.receivedDateTime,hasAttachments:message.hasAttachments});
    }
    return {folderName:folder.displayName,scannedMessages,pagesScanned,scanLimitReached,maxPages,maxCandidates,routingPageSize,messages};
  }

  async function fetchIntakeMessages({ since = "", continuationCursor = "", selectMessage } = {}) {
    if ((since || continuationCursor) && typeof selectMessage !== "function") {
      throw graphError("Scheduled intake requires a scoped message selector.", 400);
    }
    const token = await getAccessToken();
    const { canonicalMailboxId, ...folder } = await resolveFolder(token);
    const scheduledPage = since || continuationCursor
      ? await listScheduledMessages(token, folder.id, { since, continuationCursor, canonicalMailboxId, selectMessage })
      : null;
    const selection = !scheduledPage && selectMessage ? await listSelectedMessagesInFolder(token, folder.id, selectMessage, canonicalMailboxId) : null;
    const messages = scheduledPage
      ? scheduledPage.messages
      : selection ? selection.messages : await listMessagesInFolder(token, folder.id);
    const messagesWithAttachments = [];
    let runAttachmentBytes = 0;
    for (const candidate of messages) {
      const message = selection || scheduledPage ? await readSelectedMessage(token, folder.id, candidate, selectMessage, true) : candidate;
      const attachments = message.hasAttachments ? await listAttachments(token, message.id) : [];
      const preservedAttachments = [];
      const pdfAttachments = [];
      const skippedAttachments = [];
      const unresolvedAttachments = [];
      let messageAttachmentBytes = 0;
      if (attachments.truncated) {
        unresolvedAttachments.push({
          name: "Additional attachments",
          contentType: "",
          preservationStatus: "unresolved",
          reason: `Message attachment count exceeds the ${MAX_ATTACHMENTS_PER_MESSAGE}-file limit.`
        });
      }
      for (const attachment of attachments) {
        if (attachment.isInline) {
          skippedAttachments.push({ name: attachment.name, contentType: attachment.contentType, reason: "Inline attachment ignored." });
          continue;
        }
        if (!attachment.isSupported) {
          unresolvedAttachments.push({
            id: attachment.id,
            name: attachment.name,
            contentType: attachment.contentType,
            size: attachment.size,
            attachmentType: attachment.attachmentType,
            preservationStatus: "unresolved",
            reason: "Unsupported attachment type was not parsed or downloaded."
          });
          continue;
        }
        if (attachmentSize(attachment) === null) {
          unresolvedAttachments.push({
            ...attachment,
            contentBytes: "",
            preservationStatus: "unresolved",
            reason: invalidAttachmentSizeReason()
          });
          continue;
        }
        if (attachment.size > maxAttachmentBytes(attachment)) {
          unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: attachmentLimitReason(attachment) });
          continue;
        }
        if (messageAttachmentBytes + attachment.size > MAX_ATTACHMENT_MESSAGE_BYTES) {
          unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: "Attachment exceeds the 30 MB per-message limit." });
          continue;
        }
        if (runAttachmentBytes + attachment.size > MAX_ATTACHMENT_RUN_BYTES) {
          unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: "Attachment exceeds the 50 MB per-run limit." });
          continue;
        }
        try {
          const fetched = await fetchAttachment(token, message.id, attachment);
          const actualSize = decodedByteLength(fetched.contentBytes);
          if (!actualSize || actualSize > maxAttachmentBytes(fetched) || messageAttachmentBytes + actualSize > MAX_ATTACHMENT_MESSAGE_BYTES || runAttachmentBytes + actualSize > MAX_ATTACHMENT_RUN_BYTES) {
            unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: "Attachment data exceeded a configured preservation limit." });
            continue;
          }
          const preserved = { ...fetched, size: actualSize, preservationStatus: "preserved", extractionStatus: fetched.isPdf ? "pending" : "not-parsed" };
          messageAttachmentBytes += actualSize;
          runAttachmentBytes += actualSize;
          preservedAttachments.push(preserved);
          if (fetched.isPdf) pdfAttachments.push(preserved);
        } catch (error) {
          unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: error.message || "Attachment could not be preserved." });
        }
      }
      messagesWithAttachments.push({
        ...message,
        mailbox: config.mailboxUser,
        folderId: folder.id,
        folderName: folder.displayName,
        attachments: preservedAttachments,
        pdfAttachments,
        skippedAttachments,
        unresolvedAttachments
      });
    }
    return {
      mailbox: config.mailboxUser,
      folder,
      continuationCursor: scheduledPage ? scheduledPage.continuationCursor : "",
      ...(selection ? { scannedMessages: selection.scannedMessages, scanLimitReached: selection.scanLimitReached } : scheduledPage ? { scannedMessages: scheduledPage.scannedMessages, scanLimitReached: false } : {}),
      messages: messagesWithAttachments
    };
  }

  async function fetchIntakeMessageById(messageId, { selectMessage, expectedInternetMessageId = "" } = {}) {
    const cleanMessageId = cleanString(messageId, 500);
    if (!cleanMessageId) throw graphError("A Graph message ID is required for reanalysis.", 400);
    const token = await getAccessToken();
    const folder = await resolveFolder(token);
    if (selectMessage) {
      const metadata = await graphGet(
        `${mailboxMailApiPath()}/messages/${encodeURIComponent(cleanMessageId)}?$select=${routingFields},parentFolderId`,
        token
      );
      const candidate = normalizeGraphMessage(metadata);
      if (cleanString(metadata.parentFolderId, 500) !== folder.id || candidate.id !== cleanMessageId ||
          (expectedInternetMessageId && candidate.internetMessageId !== expectedInternetMessageId) ||
          !selectMessage(candidate)) {
        throw graphError("The source message is outside the configured intake scope.", 403);
      }
    }
    const select = [
      "id", "internetMessageId", "conversationId", "subject", "from", "sender",
      "receivedDateTime", "sentDateTime", "webLink", "hasAttachments", "body", "bodyPreview", "parentFolderId"
    ].join(",");
    const payload = await graphGet(
      `${mailboxMailApiPath()}/messages/${encodeURIComponent(cleanMessageId)}?$select=${select}`,
      token
    );
    if (cleanString(payload.parentFolderId, 500) !== folder.id) {
      throw graphError("The source message is no longer in the configured intake folder.", 409);
    }
    const message = normalizeGraphMessage(payload);
    if (selectMessage && (message.id !== cleanMessageId ||
        (expectedInternetMessageId && message.internetMessageId !== expectedInternetMessageId) || !selectMessage(message))) {
      throw graphError("The source message is outside the configured intake scope.", 403);
    }
    const attachments = message.hasAttachments ? await listAttachments(token, message.id) : [];
    const preservedAttachments = [];
    const pdfAttachments = [];
    const skippedAttachments = [];
    const unresolvedAttachments = [];
    let messageAttachmentBytes = 0;
    if (attachments.truncated) {
      unresolvedAttachments.push({ name: "Additional attachments", preservationStatus: "unresolved", reason: `Message attachment count exceeds the ${MAX_ATTACHMENTS_PER_MESSAGE}-file limit.` });
    }
    for (const attachment of attachments) {
      if (attachment.isInline) {
        skippedAttachments.push({ name: attachment.name, contentType: attachment.contentType, reason: "Inline attachment ignored." });
        continue;
      }
      if (!attachment.isSupported) {
        unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: "Unsupported attachment type was not parsed or downloaded." });
        continue;
      }
      if (attachmentSize(attachment) === null) {
        unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: invalidAttachmentSizeReason() });
        continue;
      }
      if (attachment.size > maxAttachmentBytes(attachment) || messageAttachmentBytes + attachment.size > MAX_ATTACHMENT_MESSAGE_BYTES) {
        unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: attachment.size > maxAttachmentBytes(attachment) ? attachmentLimitReason(attachment) : "Attachment exceeds the 30 MB per-message limit." });
        continue;
      }
      try {
        const fetched = await fetchAttachment(token, message.id, attachment);
        const actualSize = decodedByteLength(fetched.contentBytes);
        if (!actualSize || actualSize > maxAttachmentBytes(fetched) || messageAttachmentBytes + actualSize > MAX_ATTACHMENT_MESSAGE_BYTES) {
          unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: "Attachment data exceeded a configured preservation limit." });
          continue;
        }
        const preserved = { ...fetched, size: actualSize, preservationStatus: "preserved", extractionStatus: fetched.isPdf ? "pending" : "not-parsed" };
        messageAttachmentBytes += actualSize;
        preservedAttachments.push(preserved);
        if (fetched.isPdf) pdfAttachments.push(preserved);
      } catch (error) {
        unresolvedAttachments.push({ ...attachment, contentBytes: "", preservationStatus: "unresolved", reason: error.message || "Attachment could not be preserved." });
      }
    }
    return {
      ...message,
      mailbox: config.mailboxUser,
      folderId: folder.id,
      folderName: folder.displayName,
      attachments: preservedAttachments,
      pdfAttachments,
      skippedAttachments,
      unresolvedAttachments
    };
  }

  return {
    fetchIntakeMessages,
    fetchOpportunityInboxPage,
    fetchIntakeMessageById,
    getAccessToken,
    getSafeConfigStatus,
    isConfigured,
    listAttachments,
    listMessagesInFolder,
    listScheduledMessages,
    previewIntakeMessages,
    previewHistoricalIntakeMessages,
    resolveFolder
  };
}

module.exports = {
  MAX_ATTACHMENT_FILE_BYTES,
  MAX_ATTACHMENT_PDF_BYTES,
  MAX_ATTACHMENT_MESSAGE_BYTES,
  MAX_ATTACHMENT_RUN_BYTES,
  MAX_ATTACHMENTS_PER_MESSAGE,
  attachmentPreviewOutcome,
  createMicrosoftGraphMailService
};


