"use strict";

const MAX_MESSAGES = 50;
const MAX_QUERY_LENGTH = 200;
const MAX_MESSAGE_TEXT_LENGTH = 50000;
const TIME_ZONE = "America/Chicago";
const READABLE_MESSAGE_TEXT = /[^\p{Cc}\p{Cf}\p{M}\p{Z}\uFFFC\uFFFD]/u;

function hasReadableMessageText(value) {
  return typeof value === "string" && READABLE_MESSAGE_TEXT.test(value);
}

function bridgeError(code, message) {
  const error = new Error(message);
  error.code = code;
  return error;
}

function assertExactKeys(value, allowedKeys) {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    throw bridgeError("INVALID_REQUEST", "Invalid request.");
  }
  if (Object.keys(value).some((key) => !allowedKeys.has(key))) {
    throw bridgeError("INVALID_REQUEST", "Invalid request.");
  }
}

function requireThreadId(value) {
  if (typeof value !== "string" || !/^[a-z0-9][a-z0-9_-]{0,63}$/.test(value)) {
    throw bridgeError("INVALID_REQUEST", "Invalid request.");
  }
  return value;
}

function normalizeLimit(value) {
  if (value === undefined) return 20;
  if (!Number.isInteger(value) || value < 1 || value > MAX_MESSAGES) {
    throw bridgeError("INVALID_REQUEST", "Invalid request.");
  }
  return value;
}

function normalizeSearchQuery(value) {
  if (typeof value !== "string" || value.trim().length < 2 || value.length > MAX_QUERY_LENGTH) {
    throw bridgeError("INVALID_REQUEST", "Invalid request.");
  }
  return value.trim();
}

function appleTimestampToCentral(value) {
  if (typeof value !== "number" && typeof value !== "bigint") {
    throw bridgeError("MALFORMED_RECORD", "An allowed message record is malformed.");
  }
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) throw bridgeError("MALFORMED_RECORD", "An allowed message record is malformed.");
  const appleSeconds = Math.abs(numeric) > 100000000000 ? numeric / 1000000000 : numeric;
  const date = new Date((appleSeconds + 978307200) * 1000);
  if (Number.isNaN(date.getTime())) throw bridgeError("MALFORMED_RECORD", "An allowed message record is malformed.");

  const parts = new Intl.DateTimeFormat("en-CA", {
    timeZone: TIME_ZONE,
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hourCycle: "h23",
    timeZoneName: "longOffset"
  }).formatToParts(date);
  const byType = Object.fromEntries(parts.map((part) => [part.type, part.value]));
  const offset = byType.timeZoneName.replace("GMT", "") || "+00:00";
  return `${byType.year}-${byType.month}-${byType.day}T${byType.hour}:${byType.minute}:${byType.second}${offset}`;
}

function createImessageBridgeService({ database, allowlist, logger = null }) {
  if (!database || !allowlist || !Array.isArray(allowlist.threads)) {
    throw bridgeError("INVALID_CONFIGURATION", "The iMessage bridge is not configured.");
  }
  try {
    database.function(
      "imessage_has_readable_text",
      { deterministic: true, directOnly: true },
      (value) => hasReadableMessageText(value) ? 1 : 0
    );
  } catch {
    throw bridgeError("INVALID_CONFIGURATION", "The iMessage bridge is not configured.");
  }
  const allowedThreads = new Map(allowlist.threads.map((thread) => [thread.threadId, thread]));

  function log(event, metadata) {
    if (logger && typeof logger.info === "function") logger.info(event, metadata);
  }

  function inReadSnapshot(operation) {
    try {
      database.exec("BEGIN");
    } catch {
      throw bridgeError("MESSAGES_DATABASE_UNAVAILABLE", "The Messages database is unavailable or incompatible.");
    }
    try {
      const result = operation();
      database.exec("COMMIT");
      return result;
    } catch (error) {
      try { database.exec("ROLLBACK"); } catch {}
      throw error;
    }
  }

  function requireAllowedThread(threadId) {
    const thread = allowedThreads.get(requireThreadId(threadId));
    if (!thread) throw bridgeError("CONVERSATION_NOT_ALLOWED", "Conversation is not allowed.");

    let rows;
    try {
      rows = database.prepare(`
        SELECT CAST(c.ROWID AS TEXT) AS chat_row_id, h.id AS handle
        FROM chat AS c
        LEFT JOIN chat_handle_join AS chj ON chj.chat_id = c.ROWID
        LEFT JOIN handle AS h ON h.ROWID = chj.handle_id
        WHERE c.guid = ?
      `).all(thread.chatGuid);
    } catch {
      throw bridgeError("MESSAGES_DATABASE_UNAVAILABLE", "The Messages database is unavailable or incompatible.");
    }
    const chatRowIds = new Set(rows.map((row) => row.chat_row_id));
    if (chatRowIds.size !== 1) {
      throw bridgeError("MESSAGES_DATABASE_UNAVAILABLE", "The Messages database is unavailable or incompatible.");
    }
    const actualHandles = new Set(rows.map((row) => row.handle));
    const configuredHandles = new Set(thread.participants.map((participant) => participant.handle));
    if (actualHandles.size !== configuredHandles.size || [...actualHandles].some((handle) => !configuredHandles.has(handle))) {
      throw bridgeError("PARTICIPANTS_CHANGED", "Conversation participants do not match the allowlist.");
    }
    return { ...thread, chatRowId: [...chatRowIds][0] };
  }

  function normalizeMessage(row, thread) {
    if (
      typeof row.message_id !== "string" || row.message_id.length === 0 || row.message_id.length > 500 ||
      typeof row.text !== "string" || row.text.length > MAX_MESSAGE_TEXT_LENGTH || !hasReadableMessageText(row.text) ||
      (row.is_from_me !== 0 && row.is_from_me !== 1)
    ) {
      throw bridgeError("MALFORMED_RECORD", "An allowed message record is malformed.");
    }
    const direction = row.is_from_me === 1 ? "sent" : "received";
    let sender = allowlist.selfDisplayName;
    if (direction === "received") {
      const participant = thread.participants.find((item) => item.handle === row.sender_handle);
      if (!participant) throw bridgeError("MALFORMED_RECORD", "An allowed message record is malformed.");
      sender = participant.displayName;
    }
    return {
      threadId: thread.threadId,
      conversationDisplayName: thread.displayName,
      participants: thread.participants.map((participant) => participant.displayName),
      messageId: row.message_id,
      replyToMessageId: typeof row.reply_to_message_id === "string" && row.reply_to_message_id.length > 0
        ? row.reply_to_message_id.slice(0, 500)
        : null,
      sender,
      direction,
      timestamp: appleTimestampToCentral(row.apple_seconds),
      text: row.text
    };
  }

  function selectMessages(thread, { limit, query = null }) {
    const searchClause = query === null ? "" : "AND instr(lower(m.text), lower(?)) > 0";
    const parameters = query === null
      ? [thread.chatRowId, limit]
      : [thread.chatRowId, query, limit];
    let rows;
    try {
      rows = database.prepare(`
        SELECT * FROM (
          SELECT
            m.ROWID AS source_rowid,
            m.guid AS message_id,
            m.thread_originator_guid AS reply_to_message_id,
            m.text AS text,
            CASE
              WHEN typeof(m.date) NOT IN ('integer', 'real') OR m.date = 0 THEN NULL
              WHEN abs(m.date) > 100000000000 THEN m.date / 1000000000.0
              ELSE m.date * 1.0
            END AS apple_seconds,
            m.is_from_me AS is_from_me,
            h.id AS sender_handle
          FROM chat_message_join AS cmj
          JOIN message AS m ON m.ROWID = cmj.message_id
          LEFT JOIN handle AS h ON h.ROWID = m.handle_id
          WHERE cmj.chat_id = ?
            AND m.text IS NOT NULL
            AND length(m.text) > 0
            AND imessage_has_readable_text(m.text) = 1
            AND coalesce(m.associated_message_type, 0) = 0
            AND coalesce(m.item_type, 0) = 0
            AND coalesce(m.date_retracted, 0) = 0
            AND NOT (coalesce(m.is_empty, 0) = 1 AND coalesce(m.date_edited, 0) != 0)
            ${searchClause}
          ORDER BY apple_seconds DESC, m.ROWID DESC
          LIMIT ?
        ) AS recent
        ORDER BY apple_seconds ASC, source_rowid ASC
      `).all(...parameters);
    } catch {
      throw bridgeError("MESSAGES_DATABASE_UNAVAILABLE", "The Messages database is unavailable or incompatible.");
    }
    return rows
      .filter((row) => typeof row.text !== "string" || hasReadableMessageText(row.text))
      .map((row) => normalizeMessage(row, thread));
  }

  function listAllowedMessageThreads(input = {}) {
    assertExactKeys(input, new Set());
    const threads = inReadSnapshot(() => allowlist.threads.map((configured) => {
      const thread = requireAllowedThread(configured.threadId);
      return {
        threadId: thread.threadId,
        displayName: thread.displayName,
        participants: thread.participants.map((participant) => participant.displayName)
      };
    }));
    log("imessage_bridge_list_allowed_threads", { count: threads.length });
    return { threads };
  }

  function readRecentMessages(input) {
    assertExactKeys(input, new Set(["threadId", "limit"]));
    const limit = normalizeLimit(input.limit);
    const messages = inReadSnapshot(() => selectMessages(requireAllowedThread(input.threadId), { limit }));
    log("imessage_bridge_read_recent", { count: messages.length });
    return { messages };
  }

  function searchAllowedMessages(input) {
    assertExactKeys(input, new Set(["threadId", "query", "limit"]));
    const limit = normalizeLimit(input.limit);
    const query = normalizeSearchQuery(input.query);
    const messages = inReadSnapshot(() => selectMessages(requireAllowedThread(input.threadId), { limit, query }));
    log("imessage_bridge_search", { count: messages.length });
    return { messages };
  }

  return Object.freeze({
    listAllowedMessageThreads,
    readRecentMessages,
    searchAllowedMessages
  });
}

module.exports = {
  MAX_MESSAGES,
  appleTimestampToCentral,
  createImessageBridgeService
};

