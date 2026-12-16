const test = require("node:test");
const assert = require("node:assert/strict");
const {
  MAX_ATTACHMENT_MESSAGE_BYTES,
  MAX_ATTACHMENT_PDF_BYTES,
  MAX_ATTACHMENT_RUN_BYTES,
  MAX_ATTACHMENTS_PER_MESSAGE,
  createMicrosoftGraphMailService
} = require("../services/microsoftGraphMailService");

function graphResponse(payload, status = 200, headers = {}) {
  return {
    ok: status >= 200 && status < 300,
    status,
    headers: {
      get: (name) => headers[String(name).toLowerCase()] || ""
    },
    text: async () => JSON.stringify(payload)
  };
}

function createFetchMock(responses) {
  const calls = [];
  const fetchImpl = async (url, options = {}) => {
    calls.push({ url: String(url), options });
    const next = responses.shift();
    if (!next) {
      throw new Error(`Unexpected fetch call: ${url}`);
    }
    return typeof next === "function" ? next(url, options) : next;
  };
  fetchImpl.calls = calls;
  return fetchImpl;
}

test("Microsoft Graph mail service uses client credentials and preserves supported non-inline attachments", async () => {
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token-value" }),
    graphResponse({
      value: [
        { id: "folder-1", displayName: "AI Investment Updates" },
        { id: "other-folder", displayName: "Inbox" }
      ]
    }),
    graphResponse({
      value: [
        {
          id: "message-1",
          internetMessageId: "<message-1@example.test>",
          conversationId: "conversation-1",
          subject: "Healing Innovations update",
          from: { emailAddress: { address: "sender@example.test", name: "Sender" } },
          receivedDateTime: "2026-08-28T12:00:00Z",
          hasAttachments: true,
          body: { contentType: "html", content: "<p>Quarterly investment update.</p>" },
          bodyPreview: "Quarterly investment update."
        }
      ]
    }),
    graphResponse({
      value: [
        {
          id: "attachment-1",
          name: "Board Deck.pdf",
          contentType: "application/pdf",
          size: 123,
          isInline: false,
          contentBytes: Buffer.from("pdf").toString("base64")
        },
        {
          id: "attachment-2",
          name: "logo.png",
          contentType: "image/png",
          size: 5,
          isInline: true
        },
        {
          id: "attachment-3",
          name: "notes.docx",
          contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          size: 55,
          isInline: false
        }
      ]
    }),
    graphResponse({
      id: "attachment-1",
      name: "Board Deck.pdf",
      contentType: "application/pdf",
      size: 123,
      isInline: false,
      contentBytes: Buffer.from("pdf").toString("base64")
    }),
    graphResponse({
      id: "attachment-3",
      name: "notes.docx",
      contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      size: 55,
      isInline: false,
      contentBytes: Buffer.from("docx").toString("base64")
    })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant-id",
    clientId: "client-id",
    clientSecret: "client-secret",
    mailboxUser: "updates@example.test",
    folderName: "AI Investment Updates",
    fetchImpl,
    graphBaseUrl: "https://graph.test/v1.0",
    tokenBaseUrl: "https://login.test"
  });

  const result = await service.fetchIntakeMessages();

  assert.equal(result.mailbox, "updates@example.test");
  assert.equal(result.folder.displayName, "AI Investment Updates");
  assert.equal(result.messages.length, 1);
  assert.equal(result.messages[0].pdfAttachments.length, 1);
  assert.equal(result.messages[0].pdfAttachments[0].name, "Board Deck.pdf");
  assert.equal(result.messages[0].attachments.length, 2);
  assert.equal(result.messages[0].attachments[1].name, "notes.docx");
  assert.equal(result.messages[0].attachments[1].extractionStatus, "not-parsed");
  assert.equal(result.messages[0].skippedAttachments.length, 1);
  assert.equal(result.messages[0].unresolvedAttachments.length, 0);
  assert.match(fetchImpl.calls[0].url, /\/tenant-id\/oauth2\/v2\.0\/token$/);
  assert.match(fetchImpl.calls[0].options.body, /grant_type=client_credentials/);
  assert.match(fetchImpl.calls[0].options.body, /scope=https%3A%2F%2Fgraph\.microsoft\.com%2F\.default/);
  assert.equal(
    fetchImpl.calls.some((call) => /\/users\/updates%40example\.test\?\$select=id/.test(call.url)),
    false
  );
  assert.match(fetchImpl.calls[1].url, /\/users\/updates%40example\.test\/mailFolders\?\$top=100$/);
  assert.match(fetchImpl.calls[2].url, /mailFolders\/folder-1\/messages/);
  assert.match(fetchImpl.calls[3].url, /\/users\/updates%40example\.test\/messages\/message-1\/attachments\?\$top=21&\$select=/);
  assert.equal(fetchImpl.calls.every((call) => !call.options.method || call.options.method === "GET" || call.url.includes("oauth2")), true);
});

test("Microsoft Graph mail APIs address configured mailbox UPN directly without directory lookup", async () => {
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token-value" }),
    graphResponse({
      value: [{ id: "folder-1", displayName: "AI Investment Updates" }]
    }),
    graphResponse({
      value: [
        {
          id: "message-1",
          internetMessageId: "<message-1@example.test>",
          subject: "Update",
          from: { emailAddress: { address: "sender@example.test" } },
          receivedDateTime: "2026-08-28T12:00:00Z",
          hasAttachments: true,
          body: { contentType: "text", content: "Update" }
        }
      ]
    }),
    graphResponse({
      value: [
        {
          id: "attachment-1",
          name: "Deck.pdf",
          contentType: "application/pdf",
          size: 3,
          isInline: false,
          contentBytes: Buffer.from("pdf").toString("base64")
        }
      ]
    }),
    graphResponse({
      id: "attachment-1",
      name: "Deck.pdf",
      contentType: "application/pdf",
      size: 3,
      isInline: false,
      contentBytes: Buffer.from("pdf").toString("base64")
    })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant-id",
    clientId: "client-id",
    clientSecret: "client-secret",
    mailboxUser: "updates+ai@example.test",
    folderName: "AI Investment Updates",
    fetchImpl,
    graphBaseUrl: "https://graph.test/v1.0",
    tokenBaseUrl: "https://login.test"
  });

  await service.fetchIntakeMessages();

  const urls = fetchImpl.calls.map((call) => call.url);
  assert.equal(urls.some((url) => /\/users\/[^/]+\?\$select=id/.test(url)), false);
  assert.match(urls[1], /\/users\/updates%2Bai%40example\.test\/mailFolders\?\$top=100$/);
  assert.match(urls[2], /\/users\/updates%2Bai%40example\.test\/mailFolders\/folder-1\/messages/);
  assert.match(urls[3], /\/users\/updates%2Bai%40example\.test\/messages\/message-1\/attachments\?\$top=21&\$select=/);
});

test("Microsoft Graph safe config status does not expose client secret", () => {
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant-id",
    clientId: "client-id",
    clientSecret: "client-secret",
    mailboxUser: "updates@example.test",
    folderName: "AI Investment Updates",
    fetchImpl: async () => graphResponse({})
  });

  const status = service.getSafeConfigStatus();

  assert.equal(status.configured, true);
  assert.equal(status.mailboxUser, "updates@example.test");
  assert.equal(status.folderName, "AI Investment Updates");
  assert.equal(Object.prototype.hasOwnProperty.call(status, "clientSecret"), false);
  assert.equal(JSON.stringify(status).includes("client-secret"), false);
});

test("Microsoft Graph throttling returns a safe retry message", async () => {
  const fetchImpl = createFetchMock([
    graphResponse({ error: { message: "Too many requests" } }, 429, { "retry-after": "30" })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant-id",
    clientId: "client-id",
    clientSecret: "client-secret",
    mailboxUser: "updates@example.test",
    fetchImpl,
    tokenBaseUrl: "https://login.test"
  });

  await assert.rejects(
    () => service.getAccessToken(),
    /Microsoft Graph request was throttled\. Retry after 30 seconds\./
  );
});

test("PDF attachment limits accept 25 MB while keeping conservative message, run, and count caps", async () => {
  const pdfBytes = Buffer.concat([
    Buffer.from("%PDF-", "latin1"),
    Buffer.alloc(MAX_ATTACHMENT_PDF_BYTES - 5)
  ]);
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token-value" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "AI Investment Updates" }] }),
    graphResponse({ value: [{
      id: "message-1", internetMessageId: "<message-1@example.test>", subject: "Opportunity",
      from: { emailAddress: { address: "sender@example.test" } }, receivedDateTime: "2026-09-16T12:00:00Z",
      hasAttachments: true, body: { contentType: "text", content: "Opportunity" }
    }] }),
    graphResponse({ value: [
      { id: "deck", name: "InvestorDeck.pdf", contentType: "application/pdf", size: MAX_ATTACHMENT_PDF_BYTES, isInline: false }
    ] }),
    graphResponse({
      id: "deck", name: "InvestorDeck.pdf", contentType: "application/pdf",
      size: MAX_ATTACHMENT_PDF_BYTES, isInline: false, contentBytes: pdfBytes.toString("base64")
    })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant", clientId: "client", clientSecret: "secret", mailboxUser: "updates@example.test",
    fetchImpl, graphBaseUrl: "https://graph.test/v1.0", tokenBaseUrl: "https://login.test"
  });

  const result = await service.fetchIntakeMessages();

  assert.equal(result.messages[0].pdfAttachments.length, 1);
  assert.equal(result.messages[0].pdfAttachments[0].size, MAX_ATTACHMENT_PDF_BYTES);
  assert.equal(result.messages[0].unresolvedAttachments.length, 0);
  assert.equal(MAX_ATTACHMENT_MESSAGE_BYTES, 30 * 1024 * 1024);
  assert.equal(MAX_ATTACHMENT_RUN_BYTES, 50 * 1024 * 1024);
  assert.equal(MAX_ATTACHMENTS_PER_MESSAGE, 20);
});

test("oversized and unsupported attachments are visible as unresolved without download", async () => {
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token-value" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "AI Investment Updates" }] }),
    graphResponse({ value: [{
      id: "message-1", internetMessageId: "<message-1@example.test>", subject: "Opportunity",
      from: { emailAddress: { address: "sender@example.test" } }, receivedDateTime: "2026-09-16T12:00:00Z",
      hasAttachments: true, body: { contentType: "text", content: "Opportunity" }
    }] }),
    graphResponse({ value: [
      { id: "large", name: "LargeDeck.pdf", contentType: "application/pdf", size: 26 * 1024 * 1024, isInline: false },
      { id: "unsafe", name: "script.exe", contentType: "application/octet-stream", size: 100, isInline: false }
    ] })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant", clientId: "client", clientSecret: "secret", mailboxUser: "updates@example.test",
    fetchImpl, graphBaseUrl: "https://graph.test/v1.0", tokenBaseUrl: "https://login.test"
  });
  const result = await service.fetchIntakeMessages();
  assert.equal(result.messages[0].attachments.length, 0);
  assert.equal(result.messages[0].unresolvedAttachments.length, 2);
  assert.match(result.messages[0].unresolvedAttachments[0].reason, /25 MB/);
  assert.match(result.messages[0].unresolvedAttachments[1].reason, /Unsupported/);
  assert.equal(fetchImpl.calls.length, 4);
});

test("invalid attachment sizes fail closed without changing byte budgets or downloading content", async () => {
  const graphResponses = () => [
    graphResponse({ access_token: "token-value" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "AI Investment Updates" }] }),
    graphResponse({ value: [{
      id: "message-1", internetMessageId: "<message-1@example.test>", subject: "Opportunity",
      from: { emailAddress: { address: "sender@example.test" } }, receivedDateTime: "2026-09-16T12:00:00Z",
      hasAttachments: true, body: { contentType: "text", content: "Opportunity" }
    }] }),
    graphResponse({ value: [
      { id: "negative", name: "Negative.pdf", contentType: "application/pdf", size: -1024, isInline: false },
      { id: "missing", name: "Missing.pdf", contentType: "application/pdf", isInline: false },
      { id: "fractional", name: "Fractional.pdf", contentType: "application/pdf", size: 1.5, isInline: false },
      { id: "string", name: "String.pdf", contentType: "application/pdf", size: "1024", isInline: false },
      { id: "unsafe", name: "Unsafe.pdf", contentType: "application/pdf", size: Number.MAX_SAFE_INTEGER + 1, isInline: false }
    ] })
  ];
  const createService = (fetchImpl) => createMicrosoftGraphMailService({
    tenantId: "tenant", clientId: "client", clientSecret: "secret", mailboxUser: "updates@example.test",
    fetchImpl, graphBaseUrl: "https://graph.test/v1.0", tokenBaseUrl: "https://login.test"
  });

  const previewFetch = createFetchMock(graphResponses());
  const preview = await createService(previewFetch).previewIntakeMessages();
  assert.deepEqual(
    preview.messages[0].attachments.map((attachment) => attachment.status),
    ["unresolved", "unresolved", "unresolved", "unresolved", "unresolved"]
  );
  assert.deepEqual(
    preview.messages[0].attachments.map((attachment) => attachment.projectedCountedBytes),
    [0, 0, 0, 0, 0]
  );
  assert.deepEqual(
    preview.messages[0].attachments.map((attachment) => attachment.size),
    [null, null, null, null, null]
  );
  assert.equal(preview.messages[0].projectedMessageAttachmentBytes, 0);
  assert.equal(preview.messages[0].projectedRunAttachmentBytesAfterMessage, 0);

  const intakeFetch = createFetchMock(graphResponses());
  const intake = await createService(intakeFetch).fetchIntakeMessages();
  assert.equal(intake.messages[0].attachments.length, 0);
  assert.equal(intake.messages[0].unresolvedAttachments.length, 5);
  assert.equal(
    intake.messages[0].unresolvedAttachments.every((attachment) => /size metadata/.test(attachment.reason)),
    true
  );
  assert.equal(intakeFetch.calls.length, 4);

  const reanalysisFetch = createFetchMock([
    graphResponse({ access_token: "token-value" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "AI Investment Updates" }] }),
    graphResponse({
      id: "message-1", parentFolderId: "folder-1", internetMessageId: "<message-1@example.test>",
      subject: "Opportunity", from: { emailAddress: { address: "sender@example.test" } },
      receivedDateTime: "2026-09-16T12:00:00Z", hasAttachments: true,
      body: { contentType: "text", content: "Opportunity" }
    }),
    graphResponse({ value: [
      { id: "string", name: "String.pdf", contentType: "application/pdf", size: "1024", isInline: false }
    ] })
  ]);
  const reanalysis = await createService(reanalysisFetch).fetchIntakeMessageById("message-1");
  assert.equal(reanalysis.attachments.length, 0);
  assert.equal(reanalysis.unresolvedAttachments.length, 1);
  assert.match(reanalysis.unresolvedAttachments[0].reason, /size metadata/);
  assert.equal(reanalysisFetch.calls.length, 4);
});

test("intake preview reads message and attachment metadata without downloading attachment content", async () => {
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token-value" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "AI Investment Updates" }] }),
    graphResponse({ value: [{
      id: "attainable-graph-id",
      internetMessageId: "<attainable@example.test>",
      conversationId: "conversation-1",
      subject: "Attainable Living LLC",
      from: { emailAddress: { address: "cleseberg@thesignatry.com", name: "Colby Leseberg" } },
      receivedDateTime: "2026-09-18T16:00:00Z",
      hasAttachments: true,
      body: { contentType: "text", content: "Private source content" }
    }] }),
    graphResponse({ value: [
      { id: "deck", name: "Attainable Living Deck.pdf", contentType: "application/pdf", size: 24 * 1024 * 1024, isInline: false },
      { id: "logo", name: "logo.png", contentType: "image/png", size: 1000, isInline: true }
    ] })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant", clientId: "client", clientSecret: "secret", mailboxUser: "updates@example.test",
    fetchImpl, graphBaseUrl: "https://graph.test/v1.0", tokenBaseUrl: "https://login.test", maxMessagesPerRun: 7
  });

  const result = await service.previewIntakeMessages();

  assert.equal(fetchImpl.calls.length, 4);
  assert.equal(fetchImpl.calls.some((call) => /attachments\/deck$/.test(call.url)), false);
  assert.equal(result.maxMessagesPerRun, 7);
  assert.equal(result.messages[0].graphMessageId, "attainable-graph-id");
  assert.equal(result.messages[0].attachmentCount, 2);
  assert.equal(result.messages[0].attachments[0].status, "eligible");
  assert.equal(result.messages[0].attachments[0].projectedCountedBytes, 24 * 1024 * 1024);
  assert.equal(result.messages[0].attachments[1].status, "skipped");
  assert.equal(Object.prototype.hasOwnProperty.call(result.messages[0], "body"), false);
  assert.equal(Object.prototype.hasOwnProperty.call(result.messages[0].attachments[0], "contentBytes"), false);
});

test("exact-message reanalysis fetches by Graph ID and requires the configured intake folder", async () => {
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token-value" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "AI Investment Updates" }] }),
    graphResponse({
      id: "bep-graph-id", parentFolderId: "folder-1", internetMessageId: "<bep@example.test>",
      subject: "BEP background and teasers", from: { emailAddress: { address: "sender@example.test" } },
      receivedDateTime: "2026-09-22T12:00:00Z", hasAttachments: true,
      body: { contentType: "text", content: "Current status evidence." }
    }),
    graphResponse({ value: [{ id: "deck", name: "BEP Core Fund VIII.pdf", contentType: "application/pdf", size: 3, isInline: false }] }),
    graphResponse({ id: "deck", name: "BEP Core Fund VIII.pdf", contentType: "application/pdf", size: 3, isInline: false, contentBytes: Buffer.from("pdf").toString("base64") })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant", clientId: "client", clientSecret: "secret", mailboxUser: "updates@example.test",
    fetchImpl, graphBaseUrl: "https://graph.test/v1.0", tokenBaseUrl: "https://login.test"
  });
  const message = await service.fetchIntakeMessageById("bep-graph-id");
  assert.equal(message.internetMessageId, "<bep@example.test>");
  assert.equal(message.pdfAttachments.length, 1);
  assert.match(fetchImpl.calls[2].url, /messages\/bep-graph-id\?\$select=/);
  assert.equal(fetchImpl.calls.every((call) => !call.options.method || call.options.method === "GET" || call.url.includes("oauth2")), true);
});

test("fractional message limits are normalized before building the Graph query", async () => {
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token-value" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "AI Investment Updates" }] }),
    graphResponse({ value: [] })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant",
    clientId: "client",
    clientSecret: "secret",
    mailboxUser: "updates@example.test",
    maxMessagesPerRun: "2.9",
    fetchImpl,
    graphBaseUrl: "https://graph.test/v1.0",
    tokenBaseUrl: "https://login.test"
  });

  const result = await service.previewIntakeMessages();

  assert.equal(result.maxMessagesPerRun, 2);
  assert.match(fetchImpl.calls[2].url, /\$top=2&/);
  assert.equal(fetchImpl.calls[2].url.includes("$top=2.9"), false);
});


test("message limit normalization preserves defaults and configured bounds", () => {
  const cases = [
    { value: undefined, expected: 10 },
    { value: "", expected: 10 },
    { value: "not-a-number", expected: 10 },
    { value: "0", expected: 10 },
    { value: "-4.8", expected: 1 },
    { value: "0.9", expected: 1 },
    { value: "50.9", expected: 50 },
    { value: "999", expected: 50 },
    { value: "Infinity", expected: 50 },
    { value: "-Infinity", expected: 1 }
  ];

  for (const { value, expected } of cases) {
    const service = createMicrosoftGraphMailService({ maxMessagesPerRun: value });
    assert.equal(
      service.getSafeConfigStatus().maxMessagesPerRun,
      expected,
      `expected ${String(value)} to normalize to ${expected}`
    );
  }
});

const scheduledSince = "2026-10-29T12:00:00.000Z";
function scheduledCursor(overrides = {}) {
  const query = new URLSearchParams({
    "$skiptoken":"next-page","$select":"id,internetMessageId,from,sender,receivedDateTime",
    "$orderby":"receivedDateTime asc","$filter":"receivedDateTime ge "+scheduledSince,
    ...overrides
  });
  return "https://graph.test/v1.0/users/updates%40example.test/mailFolders/folder-1/messages?" + query;
}
test("scheduled intake selects eligible routing metadata before fetching only approved bodies and attachments", async () => {
  const nextLink = scheduledCursor();
  const approved = scopedMessage("eligible","investor@example.test");
  const outsider = scopedMessage("outside","outside@example.test",{hasAttachments:true});
  const terminal = scopedMessage("terminal","investor@example.test",{hasAttachments:true});
  const fetchImpl = createFetchMock([
    graphResponse({access_token:"token"}),
    graphResponse({value:[{id:"folder-1",displayName:"Inbox"}]}),
    graphResponse({value:[outsider,terminal], "@odata.nextLink":nextLink}),
    graphResponse({access_token:"token"}),
    graphResponse({value:[{id:"folder-1",displayName:"Inbox"}]}),
    graphResponse({value:[approved]}),
    graphResponse({...approved,parentFolderId:"folder-1",subject:"Update",body:{contentType:"text",content:"Investment update"}})
  ]);
  const service=scopedGraphService(fetchImpl);
  const selectMessage=m=>m.sender==="investor@example.test" && m.id!=="terminal";
  const first=await service.fetchIntakeMessages({since:scheduledSince,selectMessage});
  assert.equal(first.messages.length,0);
  assert.equal(first.scannedMessages,2);
  assert.equal(first.continuationCursor,nextLink);
  const pageUrl=new URL(fetchImpl.calls[2].url);
  assert.equal(pageUrl.searchParams.get("$orderby"),"receivedDateTime asc");
  assert.equal(pageUrl.searchParams.get("$filter"),"receivedDateTime ge "+scheduledSince);
  assert.equal(pageUrl.searchParams.get("$select"),"id,internetMessageId,from,sender,receivedDateTime");
  const next=await service.fetchIntakeMessages({since:scheduledSince,continuationCursor:nextLink,selectMessage});
  assert.equal(next.messages.length,1);
  assert.equal(next.messages[0].body,"Investment update");
  assert.equal(next.continuationCursor,"");
  assert.ok(fetchImpl.calls.every(call=>!/(messages\/(outside|terminal)|attachments)/.test(call.url)));
  assert.equal(fetchImpl.calls.filter(call=>/messages\/eligible/.test(call.url)).length,1);
});
test("scheduled intake validates continuation checkpoint, metadata scope and folder before reading any page", async () => {
  for(const cursor of [
    scheduledCursor({"$select":"id,body"}),
    scheduledCursor({"$filter":"receivedDateTime ge 2026-10-28T12:00:00Z"}),
    scheduledCursor({"$orderby":"receivedDateTime desc"}),
    scheduledCursor({"$expand":"attachments"}),
    scheduledCursor().replace("graph.test","attacker.example"),
    scheduledCursor().replace("folder-1","other-folder"),
    "https://graph.test/v1.0/users/updates%40example.test/mailFolders/folder-1/messages?$skiptoken=legacy"
  ]){
    const fetchImpl=createFetchMock([graphResponse({access_token:"token"}),graphResponse({value:[{id:"folder-1",displayName:"Inbox"}]})]);
    await assert.rejects(scopedGraphService(fetchImpl).fetchIntakeMessages({since:scheduledSince,continuationCursor:cursor,selectMessage:()=>true}),/untrusted continuation cursor/);
    assert.equal(fetchImpl.calls.length,2);
  }
});
test("scheduled intake without an explicit scoped selector fails before any Graph request",async()=>{
  const fetchImpl=createFetchMock([]);
  await assert.rejects(scopedGraphService(fetchImpl).fetchIntakeMessages({since:scheduledSince}),/requires a scoped message selector/);
  assert.equal(fetchImpl.calls.length,0);
});

test("exact-message reanalysis leaves failed attachment downloads unresolved", async () => {
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token-value" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "AI Investment Updates" }] }),
    graphResponse({
      id: "message-1", parentFolderId: "folder-1", internetMessageId: "<message-1@example.test>",
      subject: "Quarterly update", from: { emailAddress: { address: "sender@example.test" } },
      receivedDateTime: "2026-10-23T12:00:00Z", hasAttachments: true,
      body: { contentType: "text", content: "Current portfolio update evidence." }
    }),
    graphResponse({
      value: [
        { id: "deck", name: "Board Deck.pdf", contentType: "application/pdf", size: 3, isInline: false },
        { id: "notes", name: "Notes.pdf", contentType: "application/pdf", size: 3, isInline: false }
      ]
    }),
    graphResponse({ error: { message: "Attachment unavailable" } }, 503),
    graphResponse({
      id: "notes", name: "Notes.pdf", contentType: "application/pdf", size: 3,
      isInline: false, contentBytes: Buffer.from("pdf").toString("base64")
    })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant", clientId: "client", clientSecret: "secret", mailboxUser: "updates@example.test",
    fetchImpl, graphBaseUrl: "https://graph.test/v1.0", tokenBaseUrl: "https://login.test"
  });

  const message = await service.fetchIntakeMessageById("message-1");

  assert.equal(message.attachments.length, 1);
  assert.equal(message.attachments[0].name, "Notes.pdf");
  assert.equal(message.pdfAttachments.length, 1);
  assert.equal(message.unresolvedAttachments.length, 1);
  assert.equal(message.unresolvedAttachments[0].name, "Board Deck.pdf");
  assert.equal(message.unresolvedAttachments[0].contentBytes, "");
  assert.equal(message.unresolvedAttachments[0].preservationStatus, "unresolved");
  assert.equal(message.unresolvedAttachments[0].reason, "Attachment unavailable");
});



function scopedMessage(id, sender, extra = {}) {
  return {
    id, internetMessageId: `<${id}@example.test>`,
    from: { emailAddress: { address: sender } },
    ...extra
  };
}

function scopedGraphService(fetchImpl) {
  return createMicrosoftGraphMailService({
    tenantId: "tenant", clientId: "client", clientSecret: "secret",
    mailboxUser: "updates@example.test", folderName: "Inbox", maxMessagesPerRun: 2,
    fetchImpl, graphBaseUrl: "https://graph.test/v1.0", tokenBaseUrl: "https://login.test"
  });
}

test("manual intake pages past unrelated and terminal messages without reading their subjects, bodies or attachments", async () => {
  const outsider = scopedMessage("outside", "unrelated@example.test", { hasAttachments: true });
  const terminal = scopedMessage("terminal", "investor@example.test", { hasAttachments: true });
  const eligible = scopedMessage("eligible", "investor@example.test");
  const eligible2 = scopedMessage("eligible-2", "investor@example.test");
  const later = scopedMessage("later", "investor@example.test");
  const cursor = "https://graph.test/v1.0/users/updates%40example.test/mailFolders/folder-1/messages?$skip=50&$select=id,internetMessageId,from,sender,receivedDateTime";
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "Inbox" }] }),
    graphResponse({ value: [outsider, terminal], "@odata.nextLink": cursor }),
    graphResponse({ value: [eligible, eligible, eligible2, later] }),
    graphResponse({ ...eligible, parentFolderId: "folder-1", body: { content: "Synthetic eligible body" } }),
    graphResponse({ ...eligible2, parentFolderId: "folder-1", body: { content: "Synthetic second body" } })
  ]);
  const result = await scopedGraphService(fetchImpl).fetchIntakeMessages({
    selectMessage: (message) => message.sender === "investor@example.test" && message.id !== "terminal"
  });
  assert.deepEqual(result.messages.map((m) => m.id), ["eligible", "eligible-2"]);
  assert.equal(result.scannedMessages, 5);
  assert.equal(result.scanLimitReached, false);
  assert.equal(result.messages[0].body, "Synthetic eligible body");
  const routingQuery = new URL(fetchImpl.calls[2].url).searchParams.get("$select");
  assert.equal(routingQuery, "id,internetMessageId,from,sender,receivedDateTime");
  assert.equal(fetchImpl.calls[3].url, cursor);
  assert.equal(fetchImpl.calls.length, 6);
  assert.match(fetchImpl.calls[4].url, /messages\/eligible\?\$select=.*body/);
  assert.match(fetchImpl.calls[5].url, /messages\/eligible-2\?\$select=.*body/);
});

test("scoped preview never requests bodies and reads attachment metadata only for eligible sources", async () => {
  const allowed = scopedMessage("allowed", "investor@example.test");
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "Inbox" }] }),
    graphResponse({ value: [scopedMessage("outside", "unrelated@example.test"), allowed] }),
    graphResponse({ ...allowed, parentFolderId: "folder-1", subject: "Synthetic update", hasAttachments: true }),
    graphResponse({ value: [{ id: "a", name: "Synthetic.pdf", contentType: "application/pdf", size: 10 }] })
  ]);
  const result = await scopedGraphService(fetchImpl).previewIntakeMessages({
    selectMessage: (message) => message.sender === "investor@example.test"
  });
  assert.equal(result.messages.length, 1);
  assert.equal(result.messages[0].subject, "Synthetic update");
  assert.equal(result.messages[0].attachmentCount, 1);
  assert.equal(result.scannedMessages, 2);
  assert.equal(fetchImpl.calls.length, 5);
  assert.equal(fetchImpl.calls.slice(2).some((call) => /body|contentBytes|messages\/outside/.test(call.url)), false);
});

test("scoped reanalysis rejects an unapproved sender before downloading its body", async () => {
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "Inbox" }] }),
    graphResponse({ ...scopedMessage("outside", "unrelated@example.test"), parentFolderId: "folder-1" })
  ]);
  await assert.rejects(scopedGraphService(fetchImpl).fetchIntakeMessageById("outside", {
    selectMessage: (message) => message.sender === "investor@example.test"
  }), /outside the configured intake scope/);
  assert.equal(fetchImpl.calls.length, 3);
  assert.doesNotMatch(fetchImpl.calls[2].url, /body|subject|attachments/);
});

test("Graph nextLink accepts equivalent encoded and OData mailbox/folder paths for manual preview and intake", async () => {
  const folderId = "AAMkSynthetic_9-AB==";
  const canonicalId = "12345678-1234-1234-1234-1234567890ab";
  const query = "?%24top=50&%24orderby=receivedDateTime%20desc&%24select=id%2CinternetMessageId%2Cfrom%2Csender%2CreceivedDateTime&%24skip=50";
  const paths = [
    "/v1.0/users/updates@example.test/mailfolders/" + folderId + "/messages",
    "/v1.0/users/UPDATES%40EXAMPLE.TEST/mailFolders/" + encodeURIComponent(folderId) + "/messages",
    "/v1.0/users('updates%40example.test')/mailFolders('" + folderId + "')/messages",
    "/v1.0/users/" + canonicalId + "/mailFolders/" + folderId + "/messages",
    "/v1.0/users('" + canonicalId + "')/mailfolders('" + folderId + "')/messages"
  ];
  for (const path of paths) {
    for (const preview of [true, false]) {
      const nextLink = "https://graph.test" + path + query;
      const allowed = scopedMessage("allowed", "investor@example.test");
      const fetchImpl = createFetchMock([
        graphResponse({ access_token: "token" }),
        graphResponse({
          "@odata.context": "https://graph.test/v1.0/$metadata#users('" + canonicalId + "')/mailFolders",
          value: [{ id: folderId, displayName: "Inbox" }]
        }),
        graphResponse({ value: [scopedMessage("outside", "unrelated@example.test")], "@odata.nextLink": nextLink }),
        graphResponse({ value: [allowed] }),
        graphResponse({ ...allowed, parentFolderId: folderId, subject: "Synthetic update", body: { content: "Synthetic body" } })
      ]);
      const service = scopedGraphService(fetchImpl);
      const options = { selectMessage: m => m.sender === "investor@example.test" };
      const result = preview ? await service.previewIntakeMessages(options) : await service.fetchIntakeMessages(options);
      assert.equal(result.messages.length, 1, nextLink);
      assert.equal(result.scannedMessages, 2);
      assert.equal(fetchImpl.calls[3].url, new URL(nextLink).toString());
      assert.equal(fetchImpl.calls[3].options.redirect, "error");
      assert.equal(new URL(fetchImpl.calls[3].url).searchParams.get("$select"), "id,internetMessageId,from,sender,receivedDateTime");
      assert.equal(fetchImpl.calls.length, 5);
      assert.doesNotMatch(fetchImpl.calls[4].url, /messages\/outside/);
      assert.equal("canonicalMailboxId" in result.folder, false);
    }
  }
});

test("manual nextLink rejects wrong origins, resources, unverified mailbox aliases and broader projections before fetching content", async () => {
  const prefix = "https://graph.test/v1.0/users/updates%40example.test/mailFolders/folder-1/messages";
  const query = "?$skip=50&$select=id,internetMessageId,from,sender,receivedDateTime";
  const invalid = [
    prefix.replace("graph.test", "evil.test") + query,
    prefix.replace("https:", "http:") + query,
    prefix.replace("graph.test", "attacker@graph.test") + query,
    prefix.replace("/v1.0/", "/beta/") + query,
    prefix.replace("updates%40example.test", "other%40example.test") + query,
    prefix.replace("updates%40example.test", "12345678-1234-1234-1234-1234567890ab") + query,
    prefix.replace("folder-1", "folder-2") + query,
    prefix.replace("folder-1", "FOLDER-1") + query,
    prefix.replace("folder-1", "folder-1%2Fmessages") + query,
    prefix.replace("/mailFolders/", "/../mailFolders/") + query,
    prefix.replace("/messages", "/messages/other") + query,
    prefix + query + "#unsafe",
    prefix + query + ",body",
    prefix + query + "&$expand=attachments",
    prefix + query + "&$select=body",
    prefix + query + "&$top=500",
    prefix + "?$skip=50",
    prefix + "?$select=id,internetMessageId,from,sender,receivedDateTime"
  ];
  for (const nextLink of invalid) {
    const fetchImpl = createFetchMock([
      graphResponse({ access_token: "token" }),
      graphResponse({
        "@odata.context": "https://untrusted.test/v1.0/$metadata#users('12345678-1234-1234-1234-1234567890ab')/mailFolders",
        value: [{ id: "folder-1", displayName: "Inbox" }]
      }),
      graphResponse({ value: [scopedMessage("allowed", "investor@example.test")], "@odata.nextLink": nextLink })
    ]);
    await assert.rejects(scopedGraphService(fetchImpl).fetchIntakeMessages({ selectMessage: () => true }), /(?:untrusted|invalid) continuation cursor/, nextLink);
    assert.equal(fetchImpl.calls.length, 3, nextLink);
  }
});

test("manual preview honors Retry-After and retries the same scoped Graph read", async () => {
  const delays = [];
  const allowed = scopedMessage("allowed", "investor@example.test");
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "Inbox" }] }),
    graphResponse({ error: { message: "Too many requests" } }, 429, { "retry-after": "6" }),
    graphResponse({ value: [allowed] }),
    graphResponse({ ...allowed, parentFolderId: "folder-1", subject: "Synthetic update" })
  ]);
  const service = createMicrosoftGraphMailService({
    tenantId: "tenant", clientId: "client", clientSecret: "secret",
    mailboxUser: "updates@example.test", folderName: "Inbox",
    fetchImpl, graphBaseUrl: "https://graph.test/v1.0", tokenBaseUrl: "https://login.test",
    sleep: async (ms) => { delays.push(ms); }
  });
  const result = await service.previewIntakeMessages({ selectMessage: m => m.sender === "investor@example.test" });
  assert.deepEqual(delays, [6000]);
  assert.equal(result.messages.length, 1);
  assert.equal(fetchImpl.calls[2].url, fetchImpl.calls[3].url);
  assert.deepEqual(fetchImpl.calls[2].options, fetchImpl.calls[3].options);
  assert.doesNotMatch(fetchImpl.calls[4].url, /body|attachments/);
});

test("Graph read retries are bounded and never shorten a long Retry-After", async () => {
  for (const retryAfter of ["", "30"]) {
    const delays = [];
    const throttle = () => graphResponse({ error: { message: "Too many requests" } }, 429, retryAfter ? { "retry-after": retryAfter } : {});
    const responseCount = retryAfter ? 1 : 3;
    const fetchImpl = createFetchMock([graphResponse({ access_token: "token" }), ...Array.from({ length: responseCount }, throttle)]);
    const service = createMicrosoftGraphMailService({
      tenantId: "tenant", clientId: "client", clientSecret: "secret",
      mailboxUser: "updates@example.test", folderName: "Inbox",
      fetchImpl, graphBaseUrl: "https://graph.test/v1.0", tokenBaseUrl: "https://login.test",
      sleep: async (ms) => { delays.push(ms); }
    });
    await assert.rejects(service.previewIntakeMessages({ selectMessage: () => true }), /Too many requests|throttled/);
    assert.deepEqual(delays, retryAfter ? [] : [1000, 2000]);
    assert.equal(fetchImpl.calls.length, responseCount + 1);
  }
});

test("manual preview fetches selected message details one at a time", async () => {
  const first = scopedMessage("first", "investor@example.test");
  const second = scopedMessage("second", "investor@example.test");
  let active = 0;
  let peak = 0;
  const detail = (message) => async () => {
    active++;
    peak = Math.max(peak, active);
    await new Promise(resolve => setImmediate(resolve));
    active--;
    return graphResponse({ ...message, parentFolderId: "folder-1", subject: "Synthetic update" });
  };
  const fetchImpl = createFetchMock([
    graphResponse({ access_token: "token" }),
    graphResponse({ value: [{ id: "folder-1", displayName: "Inbox" }] }),
    graphResponse({ value: [first, second] }),
    detail(first), detail(second)
  ]);
  const result = await scopedGraphService(fetchImpl).previewIntakeMessages({ selectMessage: m => m.sender === "investor@example.test" });
  assert.equal(result.messages.length, 2);
  assert.equal(peak, 1);
});
