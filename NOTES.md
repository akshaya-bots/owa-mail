# Outlook web → Exchange: observed call shapes

Recorded 2026-11-07 from a live signed-in page `https://outlook.cloud.microsoft/mail/` (Microsoft 365 work/school
mailbox, Exchange server version 15.21). Header **names** only; no auth values are recorded anywhere.

## Transport
- `POST https://outlook.cloud.microsoft/owa/service.svc?action=<Name>&app=Mail&n=<counter>`
  (`GetTimeZoneOffsets` uses `/owa/published/service.svc`).
- The page sends the JSON request in the `x-owa-urlpostdata` header (URL-encoded) with an empty body.
  A normal JSON POST body is accepted too; owa-mail uses that. The same paths are used on `outlook.office.com`.
- Request header names seen: `action`, `authorization` (Bearer), `content-type`, `ms-cv`, `prefer`,
  `traceparent`, `tracestate`, `x-anchormailbox`, `x-client-version`, `x-owa-actionsource`,
  `x-owa-correlationid`, `x-owa-hosted-ux`, `x-owa-sessionid`, `x-owa-urlpostdata`, `x-req-source`, `x-tenantid`.
- `prefer: IdType="ImmutableId", exchange.behavior="IncludeThirdPartyOnlineMeetingProviders"`, so item ids
  are ImmutableIds and do not change when a message is moved.
- `x-req-source: Mail`. No `x-owa-canary` header and no canary cookie on this host.
- **Cookie-only requests get HTTP 401**: a bearer token is required. owa-mail copies the needed headers
  from one of the page's own `service.svc` requests (in memory), then calls `fetch()` inside the page.
- Most data calls come from a dedicated web worker. Playwright reports them on
  `context.on('request')` once the page's workers are attached, but only while Playwright is pumping
  events, so use `page.wait_for_timeout()` and not `time.sleep()`.
- A fresh tab sends authenticated `service.svc` calls within a few seconds of `goto`.

## Envelope (all EWS-style actions)
```json
{"__type": "<Action>JsonRequest:#Exchange",
 "Header": {"__type": "JsonRequestHeaders:#Exchange", "RequestServerVersion": "V2018_01_08",
            "TimeZoneContext": {"__type": "TimeZoneContext:#Exchange",
                                "TimeZoneDefinition": {"__type": "TimeZoneDefinitionType:#Exchange",
                                                       "Id": "Eastern Standard Time"}}},
 "Body": {"__type": "<Action>Request:#Exchange", ...}}
```
Responses: `{"Header": {...ServerVersionInfo}, "Body": {"ResponseMessages": {"Items": [{"ResponseClass":
"Success"|"Error", "ResponseCode": "NoError", ...}]}}}`.

Property names are OWA enum names: `FolderDisplayName` (not `DisplayName`), `TotalCount`, `UnreadCount`,
`ParentFolderId`, `DistinguishedFolderId`, `FolderClass`, `Subject`, `From`, `Sender`, `DateTimeReceived`,
`IsRead`, `Flag`, `HasAttachments`, `Preview`, `Body`, `ToRecipients`, `CcRecipients`.

## Actions
| action | page uses it for | body (key parts) |
|---|---|---|
| `FindFolder` | folder tree | `FolderShape{BaseShape:IdOnly, AdditionalProperties[...]}`, `Paging: IndexedPageView`, `ParentFolderIds:[DistinguishedFolderId msgfolderroot]`, `Traversal: Deep`, `ReturnParentFolder: true` → `RootFolder.Folders[]` |
| `GetFolder` | counts | `FolderIds:[FolderId]` → `Folders[]{TotalCount, UnreadCount}` |
| `FindConversation` | conversation list (default inbox view) | `ParentFolderId`, `ConversationShape`, `ShapeName: ReactConversationListView`, `Paging: SeekToConditionPageView` |
| `FindItem` | message list | `ParentFolderIds`, `ItemShape`, `Paging: IndexedPageView{MaxEntriesReturned}`, `SortOrder`, `Traversal: Shallow`, `ViewFilter` → `RootFolder.Items[]` (`Message:#Exchange`) |
| `GetItem` | message details | `ItemShape{BaseShape, BodyType, AdditionalProperties}`, `ItemIds` → `Items[]`. Does not change read state (verified live). |
| `GetInboxRule` | Settings › Rules | **not** Body-wrapped: `{"__type":"GetInboxRuleRequest:#Exchange","Header":{...},"UseServerRulesLoader":true}` → `{"InboxRuleCollection":{"InboxRules":[...]|null},"WasSuccessful":true,"ErrorMessage":null}` |

Built by owa-mail on the same envelope and verified live (not observed from the page UI):
- `FindItem` + `Restriction` (`IsEqualTo IsRead false` for `--unread`; `Or[Contains Subject, Contains Body]`
  Substring/IgnoreCase for `search`). EWS `QueryString` was silently ignored (0 hits) or returned HTTP 400.
- `MoveItem`: `ToFolderId: TargetFolderId{BaseFolderId: FolderId}`, `ItemIds`, `ReturnNewItemIds: true`.
  The distinguished name `archive` resolves to the Archive folder.
- `UpdateItem`: `ItemChanges[{ItemId, Updates[SetItemField{Path: PropertyUri IsRead|Flag, Item: Message{...}}]}]`,
  `ConflictResolution: AlwaysOverwrite`, `MessageDisposition: SaveOnly`, `SuppressReadReceipts: true`.
- `CreateFolder`: `ParentFolderId: TargetFolderId`, `Folders:[{__type: Folder:#Exchange, DisplayName}]`.
- `NewInboxRule` (not Body-wrapped, like GetInboxRule): `{"InboxRule": {"Name", "FromAddressContainsWords"|
  "SubjectContainsWords", "MoveToFolder": {"RawIdentity": <folder id>}, "MarkAsRead", "StopProcessingRules"}}`.
  A `From` condition with `nobody@example.invalid` was rejected ("user wasn't found"), hence
  `FromAddressContainsWords`.
- `RemoveInboxRule`: `{"Identity": {"RawIdentity", "DisplayName"}}` exactly as returned by `GetInboxRule`.
- Rule objects carry `ForwardTo`, `ForwardAsAttachmentTo`, `RedirectTo`, `SendTextMessageNotificationTo`,
  `DeleteMessage`, `SoftDeleteMessage`, `PermanentDelete`, `MoveToFolder`, `MarkAsRead`, `Description{
  ConditionDescriptions, ActionDescriptions, ExceptionDescriptions}`, `Identity{RawIdentity, DisplayName}`, ...

## v2 shapes (2026-11-08)
Found in Outlook web's own lazy-loaded JS chunks (fetched read-only from the page's CDN, grepped for the action
names; chunk names/hashes change with every OWA build), then built by owa-mail and verified live where marked.
- **Draft / reply draft** (compose `CreateItem`, verified live): `{MessageDisposition: "SaveOnly"|"SendAndSaveCopy",
  ComposeOperation: "newMail", Items:[item], SavedItemFolderId, SuppressMarkAsReadOnReplyOrForward, ...}`. `item` is
  `Message:#Exchange{Subject, Body, ToRecipients, CcRecipients, BccRecipients}` or `ReplyToItem:#Exchange` /
  `ReplyAllToItem:#Exchange{ReferenceItemId{Id, ChangeKey}, NewBodyContent}`; Exchange builds the quoted original
  (separator line + From/Sent/To/Subject) under the new text, as Outlook web shows it. owa-mail always sends
  `SaveOnly` + `SavedItemFolderId: drafts` + `SuppressMarkAsReadOnReplyOrForward: true` (the replied-to message keeps
  its read state, verified) and an HTML body made with Outlook web's own text-to-HTML escaping.
- **Sending a saved draft** (NOT verified live by design; only the human's tap runs it): Outlook web's EWS path is
  `UpdateItem{ItemChanges:[{ItemId{Id, ChangeKey}, Updates:[...]}], ConflictResolution, MessageDisposition:
  "SendAndSaveCopy", ComposeOperation: "newMail", ...}`. (Its other route is a GraphQL `SendItem` mutation, not
  `service.svc`.) owa-mail's approved send uses that UpdateItem with one no-op update (`IsRead: true`),
  `ConflictResolution: NeverOverwrite` and the ChangeKey read at approval time, so an edit after the hash check makes
  Exchange refuse (`ErrorIrresolvableConflict`) instead of sending.
- **Conversation** (`GetConversationItems`, verified live but not used): `{Conversations:[{__type:
  ConversationRequestType, ConversationId}], ItemShape, ShapeName: "ItemPart", SortOrder: "DateOrderAscending",
  MaxItemsToReturn, Action: "ReturnRootNode", FoldersToIgnore, ReturnSubmittedItems: true, ReturnDeletedItems}` →
  `Conversation.ConversationNodes[].Items[]`. `thread` instead uses a multi-folder `FindItem` with
  `IsEqualTo ConversationId`, which gives each message's folder directly.
- **Multi-folder FindItem** (verified): several `ParentFolderIds` in one request → one response message per folder,
  in request order, each paged separately (`IndexedPageView`, `IncludesLastItemInRange`).
- **No ParentFolderId**: this server never returns `ParentFolderId` (FindItem, GetItem, GetConversationItems). A
  message's folder = the folder whose `PR_SOURCE_KEY` (ExtendedFieldURI `0x65E0`, Binary, on FindFolder) equals the
  item's `PR_PARENT_SOURCE_KEY` (`0x65E1`). (`PR_ENTRYID`/`PR_PARENT_ENTRYID` did not match.) `delete` records the
  original folder this way.
- **Sender filters** (verified): `Contains` on `From` matches address fragments (e.g. part of a domain) but not a
  full external address (a real `notifications@<vendor domain>` address → 0 hits) and not display names. Full addresses match
  `PR_SENDER_SMTP_ADDRESS` `0x5D01` / `PR_SENT_REPRESENTING_SMTP_ADDRESS` `0x5D02`; names match `PR_SENDER_NAME`
  `0x0C1A` / `PR_SENT_REPRESENTING_NAME` `0x0042` (all String). `--from` ORs all five.
- **Recipient filters**: `Contains` on `ToRecipients`/`CcRecipients` silently returns 0; `IsEqualTo` gives
  `ErrorUnsupportedPathForQuery`. FindItem returns `DisplayTo`/`DisplayCc` (names only), never recipient addresses.
  So `--to` and `history` check `DisplayTo`/`DisplayCc`, then GetItem `ToRecipients/CcRecipients/BccRecipients` in
  batches of 100 for the rest (client-side).
- **Dates**: `IsGreaterThanOrEqualTo` / `IsLessThan` on `DateTimeReceived` with `YYYY-MM-DDT00:00:00` (in the
  header's time zone, `OWA_MAIL_TIMEZONE`).
- **Attachments**: GetItem `Attachments` → `[{Name, Size, ContentType, ContentId, AttachmentId, ...}]`; owa-mail
  shows Name and Size only and downloads nothing.
- **IsDraft** is returned by GetItem (true for drafts, false for received mail).

Mailbox-level forwarding (set by an admin or in Settings › Forwarding) is not an inbox rule and does not show in
`GetInboxRule`. owa-mail neither reads nor changes mailbox forwarding.

## Signed out
Cookie-only or expired-token calls return HTTP 401 (440 is OWA's session-timeout code). A signed-out page
redirects to `login.microsoftonline.com`.
