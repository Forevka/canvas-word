// @forevka/wordcanvas-server — the collaboration server as a library. What is exported
// here is public API; see README.md.
export { createApp, type AppOptions, type CreatedApp } from "./app";
export type { AppContext } from "./context";
export { createPool } from "./db";
export { migrate } from "./store/migrate";
export { startMaintenance, runMaintenance, type MaintenanceOptions } from "./maintenance";

export { allows, type Authorize, type Credential, type Principal, type Restrict, type Role } from "./auth/access";
export { signDocToken, tokenAuthorizer, verifyDocToken, type SigningKey } from "./auth/docToken";
export { newApiToken } from "./auth/apiToken";
export type { AdminCredentials } from "./admin/auth";

export {
  DEFAULT_NAMESPACE, DocumentExistsError, PgChangeStore,
  type ActivityEntry, type ApiTokenRecord, type ChangeStore, type CreateDocumentOptions, type ClaimedDelivery, type DeliveryOutcome, type DeliveryRecord,
  type DocumentActivity, type DocumentBrief, type DocumentInfo, type DocumentRef, type DocumentSummary, type ListDocumentsQuery, type MediaRecord,
  type NamespaceUsage, type NewDelivery, type PgStoreOptions, type RetryClaim, type ReviewBatch, type StoredDelivery, type UserSummary, type VersionRecord, type WebhookRecord,
} from "./store/ChangeStore";
export { MemoryChangeStore } from "./store/memoryStore";
export { copyDocument, type CopyOptions } from "./store/copyDocument";
export { loadDocument, loadWithReview } from "./store/history";
export { VersionError } from "./store/refused";

export { S3MediaStorage, type MediaStorage, type S3Options } from "./media/MediaStorage";
export { MemoryRooms, type Member, type Rooms } from "./realtime/Rooms";
export { RedisRooms, type RedisRoomsOptions } from "./realtime/RedisRooms";
export type { ServerEvent, ServerEventListener } from "./events";
export { isPublicAddress, publicFetch } from "./http/publicFetch";
export { exportDoc, type ExportFormat } from "./export/serverExport";
export { parseAndStore, replaceWithDocx, type ReplaceOptions, type ReplaceResult } from "./import/serverImport";
export { FileRefusedError } from "./isolate/pool";
export { WebhookDispatcher, type MayDeliver, type WebhookDispatcherOptions } from "./webhooks/dispatcher";
export { PROTOCOL_VERSION, serializeDocument, WEBHOOK_EVENT, WS_CLOSE, type Document, type SerializedDocument, type UserInfo } from "@cw/shared";
