// Only what tests use. The types are today's: 0.13.0 leaves alone what it doesn't know.
export { applyEdit, applyOps, completeOp, mapReviewAnchors, tryApplyEdit, transformBoth, wireOps } from "../../shared/src/index";
export { UndoManager } from "../../frontend/src/editor/undo";
export { SyncClient } from "../../frontend/src/sync/SyncClient";
export declare const PROTOCOL_VERSION: 1;
