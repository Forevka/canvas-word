// @cw/shared — the pure, DOM-free, Node-free document core shared by the editor
// frontend and the collaboration backend. Everything here is plain data + logic:
// the document model, positions, the operation log (applyOp), and the text
// helpers. No canvas, no DOM, no Node APIs — so both the browser editor and the
// server can import and run it (replay, transform, serialize).

export * from "./model/document";
export * from "./model/position";
export * from "./model/text";
export * from "./model/notes";
export * from "./model/marks";
export * from "./model/defaults";
export * from "./model/stylesheet";
export { shareStyles } from "./model/styleOps";
export * from "./model/blank";
export * from "./model/lists";
export * from "./model/carried";
export * from "./model/objectSpacing";
export * from "./base64";
export * from "./model/tableStyles";
export * from "./model/ops";
export * from "./model/sections";
export * from "./model/query";
export * from "./model/documentEditor";
export * from "./model/merge";
export * from "./model/sdt";
export * from "./model/math";
export * from "./model/tableGrid";
export * from "./model/tableBorders";
export { linesOf } from "./model/tableLines";
export * from "./model/highlight";

// Collaboration foundations: unique ids, content-addressed media, document <->
// snapshot serialization, the change log, and replay.
export * from "./units";
export * from "./mime";
export * from "./protocol";
export * from "./ids";
export * from "./persist/media";
export * from "./persist/serialize";
export * from "./change";
export * from "./sittings";
export * from "./toc";
export * from "./wordCount";
export * from "./fields";
export * from "./fieldEval";
export * from "./tokens";
export * from "./references";
export * from "./display";
export * from "./captions";
export * from "./ukrainian";
export * from "./citations";
export * from "./citations/derive";
export * from "./replay";
export * from "./transform";
export { textsKept, textsReplaced } from "./transformRestored";
export { offsetIn, stretchesIn } from "./kept";
export { lineOpFor } from "./transformTables";

// Review layer (track changes + comments) — an isomorphic OVERLAY extension. A
// sibling of ./model, never imported by it, so the OOXML-faithful core stays
// unaware of review. See shared/src/review and REVIEW.md.
export * from "./review";
export * from "./shareOps";
export * from "./older";
export * from "./definitions";
export * from "./excerpt";
export { isPossibleOp, soundDocument, soundReview, soundReviewOp } from "./sound";
export * from "./documentText";
export * from "./compare";
export { commentsIn, laterVersion, onTopOf, type LaterVersion } from "./later";
export * from "./mailMerge";
