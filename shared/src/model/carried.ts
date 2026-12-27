// What a Word document has and the model doesn't know: kept as it was, so that opening and
// saving a file doesn't lose it. Nothing here is laid out, painted or edited. All of it is
// plain JSON, so it is stored and shared with the rest of the document.

/** Property elements by their name: `{ "w:docGrid": '<w:docGrid w:linePitch="360"/>' }`. */
export type Carried = Record<string, string>;

/** In `carried` of a table row from a Word file: vertical text in it is cut where Word cuts it. In
 *  other rows it stays readable (the layout makes them higher). */
export const CUT_AS_IN_WORD = "w:trHeight";

/** A file in the .docx besides those that the exporter writes itself. */
export interface CarriedPart {
  /** Where it was, such as "word/charts/chart1.xml". */
  path: string;
  contentType: string;
  /** The type of the relationship that leads to it. */
  relType: string;
  /** Its content: text, or bytes in base64. */
  text?: string;
  base64?: string;
  /** What it refers to in turn, by relationship id. */
  parts?: Record<string, CarriedPart>;
}

/** `CustomBlock.data` of an object that is only carried, such as a chart. */
export interface CarriedObject {
  /** What it is, to show in its place: "Chart". */
  label: string;
  /** Alternative text. */
  alt?: string;
  widthPx: number;
  heightPx: number;
  align: "left" | "center" | "right";
  /** Its w:drawing. */
  xml: string;
  /** What that refers to, by relationship id. */
  parts: Record<string, CarriedPart>;
}
/** `CustomBlock.customType` of those. */
export const CARRIED_OBJECT = "docx:object";

/** In `carried` of a run: a link that isn't underlined in its file. It is drawn as one here, and
 *  saved as it was. */
export const PLAIN_LINK = "w:hyperlink";
