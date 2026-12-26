// What a host can give for citing: see the `citations` option.
import { CITATION_STYLES, DEFAULT_CITATION_STYLE, cleanSource, type CitationStyleId, type CitationStyleInfo, type Document, type Source } from "@cw/shared";
import type { Command, EditorState } from "../../editor/state";
import type { SurfaceManager } from "../surfaceManager";

export interface CitationsOptions {
  /** Finds sources by a DOI, an ISBN, an arXiv id, a web address or a title. */
  lookup?: (query: string) => Promise<Source[]>;
  /** The user's own sources, besides those of the document. */
  library?: {
    list(query?: string): Promise<Source[]>;
    add(source: Source): Promise<void>;
  };
  /** The styles to choose from. All of them if left out. */
  styles?: CitationStyleId[];
  /** The style of a document that has none yet. */
  defaultStyle?: CitationStyleId;
}

/** The editor, as the dialogs of this folder see it. */
export interface CitationEnv {
  surfaces: SurfaceManager;
  host: CitationsOptions;
  state(): EditorState;
  dispatch(cmd: Command): void;
  /** The same for a new citation or list of sources. */
  insert(cmd: Command): void;
  /** Changes to the text are only suggested. */
  suggesting(): boolean;
  focus(): void;
  /** Calls back whenever the document or the caret has changed, until `signal` is aborted. */
  watch(fn: () => void, signal: AbortSignal): void;
}

/** The host's style, for a document that has nothing to cite yet. */
export const firstStyle = (host: CitationsOptions, doc: Document): CitationStyleId | undefined =>
  doc.citationSettings || Object.keys(doc.sources ?? {}).length > 0 ? undefined : host.defaultStyle;

export const styleOf = (host: CitationsOptions, doc: Document): CitationStyleId => doc.citationSettings?.style ?? firstStyle(host, doc) ?? DEFAULT_CITATION_STYLE;

/** What there is to choose from, with what the document has now. */
export const stylesFor = (host: CitationsOptions, doc: Document): CitationStyleInfo[] =>
  CITATION_STYLES.filter((s) => !host.styles?.length || host.styles.includes(s.id) || s.id === styleOf(host, doc));

/** What a host gave, with only what a source has. */
export const cleanSources = (value: unknown): Source[] => (Array.isArray(value) ? value.flatMap((v) => cleanSource(v) ?? []) : []);
