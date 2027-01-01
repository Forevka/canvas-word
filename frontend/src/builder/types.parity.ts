// The hand-written declarations of the builder (types/builder.d.ts) against its source, at
// compile time: what is missing or different there fails `npm run typecheck`. See also
// src/query.parity.ts. Type-only: nothing of this is in the package.

import type * as Rt from "./index";
import type * as Model from "@cw/shared";
import type * as Pub from "../../types/builder";
import type * as PubModel from "../../types/model";

type Assert<T extends true> = T;
type AssignableTo<A, B> = [A] extends [B] ? true : false;
/** No name of `A` is missing in `B`. `Known` are those left out on purpose. */
type Has<A, B, Known extends PropertyKey = never> = [Exclude<keyof A, keyof B | Known>] extends [never] ? true : Exclude<keyof A, keyof B | Known>;
/** Every method and property that both have fits what is published. */
type Fits<A, B> = { [K in keyof A & keyof B as [A[K]] extends [B[K]] ? never : K]: true } extends Record<string, never> ? true : false;
/** The same names, and what a caller passes fits the source. */
type Options<A, B> = [Has<A, B>, Has<B, A>, AssignableTo<B, A>] extends [true, true, true] ? true : false;

type Para = Rt.ParagraphBuilder<Rt.DocumentBuilder>;
type PubPara = Pub.ParagraphBuilder<Pub.DocumentBuilder>;
/** What a .docx had that the model has no name for. */
type Unknown = "carried";

export type BuilderPublicSurfaceParity = [
  Assert<Has<typeof Rt, typeof Pub>>,
  Assert<Has<Rt.DocumentBuilder, Pub.DocumentBuilder>>,
  Assert<Has<Pub.DocumentBuilder, Rt.DocumentBuilder>>,
  Assert<Fits<Rt.DocumentBuilder, Pub.DocumentBuilder>>,
  Assert<Has<Rt.StoryBuilder, Pub.StoryBuilder>>,
  Assert<Has<Pub.StoryBuilder, Rt.StoryBuilder>>,
  Assert<Fits<Rt.StoryBuilder, Pub.StoryBuilder>>,
  Assert<Has<Para, PubPara>>,
  Assert<Has<PubPara, Para>>,
  Assert<Fits<Para, PubPara>>,
  Assert<Has<Rt.TableBuilder, Pub.TableBuilder>>,
  Assert<Has<Pub.TableBuilder, Rt.TableBuilder>>,
  Assert<Has<Rt.RowBuilder, Pub.RowBuilder>>,
  Assert<Has<Pub.RowBuilder, Rt.RowBuilder>>,
  Assert<Options<Rt.BandOptions, Pub.BandOptions>>,
  Assert<Options<Rt.BibliographyOptions, Pub.BibliographyOptions>>,
  Assert<Options<Rt.CaptionOptions, Pub.CaptionOptions>>,
  Assert<Options<Rt.CitationStyleOptions, Pub.CitationStyleOptions>>,
  Assert<Options<Rt.CellSpec, Pub.CellSpec>>,
  Assert<Options<Rt.CreateOptions, Pub.CreateOptions>>,
  Assert<Options<Rt.EquationOptions, Pub.EquationOptions>>,
  Assert<Options<Rt.ImageOptions, Pub.ImageOptions>>,
  Assert<Options<Rt.IndentOptions, Pub.IndentOptions>>,
  Assert<Options<Rt.ListItem, Pub.ListItem>>,
  Assert<Options<Rt.ListOptions, Pub.ListOptions>>,
  Assert<Options<Rt.PageSetup, Pub.PageSetup>>,
  Assert<Options<Rt.RowOptions, Pub.RowOptions>>,
  Assert<Options<Rt.ShapeGroupChildOptions, Pub.ShapeGroupChildOptions>>,
  Assert<Options<Rt.ShapeGroupOptions, Pub.ShapeGroupOptions>>,
  Assert<Options<Rt.ShapeOptions, Pub.ShapeOptions>>,
  Assert<Options<Rt.SpacingOptions, Pub.SpacingOptions>>,
  Assert<Options<Rt.TableOptions, Pub.TableOptions>>,
  Assert<Options<Rt.TableStylePreset, Pub.TableStylePreset>>,
  Assert<Options<Rt.TemplateOptions, Pub.TemplateOptions>>,
  Assert<Options<Rt.TocOptions, Pub.TocOptions>>,
  Assert<AssignableTo<Pub.ListDefinitionSpec, Rt.ListDefinitionSpec>>,
  Assert<AssignableTo<Pub.FieldSpec, Rt.FieldSpec>>,
  Assert<AssignableTo<Rt.FieldSpec, Pub.FieldSpec>>,
  Assert<Has<Rt.SectionBreakOptions, Pub.SectionBreakOptions>>,
  // What build() returns, and what goes into it.
  Assert<Has<Model.CharStyle, PubModel.CharStyle, Unknown>>,
  Assert<Has<Model.ParaStyle, PubModel.ParaStyle, Unknown>>,
  Assert<Has<Model.TabStop, PubModel.TabStop>>,
  Assert<Has<Model.TableBlock, PubModel.TableBlock, Unknown>>,
  Assert<Has<Model.TableRow, PubModel.TableRow>>,
  Assert<Has<Model.RowProps, PubModel.RowProps, Unknown>>,
  Assert<Has<Model.TableCell, PubModel.TableCell>>,
  Assert<AssignableTo<Rt.Document, Pub.Document>>,
  Assert<AssignableTo<Pub.Document, Rt.Document>>,
];
