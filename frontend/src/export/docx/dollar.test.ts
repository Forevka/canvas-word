// Text of a document put into its own file with String.replace: given as the replacement string,
// "$&", "$'" and "$`" in it would stand for parts of what is replaced.
import { describe, expect, it } from "vitest";
import { CONTENT_TYPES_XML, makeDocx } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { partialRPrXml } from "./styleProps";

const NAME = "A$&B$'C$`D$$E";

describe('a "$" in the text of a document', () => {
  it("stays in a font name that is added to a style's own fonts", () => {
    const xml = partialRPrXml({ fontFamily: NAME }, ['<w:rFonts w:cs="Arial"/>']);
    expect(xml).toContain(`w:ascii="A$&amp;B$&apos;C$\`D$$E"`);
    expect(xml.match(/<w:rFonts/g)).toHaveLength(1);
  });

  it("stays in a namespace that a kept drawing takes with it", async () => {
    const chart = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="100" cy="100"/><wp:docPr id="1" name="c"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart c:x="1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    const document = `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:c="urn:a$&amp;b$'c"><w:body>${chart}</w:body></w:document>`;
    const rels = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
    const { doc } = await runImport(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "_rels/.rels": rels, "word/document.xml": document }));
    expect(JSON.stringify(doc)).toContain(JSON.stringify(`xmlns:c="urn:a$&amp;b$'c"`).slice(1, -1));
  });
});
