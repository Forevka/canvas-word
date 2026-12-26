import { describe, expect, it } from "vitest";
import { addressAtEnd, linkFromField, linkOf } from "./links";

describe("linkOf", () => {
  it("knows web and mail addresses", () => {
    expect(linkOf("https://example.com/a?b=c#d")).toBe("https://example.com/a?b=c#d");
    expect(linkOf("www.example.com")).toBe("https://www.example.com");
    expect(linkOf("mara@example.org")).toBe("mailto:mara@example.org");
    expect(linkOf("mailto:mara@example.org")).toBe("mailto:mara@example.org");
  });
  it("takes nothing else for one", () => {
    for (const t of ["example.com", "https://", "www.", "a@b", "see https://example.com", "javascript:alert(1)", "3.5", "and/or", ""]) expect(linkOf(t)).toBeNull();
  });
});

it("linkFromField completes a bare domain, and leaves the rest", () => {
  expect(linkFromField("example.com/prices")).toBe("https://example.com/prices");
  expect(linkFromField("../notes.html")).toBe("../notes.html");
  expect(linkFromField("tel:+1555")).toBe("tel:+1555");
});

describe("addressAtEnd", () => {
  const at = (text: string): string | null => {
    const a = addressAtEnd(text);
    return a && `${text.slice(a.start, a.end)} -> ${a.url}`;
  };
  it("leaves the punctuation around an address out of the link", () => {
    expect(at("See (https://example.com/a).")).toBe("https://example.com/a -> https://example.com/a");
    expect(at("“www.example.com”,")).toBe("www.example.com -> https://www.example.com");
    expect(at("Write to mara@example.org!")).toBe("mara@example.org -> mailto:mara@example.org");
  });
  it("keeps a bracket that the address opens", () => {
    expect(at("https://example.com/Bank_(river)")).toBe("https://example.com/Bank_(river) -> https://example.com/Bank_(river)");
  });
  it("finds nothing in ordinary text, or before a space", () => {
    expect(at("one.two")).toBeNull();
    expect(at("https://example.com ")).toBeNull();
    expect(at("...")).toBeNull();
  });
});
