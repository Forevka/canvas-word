import { describe, expect, it } from "vitest";
import { decodeText, guessEncoding, mergeKey, parseDelimited, toRecipients, wordFieldName } from "./recipients";

const read = (text: string) => toRecipients(parseDelimited(text));

describe("reading recipients", () => {
  it.each([",", ";", "\t"])("finds that %j parts the cells", (d) => {
    expect(read(`Name${d}City\r\nAda${d}Oslo\r\n`)).toEqual({ fields: ["Name", "City"], rows: [["Ada", "Oslo"]] });
  });

  it("isn't misled by the other marks in the names or the cells", () => {
    expect(read("Name;City, country;Price\nAda;Oslo, Norway;1,50")).toEqual({ fields: ["Name", "City, country", "Price"], rows: [["Ada", "Oslo, Norway", "1,50"]] });
    expect(read('"Name; first",City\nAda,"a;b;c;d"').fields).toEqual(["Name; first", "City"]);
    expect(read("sep=;\r\nName,x;City\r\nAda;Oslo").fields).toEqual(["Name,x", "City"]);
  });

  it("reads quotes, and line breaks, commas and quotes in them", () => {
    expect(parseDelimited('a,"b ""c"", d","1\r\n2"\r\n,,\r\nx,,')).toEqual([["a", 'b "c", d', "1\r\n2"], ["", "", ""], ["x", "", ""]]);
    expect(parseDelimited('5" pipe,1\n"half,2\nx,3', ",")).toEqual([['5" pipe', "1"], ['"half', "2"], ["x", "3"]]);
  });

  it("takes old and new line ends, and no line at the end", () => {
    expect(parseDelimited("a,b\rc,d\ne,f")).toEqual([["a", "b"], ["c", "d"], ["e", "f"]]);
    expect(parseDelimited("")).toEqual([]);
  });

  it("leaves out empty lines and columns, and fills up short rows", () => {
    expect(read("\n\nName,City,,\n\n , ,,\nAda\nBen,Bergen,,\n\n")).toEqual({ fields: ["Name", "City"], rows: [["Ada", ""], ["Ben", "Bergen"]] });
  });

  it("gives each column a name of its own", () => {
    expect(read("Name,,name,Name 2,Column 2\nAda,x,y,z,w,more").fields).toEqual(["Name", "Column 2 2", "name 2", "Name 2 2", "Column 2", "Column 6"]);
    expect(read(" First \n Name ,x\n").fields).toEqual(["First"]);
  });

  it("takes cells as text, also those that look like formulas", () => {
    expect(read("Sum,Phone,At\n=1+1,+47 22 33,@home\n-5,=HYPERLINK(\"x\"),0012").rows).toEqual([["=1+1", "+47 22 33", "@home"], ["-5", '=HYPERLINK("x")', "0012"]]);
  });

  it("drops what a document can't hold", () => {
    expect(toRecipients([["N"], ["a\u0000\u000bb\r\nc"]]).rows).toEqual([["ab\nc"]]);
  });

  it("has nothing in an empty file", () => {
    expect(read("")).toEqual({ fields: [], rows: [] });
    expect(read("Name")).toEqual({ fields: ["Name"], rows: [] });
  });
});

describe("encodings", () => {
  const bytes = (...xs: (string | number[])[]) => Uint8Array.from(xs.flatMap((x) => (typeof x === "string" ? [...x].map((c) => c.charCodeAt(0)) : x)));

  it("knows UTF-8 with and without a mark, and UTF-16", () => {
    const text = "Name\nЗоя Müller";
    const utf8 = new TextEncoder().encode(text);
    expect([guessEncoding(utf8), decodeText(utf8)]).toEqual(["utf-8", text]);
    expect(decodeText(Uint8Array.from([0xef, 0xbb, 0xbf, ...utf8]))).toBe(text);
    const wide = Uint8Array.from([0xff, 0xfe, ...[...text].flatMap((c) => [c.charCodeAt(0) & 255, c.charCodeAt(0) >> 8])]);
    expect([guessEncoding(wide), decodeText(wide)]).toEqual(["utf-16le", text]);
  });

  it("tells Cyrillic from western files of an older Excel", () => {
    const zoya = bytes("Name\n", [0xc7, 0xee, 0xff], ", ", [0xca, 0xe8, 0xbf, 0xe2]);
    expect([guessEncoding(zoya), decodeText(zoya)]).toEqual(["windows-1251", "Name\nЗоя, Київ"]);
    const west = bytes("Name\nM", [0xfc], "ller, Troms", [0xf8], ", Fran", [0xe7], "ois");
    expect([guessEncoding(west), decodeText(west)]).toEqual(["windows-1252", "Name\nMüller, Tromsø, François"]);
    expect(decodeText(west, "windows-1251")).toContain("Mьller");
  });
});

it("knows a column by the name that Word gives it", () => {
  // As Word names the columns of such a file.
  const word = ["First_Name", "Email_work", "M_2nd_line", "Its", "Імя", "A_very_long_column_name_that_goes_on_and", "ab"];
  const names = ["First Name", "E-mail (work)", "2nd line", "It's", "Ім'я", "A very long column name that goes on and on for ever", "a--b"];
  expect(names.map(wordFieldName)).toEqual(word);
  expect(word.map(wordFieldName)).toEqual(word);
  expect(mergeKey("first name")).toBe(mergeKey("First_Name"));
  expect(mergeKey("Name")).not.toBe(mergeKey("Name 2"));
});
