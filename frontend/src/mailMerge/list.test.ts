import { describe, expect, it } from "vitest";
import { strToU8 } from "fflate";
import { evaluateIf, type FieldSpec } from "@cw/shared";
import { DocumentBuilder } from "../builder";
import { chosen, listOf, pasteCells, readFile, readPasted, readText, tidy } from "./list";
import { remarks } from "./finishDialog";
import { isRule, toShown, toStored } from "./ruleDialog";

describe("the list of recipients", () => {
  it("comes from a text file in the encoding that it is in, or another", async () => {
    const bytes = new Uint8Array([...strToU8("Name;City\r\nM"), 0xfc, ...strToU8("ller;K"), 0xf6, ...strToU8("ln\r\n")]);
    const list = await readFile(bytes);
    expect(list).toMatchObject({ fields: ["Name", "City"], rows: [["Müller", "Köln"]], on: [true], file: { encoding: "windows-1252" } });
    expect(readText(bytes, "windows-1251").rows).toEqual([["Mьller", "Kцln"]]);
  });

  it("comes from copied cells, where nothing is worked out", () => {
    expect(readPasted('Name\tNote\nAda\t=HYPERLINK("x")\nBo\t"two\nlines"\n').rows).toEqual([["Ada", '=HYPERLINK("x")'], ["Bo", "two\nlines"]]);
  });

  it("says what is missing", async () => {
    await expect(readFile(new Uint8Array())).rejects.toThrow("nothing in it");
    expect(() => readPasted("Name\tCity")).toThrow("only one row");
    await expect(readFile(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]))).rejects.toThrow(".xlsx");
  });

  it("can be typed, with rows and names left out, and keeps who is ticked", () => {
    const list = listOf({ fields: ["Name", "", ""], rows: [["Ada", "Oslo", ""], ["", " ", ""], ["Bo", "", ""]] });
    list.on[2] = false;
    expect(tidy(list)).toMatchObject({ fields: ["Name", "Column 2"], rows: [["Ada", "Oslo"], ["Bo", ""]], on: [true, false] });
    expect(chosen(tidy(list)!)).toEqual([["Ada", "Oslo"]]);
    expect(tidy(list, true)!.fields).toEqual(["Name", "Стовпець 2"]); // in a document in Ukrainian
    expect([readPasted("Name\t\nAda\tOslo").fields, readPasted("Name\t\nAda\tOslo", true).fields]).toEqual([["Name", "Column 2"], ["Name", "Стовпець 2"]]);
    expect(tidy(listOf({ fields: ["Name"], rows: [[""]] }))).toBeUndefined();
  });

  it("takes cells that are pasted into it, the names too", () => {
    const list = listOf({ fields: ["a", "b"], rows: [["1", "2"]] });
    pasteCells(list, [["x", "y"], ["3", "4"], ["5", "6"]], -1, 1);
    expect(list).toEqual({ fields: ["a", "x", "y"], rows: [["1", "3", "4"], ["", "5", "6"]], on: [true, true] });
  });
});

it("says which fields will stay as they are", () => {
  const letter = DocumentBuilder.create().paragraph("Dear ").mergeField("First name").text(" of ").mergeField("Town").build();
  expect(remarks(letter, ["first_NAME", "Town"])).toEqual([]);
  expect(remarks(letter, ["Town"])).toEqual(["Your list has no «First name». It stays in the letters as it is."]);
  expect(remarks(DocumentBuilder.create().paragraph("Hello").build(), ["Town"])).toEqual([expect.stringContaining("no fields")]);
});

it("shows a rule in words, and keeps it as Word does", () => {
  expect(toStored('Dear «First name» "Al"')).toBe("Dear { MERGEFIELD First_name } ”Al”");
  expect(toShown('Dear { MERGEFIELD First_name } { MERGEFIELD "Post code" \\* Upper }')).toBe("Dear «First name» «Post code»");
  const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
  const rule: FieldSpec = { type: "IF", operandA: toStored("«Title»"), op: "=", operandB: "", trueRuns: [{ text: "Hello", style }], falseRuns: [{ text: toStored("Dear «Title»"), style }] };
  expect(isRule(rule)).toBe(true);
  expect(evaluateIf(rule).map((r) => r.text)).toEqual(["Dear «Title»"]);
  expect(isRule({ ...rule, operandA: "1" })).toBe(false);
});
