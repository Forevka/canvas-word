// Finds texts for people that are written into the code. Only for texts.test.ts.
import ts from "typescript";

/** What reads like words, and isn't a class, a colour, a key or the like. */
const isProse = (text: string): boolean => {
  const words = text.replace(/\{\}/g, " ").trim();
  if (!/[A-Za-z]{2}|…/.test(words)) return false;
  if (/^(#|\.|--|https?:|[\w-]+:\/\/|<)|[{};]\s*[\w-]+\s*:|^[\w-]+:\s*[\w#-][^.]*;|var\(|calc\(|rgba?\(|\bpx\b|\d(px|em|rem)\b|^[MLHVCAZ][\d .,-]+/.test(words)) return false;
  if (/^(Arrow(Left|Right|Up|Down)|Enter|Escape|Tab|Backspace|Delete|Home|End|Page(Up|Down)|Insert|Control|Shift|Alt|Meta|Process|Dead|Unidentified|Mod(\+\w+)+|Ctrl(\+\S+)+|[A-Z]\w*Error)$/.test(words)) return false;
  // One word is only a text if it starts like a sentence: "Close", and not "close" or "offsetWidth".
  if (!/\s/.test(words)) return /^[A-Z][a-z]+(-[a-z]+)*[.…!?:]?$/.test(words) || /[a-z]…$/.test(words);
  // Several words: a sentence or a label. Class lists and the like have small letters, digits and hyphens only.
  return /^[“"(]?[A-Z]/.test(words) || /[.…!?:]$/.test(words) || /[a-z] (the|a|an|of|to|in|is|for|and|with|by|from|on|at|not) [a-z]/i.test(words);
};

const nameOf = (e: ts.Node): string =>
  ts.isIdentifier(e) ? e.text : ts.isPropertyAccessExpression(e) ? `${nameOf(e.expression)}.${e.name.text}` : "";

/** Nobody sees these: errors thrown for developers, the console, what is asked of the DOM, and comparisons. */
const isForTheProgram = (node: ts.Node): boolean => {
  for (let [child, at] = [node, node.parent]; at; [child, at] = [at, at.parent]) {
    if (ts.isImportDeclaration(at) || ts.isExportDeclaration(at) || ts.isTypeNode(at) || ts.isCaseClause(at) && at.expression === child) return true;
    if (ts.isBinaryExpression(at) && [ts.SyntaxKind.EqualsEqualsEqualsToken, ts.SyntaxKind.ExclamationEqualsEqualsToken, ts.SyntaxKind.InKeyword].includes(at.operatorToken.kind)) return true;
    if (ts.isElementAccessExpression(at) && at.argumentExpression === child) return true;
    if (ts.isPropertyAssignment(at) && at.name === child) return true;
    if (ts.isNewExpression(at) && /(Error|RegExp|Event|Observer|FontFace)$/.test(nameOf(at.expression))) return true;
    if (ts.isCallExpression(at) && at.expression !== child) {
      const called = nameOf(at.expression);
      if (/^console\.|(^|\.)(say\w*|querySelector(All)?|closest|matches|addEventListener|removeEventListener|createElement(NS)?|getAttribute|setProperty|injectCssOnce|startsWith|endsWith|includes|indexOf|has|supports|createEvent)$/.test(called)) return true;
    }
    if (ts.isStatement(at) || ts.isFunctionLike(at)) return false;
  }
  return false;
};

export function writtenTexts(file: string, source: string): string[] {
  const found: string[] = [];
  const visit = (node: ts.Node): void => {
    const text = ts.isStringLiteralLike(node) ? node.text
      : ts.isTemplateExpression(node) ? [node.head, ...node.templateSpans.map((s) => s.literal)].map((s) => s.text).join("{}") : undefined;
    if (text !== undefined && isProse(text) && !isForTheProgram(node)) found.push(text);
    ts.forEachChild(node, visit);
  };
  visit(ts.createSourceFile(file, source, ts.ScriptTarget.Latest, true));
  return found;
}

/** Texts that are read while the code is loaded, when the language isn't known yet. */
export function readTooEarly(file: string, source: string): string[] {
  const found: string[] = [];
  const visit = (node: ts.Node): void => {
    if (ts.isFunctionLike(node)) return; // runs later
    if (ts.isCallExpression(node) && /^say\w*$/.test(nameOf(node.expression))) found.push(node.getText());
    ts.forEachChild(node, visit);
  };
  visit(ts.createSourceFile(file, source, ts.ScriptTarget.Latest, true));
  return found;
}
