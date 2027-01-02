// Finds texts for people that are written into the code. Only for texts.test.ts.
import ts from "typescript";

/** What reads like words, and isn't a class, a colour, a key or the like. */
const isProse = (text: string): boolean => {
  if (/^\s*<|<\/?[a-z][^>]*>/.test(text)) {
    return [...text.matchAll(/(?:^|>)([^<>]+)(?=<|$)/g)].some(([, inside]) => isProse(inside!))
      || [...text.matchAll(/\s(?:aria-label|title|alt|placeholder)="([^"]*)"/g)].some(([, inside]) => isWord(inside!));
  }
  const words = text.replace(/\{\}/g, " ").trim();
  if (!/[A-Za-z]{2}|…/.test(words)) return false;
  if (/^(#|\.|--|https?:|[\w-]+:\/\/)|[{};]\s*[\w-]+\s*:|^[\w-]+:\s*[\w#-][^.]*;|var\(|calc\(|rgba?\(|^[MLHVCAZ][\d .,-]+/.test(words)) return false;
  if (/^(Arrow(Left|Right|Up|Down)|Enter|Escape|Tab|Backspace|Page(Up|Down)|Control|Shift|Alt|Meta|Process|Dead|Unidentified|Mod(\+\w+)+|Ctrl(\+\S+)+|[A-Z]\w*Error)$/.test(words)) return false;
  if (words === "OK" || /^\([a-z]+\)$/.test(words)) return true;
  if (text.startsWith("{} ") && /^[a-z]{2,}( [a-z]{2,})*$/.test(words)) return true; // "3 pages"
  // One word is only a text if it starts like a sentence: "Close", and not "close" or "offsetWidth".
  if (!/\s/.test(words)) return /^[A-Z][a-z]+(-[a-z]+)*[.…!?:]?$/.test(words) || /[a-z]…$/.test(words);
  // Several words: a sentence or a label. Class lists and the like have small letters, digits and hyphens only.
  return /^[“"(+]?\s?[A-Z]/.test(words) || /[.…!?:]$/.test(words) || /[a-z] (the|a|an|of|to|in|is|for|and|with|by|from|on|at|not) [a-z]/i.test(words) || /^no [a-z]+/.test(words);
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

/** Not a key of a table, an address, a colour or a style sheet. */
const isWord = (text: string): boolean => /[a-z]{2}/i.test(text.replace(/\{\}/g, " ")) && !/^\w+\.\w+$|^https?:|^#|[{};]/.test(text.trim());
/** What is put on the screen as it is, so that even "default" or "to" is a text. */
const isShown = (node: ts.Node): boolean => {
  for (let [child, at] = [node, node.parent]; at; [child, at] = [at, at.parent]) {
    if (ts.isConditionalExpression(at) && at.condition !== child) continue;
    if (ts.isParenthesizedExpression(at) || ts.isTemplateSpan(at) || ts.isTemplateExpression(at)) continue;
    if (ts.isBinaryExpression(at)) {
      if ([ts.SyntaxKind.PlusToken, ts.SyntaxKind.BarBarToken, ts.SyntaxKind.QuestionQuestionToken].includes(at.operatorToken.kind)) continue;
      return at.right === child && at.operatorToken.kind === ts.SyntaxKind.EqualsToken && /\.(textContent|innerText|title|placeholder|ariaLabel|alt)$/.test(at.left.getText());
    }
    if (ts.isPropertyAssignment(at)) return at.initializer === child && /^(label|title|tooltip|placeholder|hint|text|ariaLabel)$/.test(at.name.getText());
    if (ts.isNewExpression(at)) return nameOf(at.expression) === "Option" && at.arguments?.[0] === child;
    if (ts.isCallExpression(at)) {
      const [called, index, first] = [nameOf(at.expression), at.arguments.indexOf(child as ts.Expression), at.arguments[0]];
      if (/(^|\.)setAttribute$/.test(called)) return index === 1 && ts.isStringLiteral(first!) && /^(aria-label|aria-description|aria-roledescription|aria-valuetext|title|placeholder|alt)$/.test(first.text);
      return /(^|\.)createTextNode$/.test(called) || (/^(el|make)$/.test(called) && index > 1);
    }
    return false;
  }
  return false;
};

export function writtenTexts(file: string, source: string): string[] {
  const found: string[] = [];
  const visit = (node: ts.Node): void => {
    const text = ts.isStringLiteralLike(node) ? node.text
      : ts.isTemplateExpression(node) ? [node.head, ...node.templateSpans.map((s) => s.literal)].map((s) => s.text).join("{}") : undefined;
    if (text !== undefined && (isProse(text) ? !isForTheProgram(node) : isWord(text) && isShown(node))) found.push(text);
    ts.forEachChild(node, visit);
  };
  visit(ts.createSourceFile(file, source, ts.ScriptTarget.Latest, true));
  return found;
}

/** Texts that are read while the code is loaded, when the language isn't known yet. */
export function readTooEarly(file: string, source: string): string[] {
  const found: string[] = [];
  const visit = (node: ts.Node): void => {
    if (ts.isFunctionLike(node)) {
      const called = ts.isParenthesizedExpression(node.parent) && ts.isCallExpression(node.parent.parent);
      const forEach = ts.isCallExpression(node.parent) && /\.(map|flatMap|forEach|filter|reduce|from|some|every|find|sort)$/.test(nameOf(node.parent.expression) || `.${node.parent.expression.getText().split(".").pop()}`);
      if (!called && !forEach) return; // runs later
    }
    if (ts.isCallExpression(node) && /^say\w*$/.test(nameOf(node.expression))) found.push(node.getText());
    ts.forEachChild(node, visit);
  };
  visit(ts.createSourceFile(file, source, ts.ScriptTarget.Latest, true));
  return found;
}
