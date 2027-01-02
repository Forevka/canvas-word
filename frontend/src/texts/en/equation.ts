import { reader } from "../texts";
import { common } from "./common";

export const equation = {
  "equation.latexExample": "e.g.  \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}",
  "equation.latexHint": "Type LaTeX math: \\frac{}{}, ^{}, _{}, \\sqrt{}, \\sum, \\int, \\alpha, \\left( \\right), \\begin{bmatrix}…\\end{bmatrix}. Click a template or symbol to insert.",
  "equation.mathmlHint": "Edit Presentation MathML directly: <mi> variables, <mn> numbers, <mo> operators, <mfrac>, <msup>, <msqrt>…",
  "equation.fraction": "Fraction",
  "equation.superscript": "Superscript",
  "equation.subscript": "Subscript",
  "equation.squareRoot": "Square root",
  "equation.nthRoot": "nth root",
  "equation.parentheses": "Parentheses",
  "equation.summationWithLimits": "Summation with limits",
  "equation.integralWithLimits": "Integral with limits",
  "equation.editEquation": "Edit equation",
  "equation.insertEquation": "Insert equation",
  "equation.equation": "Equation",
  "equation.insert": "Insert {symbol}",
  "equation.display": "Display (own line)",
  "equation.inline": "Inline (in text)",
  "equation.couldNotParseCheckTheSyntax": "Could not parse — check the syntax.",
  "equation.renderError": "Render error: {why}",
  "equation.correctTheEquationFirst": "Correct the equation first.",
  "equation.enterAnEquation": "Enter an equation.",
  "equation.matrix": "2×2 matrix",
} as const;

export const say = reader({ ...common, ...equation });
