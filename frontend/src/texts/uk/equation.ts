import type { equation as english } from "../en/equation";
import type { Translation } from "../texts";

export const equation = {
  "equation.latexExample": "напр.  \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}",
  "equation.latexHint": "Введіть формулу в LaTeX: \\frac{}{}, ^{}, _{}, \\sqrt{}, \\sum, \\int, \\alpha, \\left( \\right), \\begin{bmatrix}…\\end{bmatrix}. Шаблон або символ вставляється клацанням.",
  "equation.mathmlHint": "Змінюйте Presentation MathML напряму: <mi> змінні, <mn> числа, <mo> оператори, <mfrac>, <msup>, <msqrt>…",
  "equation.fraction": "Дріб",
  "equation.superscript": "Верхній індекс",
  "equation.subscript": "Нижній індекс",
  "equation.squareRoot": "Квадратний корінь",
  "equation.nthRoot": "Корінь n-го степеня",
  "equation.parentheses": "Дужки",
  "equation.summationWithLimits": "Сума з межами",
  "equation.integralWithLimits": "Інтеграл із межами",
  "equation.editEquation": "Змінити формулу",
  "equation.insertEquation": "Вставити формулу",
  "equation.equation": "Формула",
  "equation.insert": "Вставити {symbol}",
  "equation.display": "В окремому рядку",
  "equation.inline": "У тексті",
  "equation.couldNotParseCheckTheSyntax": "Не вдалося прочитати — перевірте синтаксис.",
  "equation.renderError": "Не вдалося намалювати: {why}",
  "equation.correctTheEquationFirst": "Спочатку виправте формулу.",
  "equation.enterAnEquation": "Введіть формулу.",
  "equation.matrix": "Матриця 2×2",
} satisfies Translation<typeof english>;
