import type { shapes as english } from "../en/shapes";
import type { Translation } from "../texts";

export const shapes = {
  "shapes.line": "Лінія",
  "shapes.rectangle": "Прямокутник",
  "shapes.roundedRectangle": "Заокруглений прямокутник",
  "shapes.ellipse": "Еліпс",
  "shapes.triangle": "Трикутник",
  "shapes.diamond": "Ромб",
  "shapes.pentagon": "П’ятикутник",
  "shapes.hexagon": "Шестикутник",
  "shapes.parallelogram": "Паралелограм",
  "shapes.trapezoid": "Трапеція",
  "shapes.textBox": "Текстове поле",
  "shapes.rightArrow": "Стрілка вправо",
  "shapes.leftArrow": "Стрілка вліво",
  "shapes.upArrow": "Стрілка вгору",
  "shapes.downArrow": "Стрілка вниз",
} satisfies Translation<typeof english>;
