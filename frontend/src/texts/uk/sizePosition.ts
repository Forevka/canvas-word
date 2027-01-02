import type { sizePosition as english } from "../en/sizePosition";
import type { Translation } from "../texts";

export const sizePosition = {
  "sizePosition.units": "Одиниці",
  "sizePosition.sizePosition": "Розмір і розташування",
  "sizePosition.size": "Розмір",
  "sizePosition.width": "Ширина",
  "sizePosition.height": "Висота",
  "sizePosition.rotation": "Обертання",
  "sizePosition.angle": "Кут (градуси)",
  "sizePosition.position": "Розташування",
  "sizePosition.horizontal": "По горизонталі (X)",
  "sizePosition.vertical": "По вертикалі (Y)",
  "sizePosition.positionAppliesToFloatingShapes": "Розташування діє для вільних фігур: щоб задати відступ, виберіть обтікання «Перед текстом» або «За текстом».",
} satisfies Translation<typeof english>;
