import type { watermark as english } from "../en/watermark";
import type { Translation } from "../texts";

export const watermark = {
  "watermark.watermark": "Водяний знак",
  "watermark.text": "Текст",
  "watermark.picture": "Зображення",
  "watermark.forExampleDoNotCopy": "Наприклад: Не копіювати",
  "watermark.auto": "Авто",
  "watermark.diagonal": "По діагоналі",
  "watermark.horizontal": "Горизонтально",
  "watermark.size": "Розмір",
  "watermark.colour": "Колір",
  "watermark.direction": "Напрямок",
  "watermark.semiTransparent": "Напівпрозорий",
  "watermark.choosePicture": "Вибрати зображення…",
  "watermark.width": "Ширина (% ширини тексту)",
  "watermark.washout": "Знебарвлення (блідо, щоб текст легко читався)",
  "watermark.noPictureYet": "Зображення ще немає",
  "watermark.thisFileCantBeUsedAs": "Цей файл не можна використати як зображення",
} satisfies Translation<typeof english>;
