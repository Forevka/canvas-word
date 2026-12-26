// How Word sets formulas, in fractions of the font size: the measures of its font for them,
// Cambria Math, and what was measured in its pages. We draw with STIX Two Math, whose letters
// are as high but not as wide. With these widths and heights lines and pages end where Word's do.

/** From the font's own table for formulas; the second of a pair is for a line of its own. */
export const WORD_MATH = {
  axis: 0.2856,
  rule: 0.0649,
  scriptSizes: [1, 0.73, 0.6],
  numeratorUp: [0.5859, 0.7568],
  denominatorDown: [0.5029, 0.6689],
  fractionGap: [0.0649, 0.127],
  /** On each side of one with another in it. */
  fractionPad: 0.1,
  /** a⁄b */
  slash: 0.48,
  slashDown: 0.105,
  beforeSlashUp: 0.325,
  afterSlashDown: 0.45,
  /** Without a stroke. */
  stackUp: [0.459, 0.7568],
  stackDown: [0.376, 0.6689],
  stackGap: [0.1953, 0.3223],
  supUp: 0.3662,
  supUpCramped: 0.3003,
  supDrop: 0.2246,
  supBottom: 0.1167,
  supBottomWithSub: 0.3735,
  subDown: 0.2041,
  subDrop: 0.1562,
  subTop: 0.3711,
  scriptGap: 0.1465,
  afterScript: 0.0415,
  lean: 0.027,
  overRise: 0.2441,
  underDrop: 0.6055,
  limitGap: 0.0649,
  barGap: 0.1685,
  rootGap: [0.0811, 0.1685],
  /** What is lower counts as this high under a root. */
  rootLeast: 0.6104,
  rootBeforeIndex: 0.0649,
  rootAfterIndex: -0.3125,
  rootIndexRaise: 0.65,
  accentBase: 0.4766,
  // A brace, from what it embraces to its middle and to its end.
  braceOver: 0.236,
  braceOverRoom: 0.392,
  braceUnder: 0.2155,
  braceUnderRoom: 0.371,
  braceLeast: 0.118,
  /** Between two rows, from baseline to baseline or between what is drawn. */
  rowPitch: 1.1717,
  rowGap: 0.3175,
  /** Of a line: at least a line of text, and this above what is drawn. */
  lineAscent: 0.95,
  lineDescent: 0.2222,
  leading: 0.1465,
} as const;

/** [height, width] of the sizes in which the font has a sign that grows; all stand centred on the axis. */
type Sizes = readonly (readonly [height: number, width: number])[];
const ROUND: Sizes = [[0.927, 0.415], [1.208, 0.449], [1.65, 0.49], [1.976, 0.494], [2.55, 0.574], [2.956, 0.609], [3.717, 0.682], [4.336, 0.733]];
const SQUARE: Sizes = [[0.932, 0.35], [1.208, 0.356], [1.641, 0.365], [1.99, 0.379], [2.524, 0.384], [2.966, 0.399], [3.668, 0.408], [4.275, 0.421]];
const CURLY: Sizes = [[0.932, 0.387], [1.203, 0.387], [1.639, 0.424], [1.994, 0.387], [2.531, 0.498], [2.971, 0.396], [3.685, 0.595], [4.297, 0.646]];
const STROKE: Sizes = [[0.909, 0.316], [1.208, 0.316], [1.641, 0.321], [1.99, 0.323], [2.524, 0.329], [2.966, 0.332], [3.668, 0.34], [4.275, 0.346]];
const DOUBLE: Sizes = STROKE.map(([height]) => [height, 0.53]);
const ANGLE: Sizes = [[0.914, 0.36], [1.197, 0.36], [1.933, 0.36], [2.905, 0.385], [4.209, 0.42]];
export const ROOTS: Sizes = [[0.963, 0.657], [1.242, 0.743], [2.231, 0.75], [3.334, 0.765], [4.458, 0.768], [5.581, 0.749]];

/** A bracket is the first that covers this share of its content and leaves out no more than this. */
const COVERED = 0.81;
const LEFT_OUT = 0.4;

export function bracketSize(chr: string, content: number): readonly [height: number, width: number] {
  const sizes = "()".includes(chr) ? ROUND : "{}".includes(chr) ? CURLY : "|∣".includes(chr) ? STROKE : chr === "‖" ? DOUBLE : "⟨⟩".includes(chr) ? ANGLE : SQUARE;
  const least = Math.max(COVERED * content, content - LEFT_OUT);
  return sizes.find(([h]) => h >= least) ?? [content, sizes.at(-1)![1]];
}

/** Sums and integrals: [height, width] in a line of text, and in a line of their own. */
export function operatorSize(chr: string, display: boolean): readonly [height: number, width: number] {
  if (INTEGRALS.includes(chr)) return display ? [2.151, 0.807] : [1.083, 0.586];
  return display ? [1.91, chr === "∑" ? 1.326 : 1.509] : [0.909, chr === "∑" ? 0.708 : 0.812];
}
export const INTEGRALS = "∫∬∭∮∯∰∱∲∳⨋⨍⨎⨏";
/** How far the lower end of an integral stands left of its upper one. */
export const integralSlant = (display: boolean): number => (display ? 0.37 : 0.203);

/** What is drawn of a sign in our own font, at size 1. */
export function drawnSign(chr: string): { top: number; height: number } {
  if (chr === "√") return { top: 0.922, height: 1.187 };
  if (INTEGRALS.includes(chr)) return { top: 0.727, height: 0.953 };
  if ("|‖∣".includes(chr)) return { top: 0.706, height: 0.926 };
  return "()[]{}".includes(chr) ? { top: 0.736, height: 0.932 } : { top: 0.782, height: 1.03 };
}

// ── Letters ──────────────────────────────────────────────────────────────────

const numbers = (s: string): number[] => s.split(" ").map(Number);
/** Widths in thousandths, by where the row of letters starts. */
const WIDTHS: [first: number, widths: number[]][] = [
  [0x30, numbers("554 554 554 554 554 554 554 554 554 554")],
  [0x41, numbers("623 611 562 662 575 537 611 687 324 307 629 537 815 681 653 568 653 621 496 593 648 604 921 571 570 538")],
  [0x61, numbers("488 547 441 555 488 303 494 552 278 266 524 271 832 558 531 556 547 414 430 338 552 504 774 483 504 455")],
  // Bold, and bold and slanted.
  [0x1d400, numbers("679 666 588 719 592 566 661 736 364 355 696 565 861 694 710 628 710 681 528 654 691 646 974 619 617 581 550 606 483 612 545 417 540 611 329 317 609 323 905 618 584 612 606 476 474 380 612 541 808 525 541 494")],
  [0x1d468, numbers("662 723 627 750 656 639 671 788 436 421 767 566 913 760 732 687 732 697 567 624 727 649 983 692 635 632 621 607 505 644 549 563 677 632 371 389 612 370 927 647 577 621 604 537 502 419 646 600 788 577 598 517")],
  // Slanted: capitals, letters, Greek capitals, Greek letters.
  [0x1d434, numbers("633 656 597 692 625 611 630 728 379 382 698 532 851 732 676 620 676 637 529 595 689 625 950 645 603 592 557 539 460 580 496 550 612 555 317 359 552 316 838 574 533 558 539 476 462 395 574 544 739 532 560 483")],
  [0x1d6e2, numbers("633 656 608 613 625 592 728 680 379 698 625 851 732 603 676 716 620 680 607 595 623 731 645 762 679")],
  [0x1d6fc, numbers("600 606 525 538 455 475 524 562 260 541 518 548 509 482 533 593 564 432 585 458 506 677 581 704 726")],
];
const SIGN_WIDTHS = new Map<string, number>(
  ([["+−=±÷≠≡⊂⊃", 747], ["<>≤≥", 749], ["×", 714], ["⋅·", 282], [",.", 205], [";:", 264], ["!", 286], ["'", 237], ["′", 258], ["()", 415], ["[]⌊⌋⌈⌉", 350], ["{}", 387], ["|", 316], ["‖", 529], ["⟨⟩", 359], ["/", 490], ["∞", 851], ["→←", 838], ["↔", 921],
    ["⇒", 866], ["⇔", 1035], ["∂", 545], ["∇", 596], ["∈", 623], ["∉", 640], ["∪∩", 681], ["∀", 628], ["∃", 587], ["≈", 736], ["∼", 712], ["∝", 703], ["°", 375], ["%", 890], ["…", 752], ["⋯", 856], ["∗", 483], ["ℎ", 555], [" ", 220]] as const)
    .flatMap(([signs, width]) => [...signs].map((c) => [c, width] as const)),
);

/** How wide Word has a letter, or undefined for one that isn't known. Small ones are cut wider. */
export function letterWidth(c: string, level: number): number | undefined {
  const cp = c.codePointAt(0)!;
  const row = WIDTHS.find(([first, widths]) => cp >= first && cp < first + widths.length);
  const width = row ? row[1][cp - row[0]] : SIGN_WIDTHS.get(c);
  if (width === undefined) return undefined;
  const wider = !row ? 1 : cp < 0x3a ? [1, 1.045, 1.074][level]! : [1, 1.11, 1.2][level]!;
  return (width * wider) / 1000;
}

/** What is drawn above and below the baseline, by kind of letter, each in the three sizes. */
const LOW = [0.475, 0.499, 0.514];
const TALL = [0.698, 0.667, 0.704];
const CAPITAL = [0.667, 0.633, 0.667];
const DIGIT = [0.674, 0.632, 0.604];
const BELOW = [0.213, 0.194, 0.211];
const SIGNS: [signs: string, above: number, below: number][] = [
  ["=", 0.419, 0], ["−", 0.318, 0], ["+", 0.6, 0.028], ["±", 0.658, 0.1], ["<>", 0.589, 0.018], ["≤≥", 0.625, 0.054], ["×", 0.553, 0], ["⋅·", 0.348, 0], ["∗", 0.47, 0], ["∂", 0.702, 0.008], ["%", 0.674, 0.055], [".…", 0.113, 0], [",", 0.113, 0.135], [":", 0.441, 0], [";", 0.441, 0.135],
  ["∞→←↔", 0.487, 0], ["⇒⇔≡≠∈⊂⊃∪∩", 0.575, 0.02], ["≈∼∝⋯", 0.466, 0], ["()[]{}|/", 0.706, 0.221], [" ", 0, 0],
];

export function letterInk(c: string, level: number): { above: number; below: number } {
  const plain = c.normalize("NFKC");
  const sign = SIGNS.find(([signs]) => signs.includes(c) || signs.includes(plain));
  if (sign) return { above: sign[1], below: sign[2] };
  const below = /[gjpqyβγζημξρςφχψ]/.test(plain) || (plain === "f" && c !== "f") ? BELOW[level]! : 0.008;
  if (/[ij]/.test(plain)) return { above: [0.658, 0.69, 0.712][level]!, below };
  if (plain === "t") return { above: 0.587, below };
  if (/[acegm-su-zαγεηικμνοπρςστυφχω]/.test(plain)) return { above: LOW[level]!, below };
  if (/\p{N}/u.test(plain)) return { above: DIGIT[level]!, below };
  if (/\p{Lu}/u.test(plain)) return { above: CAPITAL[level]!, below };
  return { above: TALL[level]!, below };
}
