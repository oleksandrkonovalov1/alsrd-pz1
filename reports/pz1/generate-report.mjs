#!/usr/bin/env node

/**
 * DOCX report generator for Practical Work 1 — Algorithms & Data Structures
 * Topic: Оцінка складності алгоритмів
 *
 * Usage: node generate-report.mjs
 */

import {
  Document, Packer, Paragraph, TextRun, Header,
  AlignmentType, PageNumber, HeadingLevel,
  PageBreak, BorderStyle, ShadingType,
  Table, TableRow, TableCell, WidthType, VerticalAlign,
  TabStopType, TabStopPosition,
  Math as OfficeMath, MathRun,
} from "docx";
import { writeFileSync } from "fs";
import { dirname, join } from "path";
import { fileURLToPath } from "url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);

// ─── Constants ───────────────────────────────────────────────────────

const MM_TO_DXA = 56.693;
const PT_TO_HALF_PT = 2;

const FONT = "Times New Roman";
const FONT_CODE = "Courier New";
const BODY_SIZE = 14 * PT_TO_HALF_PT;
const CODE_SIZE = 9 * PT_TO_HALF_PT;
const TITLE_SIZE = 14 * PT_TO_HALF_PT;
const LINE_SPACING_15 = 360;
const CODE_LEFT_INDENT = 283;
const CODE_BORDER_COLOR = "4472C4";
const CODE_BG_COLOR = "F2F2F2";

const margins = {
  top: Math.round(20 * MM_TO_DXA),
  bottom: Math.round(20 * MM_TO_DXA),
  left: Math.round(30 * MM_TO_DXA),
  right: Math.round(15 * MM_TO_DXA),
};

// ─── Helpers ─────────────────────────────────────────────────────────

function titleRun(text, opts = {}) {
  return new TextRun({
    text,
    font: FONT,
    size: TITLE_SIZE,
    bold: opts.bold ?? false,
    ...opts,
  });
}

function bodyRun(text, opts = {}) {
  return new TextRun({
    text,
    font: FONT,
    size: BODY_SIZE,
    ...opts,
  });
}

function centeredParagraph(runs, spacing = {}) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 0, line: LINE_SPACING_15, lineRule: "auto", ...spacing },
    children: Array.isArray(runs) ? runs : [runs],
  });
}

function emptyLine() {
  return centeredParagraph(titleRun(""));
}

function sectionHeading(number, title, opts = {}) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    pageBreakBefore: opts.pageBreakBefore ?? false,
    keepNext: true,
    spacing: { before: 240, after: 120, line: LINE_SPACING_15, lineRule: "auto" },
    children: [
      new TextRun({
        text: `${number} ${title}`.toUpperCase(),
        font: FONT,
        size: BODY_SIZE,
        bold: true,
      }),
    ],
  });
}

function subsectionHeading(number, title) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 120, after: 60, line: LINE_SPACING_15, lineRule: "auto" },
    indent: { firstLine: Math.round(12.5 * MM_TO_DXA) },
    keepNext: true,
    children: [
      new TextRun({
        text: `${number} ${title}`,
        font: FONT,
        size: BODY_SIZE,
        bold: true,
      }),
    ],
  });
}

function bodyParagraph(text, opts = {}) {
  return new Paragraph({
    spacing: {
      before: opts.before ?? 0,
      after: opts.after ?? 0,
      line: LINE_SPACING_15,
      lineRule: "auto",
    },
    indent: { firstLine: Math.round(12.5 * MM_TO_DXA) },
    alignment: AlignmentType.JUSTIFIED,
    children: [bodyRun(text)],
  });
}

function boldParagraph(text) {
  return new Paragraph({
    spacing: { before: 80, after: 80, line: LINE_SPACING_15, lineRule: "auto" },
    indent: { firstLine: Math.round(12.5 * MM_TO_DXA) },
    alignment: AlignmentType.JUSTIFIED,
    children: [bodyRun(text, { bold: true })],
  });
}

function formulaParagraph(mathText, number) {
  return new Paragraph({
    spacing: { before: 80, after: 80, line: LINE_SPACING_15, lineRule: "auto" },
    tabStops: [
      { type: TabStopType.CENTER, position: Math.round(TabStopPosition.MAX / 2) },
      { type: TabStopType.RIGHT, position: TabStopPosition.MAX },
    ],
    children: [
      bodyRun("\t"),
      new OfficeMath({ children: [new MathRun(mathText)] }),
      bodyRun(`\t(${number})`),
    ],
  });
}

function codeParagraph(text) {
  return new Paragraph({
    spacing: { after: 0, line: 240, lineRule: "auto" },
    indent: { left: CODE_LEFT_INDENT },
    shading: { fill: CODE_BG_COLOR, color: "auto", type: ShadingType.CLEAR },
    border: { left: { style: BorderStyle.SINGLE, size: 12, color: CODE_BORDER_COLOR, space: 4 } },
    children: [
      new TextRun({
        text: text || " ",
        font: FONT_CODE,
        size: CODE_SIZE,
        shading: { fill: CODE_BG_COLOR, color: "auto", type: ShadingType.CLEAR },
      }),
    ],
  });
}

function codeBlock(text) {
  return text.split("\n").map((line) => codeParagraph(line));
}

function listingCaption(number, title) {
  return new Paragraph({
    spacing: { before: 120, after: 60, line: LINE_SPACING_15, lineRule: "auto" },
    indent: { firstLine: Math.round(12.5 * MM_TO_DXA) },
    keepNext: true,
    children: [bodyRun(`Лістинг ${number} — ${title}`)],
  });
}

function tableCaption(number, title) {
  return new Paragraph({
    spacing: { before: 120, after: 60, line: LINE_SPACING_15, lineRule: "auto" },
    indent: { firstLine: Math.round(12.5 * MM_TO_DXA) },
    keepNext: true,
    children: [bodyRun(`Таблиця ${number} — ${title}`)],
  });
}

// ─── Table helpers ───────────────────────────────────────────────────

const BORDER = {
  style: BorderStyle.SINGLE,
  size: 1,
  color: "000000",
};

const TABLE_BORDERS = {
  top: BORDER,
  bottom: BORDER,
  left: BORDER,
  right: BORDER,
  insideHorizontal: BORDER,
  insideVertical: BORDER,
};

const CELL_MARGINS = {
  top: 40,
  bottom: 40,
  left: 80,
  right: 80,
};

function headerCell(text, width) {
  return new TableCell({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 0, line: LINE_SPACING_15, lineRule: "auto" },
        children: [bodyRun(text, { bold: true })],
      }),
    ],
    shading: { fill: "D9D9D9", type: ShadingType.CLEAR },
    verticalAlign: VerticalAlign.CENTER,
    margins: CELL_MARGINS,
    width: width ? { size: width, type: WidthType.PERCENTAGE } : undefined,
  });
}

function dataCell(text, alignment = AlignmentType.CENTER) {
  return new TableCell({
    children: [
      new Paragraph({
        alignment,
        spacing: { after: 0, line: LINE_SPACING_15, lineRule: "auto" },
        children: [bodyRun(text)],
      }),
    ],
    verticalAlign: VerticalAlign.CENTER,
    margins: CELL_MARGINS,
  });
}

function complexityTable(rows) {
  const headerRow = new TableRow({
    children: [
      headerCell("№", 8),
      headerCell("Код", 42),
      headerCell("Вартість", 18),
      headerCell("Кількість виконань", 32),
    ],
    tableHeader: true,
  });

  const dataRows = rows.map(([num, code, cost, count]) =>
    new TableRow({
      children: [
        dataCell(num),
        dataCell(code, AlignmentType.LEFT),
        dataCell(cost),
        dataCell(count),
      ],
    }),
  );

  return new Table({
    rows: [headerRow, ...dataRows],
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: TABLE_BORDERS,
  });
}

// ─── TITLE PAGE ──────────────────────────────────────────────────────

const titlePageParagraphs = [
  centeredParagraph(titleRun("Міністерство освіти і науки України")),
  centeredParagraph(titleRun("Харківський національний університет радіоелектроніки")),
  emptyLine(),
  centeredParagraph(titleRun("Кафедра програмної інженерії")),
  emptyLine(),
  emptyLine(),
  emptyLine(),
  emptyLine(),
  centeredParagraph(titleRun("ЗВІТ", { bold: true })),
  centeredParagraph(titleRun("з практичної роботи № 1")),
  centeredParagraph(titleRun("з дисципліни «Алгоритми та структури даних»")),
  centeredParagraph(titleRun("на тему: «Оцінка складності алгоритмів»")),
  emptyLine(),
  emptyLine(),
  new Paragraph({
    alignment: AlignmentType.RIGHT,
    spacing: { after: 0, line: LINE_SPACING_15, lineRule: "auto" },
    children: [titleRun("Виконав: ст. гр. ПЗПІ-25-6")],
  }),
  new Paragraph({
    alignment: AlignmentType.RIGHT,
    spacing: { after: 0, line: LINE_SPACING_15, lineRule: "auto" },
    children: [titleRun("Коновалов О. О.")],
  }),
  emptyLine(),
  new Paragraph({
    alignment: AlignmentType.RIGHT,
    spacing: { after: 0, line: LINE_SPACING_15, lineRule: "auto" },
    children: [titleRun("Перевірив: Олійник О. О.")],
  }),
  emptyLine(),
  emptyLine(),
  emptyLine(),
  emptyLine(),
  emptyLine(),
  emptyLine(),
  centeredParagraph(titleRun("Харків — 2026")),
];

// ─── BODY SECTIONS ───────────────────────────────────────────────────

const bodyParagraphs = [
  // 1 МЕТА РОБОТИ
  sectionHeading("1", "Мета роботи", { pageBreakBefore: true }),
  bodyParagraph(
    "Вивчення методів оцінки алгоритмів, розгляд поняття асимптотична оцінка та його застосування в оцінці складності алгоритмів.",
  ),

  // 2 ЗАВДАННЯ
  sectionHeading("2", "Завдання"),
  bodyParagraph(
    "1. Написати сортування бульбашкою. Оцінити складність алгоритму.",
  ),
  bodyParagraph(
    "2. Довести, що для алгоритму з функцією залежності часу роботи від об'єму вхідних даних T(n)=5n²+7n−4, вірна рівність T(n)=Θ(n²).",
  ),
  bodyParagraph(
    "3. Довести, що для алгоритму з функцією T(n)=an+b наступні рівності вірні або ні: T(n)=Θ(n²), T(n)=O(n²), T(n)=Ω(n²).",
  ),
  bodyParagraph(
    "4. Написати процедуру об'єднання двох впорядкованих масивів в один впорядкований. Складність алгоритму — лінійна.",
  ),

  // 3 ХІД РОБОТИ
  sectionHeading("3", "Хід роботи"),

  // 3.1 Сортування бульбашкою
  subsectionHeading("3.1", "Сортування бульбашкою"),
  bodyParagraph(
    "Сортування бульбашкою порівнює сусідні елементи масиву та міняє їх місцями, якщо вони стоять у неправильному порядку. Процес повторюється, поки масив не буде відсортований.",
  ),

  listingCaption("3.1", "Сортування бульбашкою"),
  ...codeBlock(
    `function bubbleSort(arr, n):
    for i = 0 to n-2:
        for j = 0 to n-i-2:
            if arr[j] > arr[j+1]:
                swap(arr[j], arr[j+1])`,
  ),

  tableCaption("3.1", "Оцінка складності сортування бульбашкою"),
  complexityTable([
    ["1", "for i = 0 to n-2", "C1", "n"],
    ["2", "for j = 0 to n-i-2", "C2", "Σ(n-i-1), i=0..n-2"],
    ["3", "if arr[j] > arr[j+1]", "C3", "Σ(n-i-1), i=0..n-2"],
    ["4", "swap(arr[j], arr[j+1])", "C4", "Σ(n-i-1), i=0..n-2"],
  ]),

  formulaParagraph("T(n) = C1·n + (C2+C3+C4)·Σ(n-i-1)", "3.1"),
  bodyParagraph(
    "Σ(n-i-1) від i=0 до n-2 — це сума арифметичної прогресії: (n-1)+(n-2)+...+1 = n(n-1)/2",
  ),
  formulaParagraph("T(n) = C1·n + (C2+C3+C4)·n(n-1)/2", "3.2"),
  bodyParagraph(
    "Домінуючий член — n². Відкидаємо константи та менші порядки.",
  ),
  boldParagraph("Результат: T(n) = Θ(n²)"),

  // 3.2 Доведення T(n)=5n²+7n-4 = Θ(n²)
  subsectionHeading("3.2", "Доведення T(n)=5n²+7n−4 = Θ(n²)"),
  bodyParagraph(
    "За визначенням Θ: потрібно знайти C₁, C₂ > 0 і n₀ такі, що C₁·n² ≤ 5n²+7n-4 ≤ C₂·n².",
  ),
  bodyParagraph(
    "Ділимо на n²: C₁ ≤ 5 + 7/n - 4/n² ≤ C₂.",
  ),
  bodyParagraph(
    "Верхня межа: при n ≥ 1, 5 + 7/n - 4/n² ≤ 5 + 7 = 12. Отже C₂ = 12.",
  ),
  bodyParagraph(
    "Нижня межа: при n ≥ 1, 5 + 7/n - 4/n² ≥ 5 - 4 = 1. Отже C₁ = 1.",
  ),
  boldParagraph("Результат: C₁=1, C₂=12, n₀=1. T(n) = Θ(n²). ∎"),

  // 3.3 Перевірка T(n)=an+b
  subsectionHeading("3.3", "Перевірка T(n)=an+b"),
  bodyParagraph(
    "a) T(n) = Θ(n²)? Потрібно C₁n² ≤ an+b ≤ C₂n². Ділимо на n²: C₁ ≤ a/n + b/n². При n→∞ вираз прямує до 0, тому C₁ > 0 не існує.",
  ),
  boldParagraph("T(n) ≠ Θ(n²)"),
  bodyParagraph(
    "b) T(n) = O(n²)? Потрібно an+b ≤ C·n². При n ≥ 1: an+b ≤ (a+b)·n ≤ (a+b)·n². Отже C = a+b.",
  ),
  boldParagraph("T(n) = O(n²) ✓"),
  bodyParagraph(
    "c) T(n) = Ω(n²)? Потрібно C·n² ≤ an+b. C ≤ a/n + b/n² → 0. Не існує C > 0.",
  ),
  boldParagraph("T(n) ≠ Ω(n²)"),

  // 3.4 Об'єднання двох впорядкованих масивів
  subsectionHeading("3.4", "Об'єднання двох впорядкованих масивів"),
  bodyParagraph(
    "Алгоритм merge проходить обидва масиви одночасно, на кожному кроці вибираючи менший елемент. Кожен елемент обробляється рівно один раз.",
  ),

  listingCaption("3.2", "Об'єднання впорядкованих масивів"),
  ...codeBlock(
    `function merge(A, B):
    result = [], i = 0, j = 0
    while i < len(A) and j < len(B):
        if A[i] <= B[j]:
            result.append(A[i]); i++
        else:
            result.append(B[j]); j++
    append remaining A[i..] to result
    append remaining B[j..] to result
    return result`,
  ),

  tableCaption("3.2", "Оцінка складності об'єднання масивів"),
  complexityTable([
    ["1", "i = 0, j = 0", "C1", "1"],
    ["2", "while i < len(A) and j < len(B)", "C2", "≤ n"],
    ["3", "порівняння + append + інкремент", "C3", "≤ n"],
    ["4", "append залишків", "C4", "≤ n"],
  ]),

  bodyParagraph(
    "Загальна кількість ітерацій = m + k = n (де n — сума довжин масивів).",
  ),
  boldParagraph("Результат: T(n) = Θ(n) — лінійна складність"),

  // 4 ВИСНОВКИ
  sectionHeading("4", "Висновки", { pageBreakBefore: true }),
  bodyParagraph(
    "У ході практичного заняття було вивчено методи оцінки складності алгоритмів. Проаналізовано сортування бульбашкою (Θ(n²)), доведено асимптотичні оцінки для заданих функцій, та реалізовано алгоритм злиття двох впорядкованих масивів з лінійною складністю Θ(n).",
  ),
];

// ─── DOCUMENT ────────────────────────────────────────────────────────

const doc = new Document({
  styles: {
    default: {
      document: {
        run: {
          font: FONT,
          size: BODY_SIZE,
          language: { value: "uk-UA" },
        },
        paragraph: {
          spacing: { after: 0, line: LINE_SPACING_15, lineRule: "auto" },
        },
      },
    },
    paragraphStyles: [
      {
        id: "Heading1",
        name: "Heading 1",
        basedOn: "Normal",
        next: "Normal",
        quickFormat: true,
        run: { size: BODY_SIZE, bold: true, font: FONT },
        paragraph: {
          spacing: { before: 240, after: 120, line: LINE_SPACING_15, lineRule: "auto" },
          outlineLevel: 0,
        },
      },
      {
        id: "Heading2",
        name: "Heading 2",
        basedOn: "Normal",
        next: "Normal",
        quickFormat: true,
        run: { size: BODY_SIZE, bold: true, font: FONT },
        paragraph: {
          spacing: { before: 120, after: 60, line: LINE_SPACING_15, lineRule: "auto" },
          outlineLevel: 1,
        },
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { ...margins, header: 708, footer: 708 },
        },
        titlePage: true,
      },
      headers: {
        default: new Header({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [
                new TextRun({
                  children: [PageNumber.CURRENT],
                  font: FONT,
                  size: BODY_SIZE,
                }),
              ],
            }),
          ],
        }),
      },
      children: [
        ...titlePageParagraphs,
        ...bodyParagraphs,
      ],
    },
  ],
});

// ─── Output ──────────────────────────────────────────────────────────

const outputPath = join(__dirname, "Звіт_ПЗ1_Коновалов_ПЗПІ-25-6.docx");
const buffer = await Packer.toBuffer(doc);
writeFileSync(outputPath, buffer);
console.log(`Created: ${outputPath} (${buffer.length} bytes)`);
