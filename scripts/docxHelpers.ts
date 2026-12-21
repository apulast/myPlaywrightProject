/**
 * Shared helpers for generating knowledge-repo Word documents with the `docx` library.
 */
import {
  AlignmentType,
  BorderStyle,
  ExternalHyperlink,
  Footer,
  HeadingLevel,
  PageNumber,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';

export const BRAND = '1F4E79';

export function title(text: string, subtitle?: string): Paragraph[] {
  const out = [
    new Paragraph({
      heading: HeadingLevel.TITLE,
      alignment: AlignmentType.CENTER,
      spacing: { after: 120 },
      children: [new TextRun({ text, bold: true, size: 40, color: BRAND })],
    }),
  ];
  if (subtitle) {
    out.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 300 },
        children: [new TextRun({ text: subtitle, italics: true, size: 22, color: '555555' })],
      })
    );
  }
  return out;
}

export function h1(text: string): Paragraph {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    pageBreakBefore: false,
    spacing: { before: 360, after: 140 },
    children: [new TextRun({ text, bold: true, size: 30, color: BRAND })],
  });
}

export function h2(text: string): Paragraph {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 240, after: 100 },
    children: [new TextRun({ text, bold: true, size: 26, color: '2E74B5' })],
  });
}

export function h3(text: string): Paragraph {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 180, after: 80 },
    children: [new TextRun({ text, bold: true, size: 23 })],
  });
}

/** Paragraph text. Supports **bold** segments. */
export function p(text: string, opts: { italics?: boolean; color?: string } = {}): Paragraph {
  return new Paragraph({ spacing: { after: 100 }, children: runs(text, 22, opts) });
}

export function bullet(text: string, level = 0): Paragraph {
  return new Paragraph({ bullet: { level }, spacing: { after: 50 }, children: runs(text, 22) });
}

export function code(text: string): Paragraph[] {
  const out = text.split('\n').map(
    (line) =>
      new Paragraph({
        spacing: { after: 0 },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'F2F2F2' },
        children: [new TextRun({ text: line || ' ', font: 'Consolas', size: 19, color: 'A31515' })],
      })
  );
  out.push(new Paragraph({ spacing: { after: 60 }, children: [] }));
  return out;
}

export function callout(text: string, fill = 'E8F1FA'): Paragraph {
  return new Paragraph({
    spacing: { before: 100, after: 140 },
    shading: { type: ShadingType.CLEAR, color: 'auto', fill },
    border: { left: { style: BorderStyle.SINGLE, size: 18, color: BRAND, space: 6 } },
    children: runs(text, 22),
  });
}

export function link(label: string, url: string): Paragraph {
  return new Paragraph({
    bullet: { level: 0 },
    spacing: { after: 50 },
    children: [
      new ExternalHyperlink({
        link: url,
        children: [new TextRun({ text: label, style: 'Hyperlink', size: 22 })],
      }),
      new TextRun({ text: `  (${url})`, size: 18, color: '777777' }),
    ],
  });
}

/** Simple table. First row is the header. Cell text supports **bold** and "\n" line breaks. */
export function table(rows: string[][], widths?: number[]): Table {
  const cols = rows[0].length;
  const w = widths ?? Array(cols).fill(Math.floor(100 / cols));
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: rows.map(
      (r, i) =>
        new TableRow({
          tableHeader: i === 0,
          children: r.map(
            (cell, c) =>
              new TableCell({
                width: { size: w[c], type: WidthType.PERCENTAGE },
                shading: i === 0 ? { type: ShadingType.CLEAR, color: 'auto', fill: BRAND } : undefined,
                margins: { top: 60, bottom: 60, left: 90, right: 90 },
                children: cell.split('\n').map(
                  (line) =>
                    new Paragraph({
                      spacing: { after: 30 },
                      children:
                        i === 0
                          ? [new TextRun({ text: line, bold: true, color: 'FFFFFF', size: 20 })]
                          : runs(line, 20),
                    })
                ),
              })
          ),
        })
    ),
  });
}

export function spacer(): Paragraph {
  return new Paragraph({ spacing: { after: 120 }, children: [] });
}

export function pageNumberFooter(label: string): Footer {
  return new Footer({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({ text: `${label}  |  Page `, size: 16, color: '888888' }),
          new TextRun({ children: [PageNumber.CURRENT], size: 16, color: '888888' }),
        ],
      }),
    ],
  });
}

function runs(text: string, size: number, opts: { italics?: boolean; color?: string } = {}): TextRun[] {
  return text
    .split(/(\*\*[^*]+\*\*|`[^`]+`)/g)
    .filter((s) => s.length > 0)
    .map((seg) => {
      if (seg.startsWith('**') && seg.endsWith('**')) {
        return new TextRun({ text: seg.slice(2, -2), bold: true, size, italics: opts.italics, color: opts.color });
      }
      if (seg.startsWith('`') && seg.endsWith('`')) {
        return new TextRun({ text: seg.slice(1, -1), font: 'Consolas', size: size - 2, color: 'A31515' });
      }
      return new TextRun({ text: seg, size, italics: opts.italics, color: opts.color });
    });
}
