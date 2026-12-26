import fs from "fs";
import path from "path";
import express from "express";
import cors from "cors";
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  PageBreak,
  HeadingLevel,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  ShadingType,
  AlignmentType,
  LevelFormat,
  Footer,
  ImageRun
} from "docx";

const app = express();
app.use(cors());
app.use(express.json({ limit: "25mb" }));
app.use(express.static("public"));

const PORT = process.env.PORT || 10000;
const API_KEY = process.env.GEMINI_API_KEY;

const BRAND_COLOR = "7A1F3D";
const TEXT_COLOR = "111111";
const MUTED_COLOR = "444444";
const BORDER_COLOR = "D0D0D8";
const TABLE_HEADER_BG = "7A1F3D";
const TABLE_ALT_BG = "F7F5F6";

const LOGO_PATH = path.resolve("public/logo.jpg");

function parseDataUrl(dataUrl) {
  const match = /^data:([^;]+);base64,(.+)$/.exec(dataUrl || "");
  if (!match) return null;
  return { mimeType: match[1], data: match[2] };
}

function normalizeText(str) {
  return (str || "")
    .replace(/^#{1,6}\s*/gm, "")
    .replace(/\$(?:\\mathrm\{)?H_2SO_4\}?\$/g, "H2SO4")
    .replace(/H_2SO_4/g, "H2SO4")
    .replace(/\r/g, "");
}

function parseInlineRuns(
  text,
  { font = "Verdana", size = 20, color = TEXT_COLOR, bold = false, italics = false } = {}
) {
  const cleaned = normalizeText(text);
  const tokenRegex = /(\*\*[^*\n]+?\*\*|\*[^*\n]+?\*|`[^`\n]+?`)/g;
  const runs = [];
  let lastIndex = 0;
  let match;

  while ((match = tokenRegex.exec(cleaned)) !== null) {
    if (match.index > lastIndex) {
      const plain = cleaned.slice(lastIndex, match.index);
      if (plain) {
        runs.push(new TextRun({ text: plain, font, size, color, bold, italics }));
      }
    }

    const token = match[0];
    if (token.startsWith("**") && token.endsWith("**")) {
      runs.push(
        new TextRun({
          text: token.slice(2, -2),
          font,
          size,
          color,
          bold: true,
          italics
        })
      );
    } else if (token.startsWith("*") && token.endsWith("*")) {
      runs.push(
        new TextRun({
          text: token.slice(1, -1),
          font,
          size,
          color,
          bold,
          italics: true
        })
      );
    } else if (token.startsWith("`") && token.endsWith("`")) {
      runs.push(
        new TextRun({
          text: token.slice(1, -1),
          font,
          size,
          color: MUTED_COLOR,
          bold,
          italics
        })
      );
    }

    lastIndex = tokenRegex.lastIndex;
  }

  if (lastIndex < cleaned.length) {
    const rest = cleaned.slice(lastIndex);
    if (rest) {
      runs.push(new TextRun({ text: rest, font, size, color, bold, italics }));
    }
  }

  if (runs.length === 0) {
    runs.push(new TextRun({ text: "", font, size, color, bold, italics }));
  }

  return runs;
}

function isTableRow(line) {
  const trimmed = line.trim();
  return trimmed.startsWith("|") && trimmed.endsWith("|") && trimmed.split("|").length >= 3;
}

function isSeparatorRow(cells) {
  return cells.every((c) => /^:?-+:?$/.test(c.trim()));
}

function buildWordTable(rows) {
  const parsedRows = rows
    .map((line) =>
      line
        .trim()
        .slice(1, -1)
        .split("|")
        .map((cell) => cell.trim())
    )
    .filter((cells, idx) => !(idx === 1 && isSeparatorRow(cells)));

  if (parsedRows.length === 0) return null;

  const colCount = Math.max(...parsedRows.map((r) => r.length));
  const colWidthPct = Math.floor(100 / colCount);

  const tableRows = parsedRows.map((cells, rowIndex) => {
    const isHeader = rowIndex === 0;
    const cellNodes = [];

    for (let c = 0; c < colCount; c++) {
      const cellText = cells[c] || "";
      const shading = isHeader
        ? { type: ShadingType.CLEAR, color: "auto", fill: TABLE_HEADER_BG }
        : rowIndex % 2 === 0
          ? { type: ShadingType.CLEAR, color: "auto", fill: TABLE_ALT_BG }
          : undefined;

      cellNodes.push(
        new TableCell({
          width: { size: colWidthPct, type: WidthType.PERCENTAGE },
          shading,
          margins: { top: 100, bottom: 100, left: 140, right: 140 },
          borders: {
            top: { style: BorderStyle.SINGLE, size: 4, color: BORDER_COLOR },
            bottom: { style: BorderStyle.SINGLE, size: 4, color: BORDER_COLOR },
            left: { style: BorderStyle.SINGLE, size: 4, color: BORDER_COLOR },
            right: { style: BorderStyle.SINGLE, size: 4, color: BORDER_COLOR }
          },
          children: [
            new Paragraph({
              spacing: { before: 0, after: 0 },
              children: parseInlineRuns(cellText, {
                font: "Verdana",
                size: 18,
                color: isHeader ? "FFFFFF" : TEXT_COLOR,
                bold: isHeader
              })
            })
          ]
        })
      );
    }

    return new TableRow({
      tableHeader: isHeader,
      cantSplit: true,
      children: cellNodes
    });
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: tableRows
  });
}

function buildDocxChildren(markdownText) {
  const lines = normalizeText(markdownText).split("\n");
  const children = [];
  let seenTitle = false;
  let i = 0;

  while (i < lines.length) {
    const line = lines[i].trim();

    if (!line) {
      i++;
      continue;
    }

    if (line === "--- PAGEBREAK ---") {
      children.push(new Paragraph({ children: [new PageBreak()] }));
      i++;
      continue;
    }

    if (/^---+$/.test(line)) {
      children.push(
        new Paragraph({
          spacing: { before: 140, after: 140 },
          border: {
            bottom: { style: BorderStyle.SINGLE, size: 6, color: BORDER_COLOR, space: 1 }
          }
        })
      );
      i++;
      continue;
    }

    if (isTableRow(line)) {
      const tableLines = [];
      while (i < lines.length && isTableRow(lines[i].trim())) {
        tableLines.push(lines[i].trim());
        i++;
      }
      const table = buildWordTable(tableLines);
      if (table) {
        children.push(table);
        children.push(new Paragraph({ spacing: { before: 0, after: 120 } }));
      }
      continue;
    }

    if (!seenTitle) {
      seenTitle = true;
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          spacing: { before: 60, after: 160 },
          keepNext: true,
          border: {
            bottom: { style: BorderStyle.SINGLE, size: 12, color: BRAND_COLOR, space: 6 }
          },
          children: parseInlineRuns(line.replace(/^\*\*|\*\*$/g, ""), {
            font: "Verdana",
            size: 30,
            color: BRAND_COLOR,
            bold: true
          })
        })
      );
      i++;
      continue;
    }

    if (/^\*\*[^*]+\*\*$/.test(line)) {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 260, after: 100 },
          keepNext: true,
          border: {
            bottom: { style: BorderStyle.SINGLE, size: 4, color: BORDER_COLOR, space: 4 }
          },
          children: parseInlineRuns(line.slice(2, -2), {
            font: "Verdana",
            size: 24,
            color: TEXT_COLOR,
            bold: true
          })
        })
      );
      i++;
      continue;
    }

    const bulletMatch = /^[-*]\s+(.+)$/.exec(line);
    if (bulletMatch) {
      children.push(
        new Paragraph({
          numbering: { reference: "wset-bullets", level: 0 },
          spacing: { before: 30, after: 70 },
          children: parseInlineRuns(bulletMatch[1], {
            font: "Verdana",
            size: 19,
            color: TEXT_COLOR
          })
        })
      );
      i++;
      continue;
    }

    const numberedMatch = /^\d+\.\s+(.+)$/.exec(line);
    if (numberedMatch) {
      children.push(
        new Paragraph({
          numbering: { reference: "wset-numbers", level: 0 },
          spacing: { before: 30, after: 70 },
          children: parseInlineRuns(numberedMatch[1], {
            font: "Verdana",
            size: 19,
            color: TEXT_COLOR
          })
        })
      );
      i++;
      continue;
    }

    children.push(
      new Paragraph({
        spacing: { before: 40, after: 110, line: 276 },
        children: parseInlineRuns(line, {
          font: "Verdana",
          size: 19,
          color: TEXT_COLOR
        })
      })
    );
    i++;
  }

  return children;
}

function buildFooter() {
  const logoExists = fs.existsSync(LOGO_PATH);
  if (!logoExists) {
    return new Footer({ children: [] });
  }

  const logoBuffer = fs.readFileSync(LOGO_PATH);
  // 2.5 cm ≈ 94.5 px bij 96 dpi; behoud de originele beeldverhouding van de bijgevoegde banner
  const targetWidthPx = 95;
  const targetHeightPx = 30;

  return new Footer({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 80, after: 0 },
        children: [
          new ImageRun({
            type: "jpg",
            data: logoBuffer,
            transformation: { width: targetWidthPx, height: targetHeightPx }
          })
        ]
      })
    ]
  });
}

app.post("/fiche", async (req, res) => {
  try {
    if (!API_KEY) {
      return res.status(500).json({ error: "GEMINI_API_KEY ontbreekt op de server." });
    }

    const { systemPrompt, userPrompt, attachments = [], exportDocx = true } = req.body;

    const parts = [{ text: userPrompt }];
    for (const att of attachments) {
      const parsed = parseDataUrl(att.dataUrl);
      if (parsed && parsed.mimeType.startsWith("image/")) {
        parts.push({
          inlineData: {
            mimeType: parsed.mimeType,
            data: parsed.data
          }
        });
      }
    }

    const geminiRes = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.8-flash:generateContent?key=${API_KEY}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          systemInstruction: { parts: [{ text: systemPrompt }] },
          contents: [{ role: "user", parts }],
          tools: [{ google_search: {} }]
        })
      }
    );

    const geminiData = await geminiRes.json();
    if (!geminiRes.ok) {
      return res.status(geminiRes.status).json({
        error: geminiData.error?.message || "Fout bij Gemini API"
      });
    }

    const text =
      geminiData.candidates?.[0]?.content?.parts
        ?.map((p) => p.text || "")
        .join("\n")
        .trim() || "";

    let docxBase64 = null;
    if (exportDocx && text) {
      const doc = new Document({
        numbering: {
          config: [
            {
              reference: "wset-bullets",
              levels: [
                {
                  level: 0,
                  format: LevelFormat.BULLET,
                  text: "•",
                  alignment: AlignmentType.LEFT,
                  style: { paragraph: { indent: { left: 540, hanging: 260 } } }
                }
              ]
            },
            {
              reference: "wset-numbers",
              levels: [
                {
                  level: 0,
                  format: LevelFormat.DECIMAL,
                  text: "%1.",
                  alignment: AlignmentType.LEFT,
                  style: { paragraph: { indent: { left: 540, hanging: 260 } } }
                }
              ]
            }
          ]
        },
        sections: [
          {
            properties: {
              page: {
                size: { width: 11906, height: 16838 },
                margin: { top: 900, right: 900, bottom: 1100, left: 900 }
              }
            },
            footers: {
              default: buildFooter()
            },
            children: buildDocxChildren(text)
          }
        ]
      });
      const buffer = await Packer.toBuffer(doc);
      docxBase64 = buffer.toString("base64");
    }

    res.json({ text, docxBase64 });
  } catch (err) {
    res.status(500).json({ error: err.message || "Serverfout" });
  }
});

app.listen(PORT, () => {
  console.log(`WSET Fiche server actief op http://localhost:${PORT}`);
});
