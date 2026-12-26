import express from "express";
import cors from "cors";
import { Document, Packer, Paragraph, TextRun, PageBreak, HeadingLevel } from "docx";

const app = express();
app.use(cors());
app.use(express.json({ limit: "35mb" }));
app.use(express.static("public"));

const PORT = process.env.PORT || 3000;
const API_KEY = process.env.GEMINI_API_KEY;

function parseDataUrl(dataUrl) {
  const match = /^data:([^;]+);base64,(.+)$/.exec(dataUrl || "");
  if (!match) return null;
  return { mimeType: match[1], data: match[2] };
}

function buildDocxParagraphs(markdownText) {
  const lines = (markdownText || "").split(/\r?\n/);
  const paragraphs = [];

  for (const rawLine of lines) {
    const line = rawLine.trimEnd();
    if (line.trim() === "---PAGEBREAK---") {
      paragraphs.push(new Paragraph({ children: [new PageBreak()] }));
      continue;
    }
    if (line.startsWith("## ")) {
      paragraphs.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 240, after: 120 },
          keepNext: true,
          children: [new TextRun({ text: line.slice(3), font: "Verdana", size: 26, bold: true })]
        })
      );
      continue;
    }
    paragraphs.push(
      new Paragraph({
        spacing: { after: 100 },
        children: [new TextRun({ text: line, font: "Verdana", size: 22 })]
      })
    );
  }
  return paragraphs;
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
      `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-pro:generateContent?key=${API_KEY}`,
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
        error: geminiData?.error?.message || "Fout bij Gemini API"
      });
    }

    const text =
      geminiData?.candidates?.[0]?.content?.parts
        ?.map((p) => p.text || "")
        .join("\n")
        .trim() || "";

    let docxBase64 = null;
    if (exportDocx && text) {
      const doc = new Document({
        sections: [
          {
            properties: {
              page: { size: { width: 11906, height: 16838 } }
            },
            children: buildDocxParagraphs(text)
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
