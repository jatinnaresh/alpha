require("dotenv").config();
const express = require("express");
const cors = require("cors");
const fetch = require("node-fetch");
const path = require("path");
const { Document, Packer, Paragraph, HeadingLevel, TextRun } = require("docx");
const ExcelJS = require("exceljs");

const app = express();
const PORT = process.env.PORT || 3000;
const GROQ_API_KEY = process.env.GROQ_API_KEY;
const GROQ_URL = "https://api.groq.com/openai/v1/chat/completions";
const MODEL = "llama-3.3-70b-versatile";

app.use(cors());
app.use(express.json({ limit: "5mb" }));
app.use(express.static(__dirname));

const SYSTEM_PROMPT =
  "You are Alpha, a helpful AI chat assistant created by Jatin Naresh. " +
  "You answer questions clearly, write and explain code well using markdown code blocks with language tags, " +
  "and you only produce text/code responses (never images). Be concise but complete.";

app.get("/api/health", (req, res) => {
  res.json({ ok: true, keyConfigured: Boolean(GROQ_API_KEY) });
});

app.post("/api/chat", async (req, res) => {
  try {
    if (!GROQ_API_KEY) {
      return res.status(500).json({
        error:
          "No API key configured on the server. Add GROQ_API_KEY to your .env file (see .env.example).",
      });
    }

    const { messages } = req.body;
    if (!Array.isArray(messages)) {
      return res.status(400).json({ error: "messages array is required" });
    }

    const groqRes = await fetch(GROQ_URL, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${GROQ_API_KEY}`,
      },
      body: JSON.stringify({
        model: MODEL,
        messages: [{ role: "system", content: SYSTEM_PROMPT }, ...messages],
        temperature: 0.7,
        max_tokens: 2048,
      }),
    });

    const data = await groqRes.json();

    if (!groqRes.ok) {
      console.error("Groq API error:", data);
      return res.status(groqRes.status).json({
        error: data?.error?.message || "The chat API returned an error.",
      });
    }

    const reply = data.choices?.[0]?.message?.content || "";
    res.json({ reply });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: "Server error while contacting the chat API." });
  }
});

app.post("/api/export/word", async (req, res) => {
  try {
    const { title, content } = req.body;
    if (!content) return res.status(400).json({ error: "content is required" });

    const paragraphs = [
      new Paragraph({
        text: title || "Alpha - Exported Document",
        heading: HeadingLevel.HEADING_1,
      }),
      new Paragraph({ text: "" }),
    ];

    content.split("\n").forEach((line) => {
      if (line.startsWith("### ")) {
        paragraphs.push(new Paragraph({ text: line.slice(4), heading: HeadingLevel.HEADING_3 }));
      } else if (line.startsWith("## ")) {
        paragraphs.push(new Paragraph({ text: line.slice(3), heading: HeadingLevel.HEADING_2 }));
      } else if (line.startsWith("# ")) {
        paragraphs.push(new Paragraph({ text: line.slice(2), heading: HeadingLevel.HEADING_1 }));
      } else {
        paragraphs.push(new Paragraph({ children: [new TextRun(line)] }));
      }
    });

    const doc = new Document({ sections: [{ children: paragraphs }] });
    const buffer = await Packer.toBuffer(doc);

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    );
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="${(title || "alpha-document").replace(/[^\w\-]/g, "_")}.docx"`
    );
    res.send(buffer);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: "Could not generate the Word file." });
  }
});

app.post("/api/export/excel", async (req, res) => {
  try {
    const { title, content } = req.body;
    if (!content) return res.status(400).json({ error: "content is required" });

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Sheet1");

    const lines = content.split("\n").filter((l) => l.trim().length > 0);

    const looksLikeTable = lines.some((l) => l.includes("|")) || lines.some((l) => l.includes(","));

    if (looksLikeTable) {
      lines.forEach((line) => {
        if (/^\|?\s*-+\s*(\|\s*-+\s*)*\|?$/.test(line)) return;
        const cells = line.includes("|")
          ? line.split("|").map((c) => c.trim()).filter((c) => c.length > 0)
          : line.split(",").map((c) => c.trim());
        sheet.addRow(cells);
      });
      sheet.getRow(1).font = { bold: true };
      sheet.columns.forEach((col) => {
        col.width = 22;
      });
    } else {
      sheet.addRow(["Content"]);
      sheet.getRow(1).font = { bold: true };
      lines.forEach((line) => sheet.addRow([line]));
      sheet.getColumn(1).width = 80;
    }

    const buffer = await workbook.xlsx.writeBuffer();
    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="${(title || "alpha-sheet").replace(/[^\w\-]/g, "_")}.xlsx"`
    );
    res.send(buffer);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: "Could not generate the Excel file." });
  }
});

app.listen(PORT, () => {
  console.log(`Alpha is running -> http://localhost:${PORT}`);
});