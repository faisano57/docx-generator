const express = require("express");
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  AlignmentType,
  ShadingType,
} = require("docx");

const app = express();
app.use(express.json({ limit: "5mb" }));

// ألوان الفيشة (نفس color palette ديال ELE Suite)
const COLORS = {
  motivacion: "3A86FF",
  explicacion: "06D6A0",
  practica: "FF6B35",
  interaccion: "FFD166",
  produccion: "EF476F",
};

function stageColor(index) {
  const list = [
    COLORS.motivacion,
    COLORS.explicacion,
    COLORS.practica,
    COLORS.interaccion,
    COLORS.produccion,
  ];
  return list[index % list.length];
}

function buildStageTable(stage, index) {
  const color = stageColor(index);
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: color },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: color },
      left: { style: BorderStyle.SINGLE, size: 4, color: color },
      right: { style: BorderStyle.SINGLE, size: 4, color: color },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" },
      insideVertical: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            shading: { type: ShadingType.CLEAR, fill: color },
            width: { size: 100, type: WidthType.PERCENTAGE },
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text: `${stage.title}  •  ${stage.duration || ""}`,
                    bold: true,
                    color: "FFFFFF",
                    size: 24,
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
      new TableRow({
        children: [
          new TableCell({
            children: [
              new Paragraph({
                spacing: { before: 100, after: 100 },
                children: [new TextRun({ text: stage.content || "", size: 22 })],
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

app.post("/generate-ficha", async (req, res) => {
  try {
    const {
      titulo,
      nivel,
      unidad,
      fecha,
      objetivos,
      stages, // [{title, duration, content}, ...] 5 etapas
      vocabulario,
      notas,
    } = req.body;

    const children = [];

    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({ text: titulo || "Ficha Didáctica", bold: true, size: 40, color: "3A86FF" }),
        ],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 200 },
        children: [
          new TextRun({
            text: `${nivel || ""}  •  ${unidad || ""}  •  ${fecha || ""}`,
            italics: true,
            size: 22,
            color: "666666",
          }),
        ],
      })
    );

    if (objetivos) {
      children.push(
        new Paragraph({
          spacing: { before: 200, after: 100 },
          children: [new TextRun({ text: "Objetivos", bold: true, size: 26, color: "06D6A0" })],
        }),
        new Paragraph({ children: [new TextRun({ text: objetivos, size: 22 })] })
      );
    }

    children.push(
      new Paragraph({
        spacing: { before: 300, after: 150 },
        children: [new TextRun({ text: "Desarrollo de la clase", bold: true, size: 28 })],
      })
    );

    (stages || []).forEach((stage, i) => {
      children.push(buildStageTable(stage, i));
      children.push(new Paragraph({ text: "", spacing: { after: 150 } }));
    });

    if (vocabulario) {
      children.push(
        new Paragraph({
          spacing: { before: 200, after: 100 },
          children: [new TextRun({ text: "Vocabulario clave", bold: true, size: 26, color: "FF6B35" })],
        }),
        new Paragraph({ children: [new TextRun({ text: vocabulario, size: 22 })] })
      );
    }

    if (notas) {
      children.push(
        new Paragraph({
          spacing: { before: 200, after: 100 },
          children: [new TextRun({ text: "Notas del profesor", bold: true, size: 26, color: "EF476F" })],
        }),
        new Paragraph({ children: [new TextRun({ text: notas, size: 22 })] })
      );
    }

    const doc = new Document({
      sections: [{ properties: {}, children }],
    });

    const buffer = await Packer.toBuffer(doc);
    const filename = `ficha_${(unidad || "clase").replace(/\s+/g, "_")}_${(fecha || "").replace(/\//g, "-")}.docx`;

    res.set({
      "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      "Content-Disposition": `attachment; filename="${filename}"`,
    });
    res.send(buffer);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
});

app.get("/health", (req, res) => res.json({ status: "ok" }));

const PORT = process.env.PORT || 4500;
app.listen(PORT, () => console.log(`docx-generator كيخدم على http://localhost:${PORT}`));
