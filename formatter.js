// ============================================================================
// formatter.js — Core document formatting logic (pure JS, no Python)
// ============================================================================
//
// Extracts content from PPTX/DOCX files using JSZip + xml2js, then
// rebuilds documents with Göteborgs Stad graphic profile using
// pptxgenjs (PPTX) and docx (DOCX).
// ============================================================================

const fs = require("fs");
const path = require("path");
const JSZip = require("jszip");
const xml2js = require("xml2js");

// ── Config: Göteborgs Stad design tokens ────────────────────────────────────
const CONFIG = {
  colors: {
    blue: "0077B3",
    black: "1A1A1A",
    gray: "4D4D4D",
    lightGray: "F5F5F5",
    white: "FFFFFF",
    green: "2E7D32",
    yellow: "F9A825",
    red: "C62828",
  },
  font: "Arial",
  tagline: "Hållbar stad \u2013 öppen för världen",
  org: "Grundskoleförvaltningen",
  docx: {
    pageWidth: 11906,
    pageHeight: 16838,
    marginTop: 1418,
    marginBottom: 1418,
    marginLeft: 1418,
    marginRight: 2552,
  },
};

// ============================================================================
// XML HELPERS
// ============================================================================

async function parseXml(xmlString) {
  return xml2js.parseStringPromise(xmlString, { explicitArray: true });
}

// Recursively extract text from XML node tree
function extractTextFromNode(node) {
  if (typeof node === "string") return node;
  if (!node) return "";

  let text = "";

  // Direct text content (a:t elements in PPTX, w:t in DOCX)
  if (node["a:t"]) {
    for (const t of node["a:t"]) {
      text += typeof t === "string" ? t : (t._ || t);
    }
  }
  if (node["w:t"]) {
    for (const t of node["w:t"]) {
      text += typeof t === "string" ? t : (t._ || t);
    }
  }

  // Recurse into child elements
  for (const key of Object.keys(node)) {
    if (key === "$" || key === "_") continue;
    const children = Array.isArray(node[key]) ? node[key] : [node[key]];
    for (const child of children) {
      if (typeof child === "object" && child !== null) {
        text += extractTextFromNode(child);
      }
    }
  }

  return text;
}

// ============================================================================
// PPTX CONTENT EXTRACTION (pure JS)
// ============================================================================

async function extractPptxContent(inputPath) {
  const data = fs.readFileSync(inputPath);
  const zip = await JSZip.loadAsync(data);

  // Find all slide files
  const slideFiles = Object.keys(zip.files)
    .filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
    .sort((a, b) => {
      const numA = parseInt(a.match(/slide(\d+)/)[1]);
      const numB = parseInt(b.match(/slide(\d+)/)[1]);
      return numA - numB;
    });

  const slides = [];

  for (const slideFile of slideFiles) {
    const xml = await zip.file(slideFile).async("string");
    const parsed = await parseXml(xml);

    const slideNum = parseInt(slideFile.match(/slide(\d+)/)[1]);
    const lines = [];

    // Navigate to shape tree: p:sld > p:cSld > p:spTree > p:sp
    const cSld =
      parsed["p:sld"] &&
      parsed["p:sld"]["p:cSld"] &&
      parsed["p:sld"]["p:cSld"][0];
    if (!cSld) continue;

    const spTree = cSld["p:spTree"] && cSld["p:spTree"][0];
    if (!spTree) continue;

    // Extract text from each shape
    const shapes = spTree["p:sp"] || [];
    for (const sp of shapes) {
      const txBody = sp["p:txBody"] && sp["p:txBody"][0];
      if (!txBody) continue;

      const paragraphs = txBody["a:p"] || [];
      for (const para of paragraphs) {
        let paraText = "";

        // Check for bullet/numbering
        const pPr = para["a:pPr"] && para["a:pPr"][0];
        let isBullet = false;
        let isNumbered = false;

        if (pPr) {
          if (pPr["a:buChar"]) isBullet = true;
          if (pPr["a:buAutoNum"]) isNumbered = true;
          // Level-based bullets (indented content often means bullets)
          const lvl = pPr.$ && pPr.$.lvl;
          if (lvl && parseInt(lvl) > 0) isBullet = true;
        }

        // Extract text runs
        const runs = para["a:r"] || [];
        for (const run of runs) {
          const tElements = run["a:t"] || [];
          for (const t of tElements) {
            paraText += typeof t === "string" ? t : t._ || "";
          }
        }

        // Also check for field text (a:fld)
        const fields = para["a:fld"] || [];
        for (const fld of fields) {
          const tElements = fld["a:t"] || [];
          for (const t of tElements) {
            paraText += typeof t === "string" ? t : t._ || "";
          }
        }

        paraText = paraText.trim();
        if (paraText) {
          if (isBullet) paraText = "\u2022 " + paraText;
          else if (isNumbered) paraText = "- " + paraText;
          lines.push(paraText);
        }
      }
    }

    if (lines.length > 0) {
      slides.push({
        index: slideNum - 1,
        number: slideNum,
        lines,
        fullText: lines.join(" "),
      });
    }
  }

  return slides;
}

// ============================================================================
// DOCX CONTENT EXTRACTION (pure JS)
// ============================================================================

async function extractDocxContent(inputPath) {
  const data = fs.readFileSync(inputPath);
  const zip = await JSZip.loadAsync(data);

  const docXml = await zip.file("word/document.xml").async("string");
  const parsed = await parseXml(docXml);

  const sections = [];

  // Navigate: w:document > w:body > w:p (paragraphs)
  const body =
    parsed["w:document"] &&
    parsed["w:document"]["w:body"] &&
    parsed["w:document"]["w:body"][0];
  if (!body) return sections;

  const paragraphs = body["w:p"] || [];

  for (const para of paragraphs) {
    const pPr = para["w:pPr"] && para["w:pPr"][0];

    // Detect heading level
    let headingLevel = 0;
    if (pPr) {
      const pStyle = pPr["w:pStyle"] && pPr["w:pStyle"][0];
      if (pStyle && pStyle.$) {
        const styleVal = pStyle.$.val || pStyle.$["w:val"] || "";
        const headingMatch = styleVal.match(/Heading(\d+)|heading(\d+)|Rubrik(\d+)/i);
        if (headingMatch) {
          headingLevel = parseInt(headingMatch[1] || headingMatch[2] || headingMatch[3]);
        }
      }
    }

    // Detect list (numbering)
    let isBullet = false;
    let isNumbered = false;
    if (pPr) {
      const numPr = pPr["w:numPr"] && pPr["w:numPr"][0];
      if (numPr) {
        const numId = numPr["w:numId"] && numPr["w:numId"][0];
        const numIdVal = numId && numId.$ && (numId.$.val || numId.$["w:val"]);
        // numId 0 means no numbering
        if (numIdVal && numIdVal !== "0") {
          // Heuristic: lower numId values are often bullets, but this is imprecise.
          // We'll mark all as bullets for simplicity.
          isBullet = true;
        }
      }
    }

    // Extract text from runs
    let text = "";
    const runs = para["w:r"] || [];
    for (const run of runs) {
      const tElements = run["w:t"] || [];
      for (const t of tElements) {
        text += typeof t === "string" ? t : t._ || "";
      }
    }

    text = text.trim();

    if (headingLevel >= 1 && headingLevel <= 4) {
      sections.push({ type: "h" + headingLevel, text });
    } else if (isBullet) {
      sections.push({ type: "bullet", text });
    } else if (isNumbered) {
      sections.push({ type: "numbered", text });
    } else if (text) {
      sections.push({ type: "body", text });
    }
  }

  return sections;
}

// ============================================================================
// PPTX FORMATTER
// ============================================================================

async function formatPptx(inputPath, outputPath, logoData) {
  const pptxgen = require("pptxgenjs");

  const slides = await extractPptxContent(inputPath);
  if (slides.length === 0) {
    throw new Error("Kunde inte hitta något innehåll i presentationen.");
  }

  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = CONFIG.org + ", Göteborgs Stad";

  const logoB64 = logoData
    ? "image/png;base64," + logoData.toString("base64")
    : null;

  // ── Detect slide type ──
  function classifySlide(slide) {
    const textLower = slide.fullText.toLowerCase();
    const lineCount = slide.lines.length;
    const hasBullets = slide.lines.some(
      (l) => /^[\u2022\-\*]/.test(l.trim()) || /^\d+[\.\)]/.test(l.trim())
    );

    if (
      lineCount <= 4 &&
      (textLower.includes("tack") ||
        textLower.includes("frågor") ||
        slide.index === 0)
    ) {
      return "title";
    }

    if (lineCount <= 4 && !hasBullets) return "section";

    return "content";
  }

  // ── Build each slide ──
  for (const slide of slides) {
    const type = classifySlide(slide);
    const s = pres.addSlide();

    if (type === "section") {
      // Blue background section slide
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0,
        y: 0,
        w: 10,
        h: 5.625,
        fill: { color: CONFIG.colors.blue },
      });
      s.addText(CONFIG.tagline, {
        x: 0.5,
        y: 0.2,
        w: 6,
        h: 0.3,
        fontSize: 8,
        fontFace: CONFIG.font,
        color: CONFIG.colors.white,
      });
      if (logoB64) {
        s.addImage({ data: logoB64, x: 8.6, y: 0.12, w: 1.13, h: 0.38 });
      }
      const title = slide.lines[0] || "";
      const subtitle = slide.lines.slice(1).join("\n");
      s.addText(title, {
        x: 0.8,
        y: 1.8,
        w: 8.4,
        h: 1.2,
        fontSize: 32,
        fontFace: CONFIG.font,
        bold: true,
        color: CONFIG.colors.white,
      });
      if (subtitle) {
        s.addText(subtitle, {
          x: 0.8,
          y: 3.1,
          w: 8.4,
          h: 1,
          fontSize: 16,
          fontFace: CONFIG.font,
          color: CONFIG.colors.white,
        });
      }
    } else if (type === "title") {
      if (logoB64) {
        s.addImage({ data: logoB64, x: 8.6, y: 0.12, w: 1.13, h: 0.38 });
      }
      const title = slide.lines[0] || "";
      const rest = slide.lines.slice(1);
      s.addText(title, {
        x: 0.8,
        y: 1.5,
        w: 8.4,
        h: 1.5,
        fontSize: 36,
        fontFace: CONFIG.font,
        bold: true,
        color: CONFIG.colors.black,
      });
      if (rest.length > 0) {
        s.addText(rest.join("\n"), {
          x: 0.8,
          y: 3.2,
          w: 8.4,
          h: 1.5,
          fontSize: 16,
          fontFace: CONFIG.font,
          color: CONFIG.colors.gray,
        });
      }
      s.addText(CONFIG.tagline, {
        x: 0.4,
        y: 5.2,
        w: 6,
        h: 0.35,
        fontSize: 8,
        fontFace: CONFIG.font,
        color: CONFIG.colors.gray,
      });
    } else {
      // Content slide
      if (logoB64) {
        s.addImage({ data: logoB64, x: 8.6, y: 0.12, w: 1.13, h: 0.38 });
      }

      const title = slide.lines[0] || "";
      s.addText(title, {
        x: 0.5,
        y: 0.55,
        w: 8,
        h: 0.65,
        fontSize: 24,
        fontFace: CONFIG.font,
        bold: true,
        color: CONFIG.colors.black,
        margin: 0,
      });

      const bodyLines = slide.lines.slice(1).filter((l) => l.trim());
      if (bodyLines.length > 0) {
        const textArr = bodyLines.map((line, i) => {
          const isBullet =
            /^[\u2022\-\*]\s*/.test(line) || /^\d+[\.\)]\s*/.test(line);
          const cleanLine = line
            .replace(/^[\u2022\-\*]\s*/, "")
            .replace(/^\d+[\.\)]\s*/, "");
          return {
            text:
              (isBullet ? "\u2022 " : "") +
              cleanLine +
              (i < bodyLines.length - 1 ? "\n" : ""),
            options: {
              fontSize: 12,
              fontFace: CONFIG.font,
              color: CONFIG.colors.black,
              bold: false,
            },
          };
        });

        s.addText(textArr, {
          x: 0.5,
          y: 1.4,
          w: 9,
          h: 3.6,
          valign: "top",
        });
      }

      s.addText(CONFIG.tagline, {
        x: 0.4,
        y: 5.2,
        w: 6,
        h: 0.35,
        fontSize: 8,
        fontFace: CONFIG.font,
        color: CONFIG.colors.gray,
      });
      s.slideNumber = {
        x: 9.3,
        y: 5.2,
        fontSize: 8,
        fontFace: CONFIG.font,
        color: CONFIG.colors.gray,
      };
    }
  }

  await pres.writeFile({ fileName: outputPath });
}

// ============================================================================
// DOCX FORMATTER
// ============================================================================

async function formatDocx(inputPath, outputPath, logoData) {
  const {
    Document,
    Packer,
    Paragraph,
    TextRun,
    Table,
    TableRow,
    TableCell,
    ImageRun,
    Header,
    Footer,
    AlignmentType,
    LevelFormat,
    HeadingLevel,
    BorderStyle,
    WidthType,
    VerticalAlign,
    PageNumber,
    TabStopType,
  } = require("docx");

  const sections = await extractDocxContent(inputPath);
  if (sections.length === 0) {
    throw new Error("Kunde inte hitta något innehåll i dokumentet.");
  }

  const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  const noBorders = {
    top: noBorder,
    bottom: noBorder,
    left: noBorder,
    right: noBorder,
  };
  const thinBorder = {
    style: BorderStyle.SINGLE,
    size: 4,
    space: 0,
    color: "000000",
  };

  // ── Header ──
  const headerCells = [
    new TableCell({
      borders: { ...noBorders, bottom: thinBorder },
      width: { size: 4467, type: WidthType.DXA },
      verticalAlign: VerticalAlign.CENTER,
      margins: { top: 0, bottom: 80, left: 0, right: 0 },
      children: [
        new Paragraph({
          children: [
            new TextRun({ text: CONFIG.org, font: CONFIG.font, size: 22 }),
          ],
          spacing: { after: 0 },
        }),
      ],
    }),
  ];

  if (logoData) {
    headerCells.push(
      new TableCell({
        borders: { ...noBorders, bottom: thinBorder },
        width: { size: 3469, type: WidthType.DXA },
        margins: { top: 0, bottom: 80, left: 0, right: 0 },
        children: [
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [
              new ImageRun({
                data: logoData,
                transformation: { width: 113, height: 38 },
                type: "png",
              }),
            ],
            spacing: { after: 0 },
          }),
        ],
      })
    );
  } else {
    headerCells.push(
      new TableCell({
        borders: { ...noBorders, bottom: thinBorder },
        width: { size: 3469, type: WidthType.DXA },
        margins: { top: 0, bottom: 80, left: 0, right: 0 },
        children: [
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [
              new TextRun({
                text: "Göteborgs Stad",
                font: CONFIG.font,
                size: 22,
              }),
            ],
            spacing: { after: 0 },
          }),
        ],
      })
    );
  }

  const pageHeader = new Header({
    children: [
      new Table({
        width: { size: 7936, type: WidthType.DXA },
        columnWidths: [4467, 3469],
        rows: [new TableRow({ children: headerCells })],
      }),
    ],
  });

  // ── Footer ──
  const pageFooter = new Footer({
    children: [
      new Paragraph({
        children: [
          new TextRun({
            text: "Göteborgs Stad " + CONFIG.org,
            font: CONFIG.font,
            size: 18,
          }),
          new TextRun({ text: "\t" }),
          new TextRun({
            children: [PageNumber.CURRENT],
            font: CONFIG.font,
            size: 18,
          }),
          new TextRun({ text: " (", font: CONFIG.font, size: 18 }),
          new TextRun({
            children: [PageNumber.TOTAL_PAGES],
            font: CONFIG.font,
            size: 18,
          }),
          new TextRun({ text: ")", font: CONFIG.font, size: 18 }),
        ],
        border: {
          top: {
            style: BorderStyle.SINGLE,
            size: 4,
            color: "4D4D4D",
            space: 4,
          },
        },
        tabStops: [{ type: TabStopType.RIGHT, position: 7936 }],
        spacing: { after: 0 },
      }),
    ],
  });

  const firstPageFooter = new Footer({
    children: [
      new Paragraph({
        children: [
          new TextRun({
            text: "Göteborgs Stad " + CONFIG.org,
            font: CONFIG.font,
            size: 18,
          }),
        ],
        border: {
          top: {
            style: BorderStyle.SINGLE,
            size: 4,
            color: "4D4D4D",
            space: 4,
          },
        },
        spacing: { after: 0 },
      }),
    ],
  });

  // ── Convert sections to paragraphs ──
  const children = [];

  function parseInlineFormatting(text) {
    const runs = [];
    const regex =
      /(\*\*\*(.+?)\*\*\*|\*\*(.+?)\*\*|\*(.+?)\*|([^*]+))/g;
    let match;
    while ((match = regex.exec(text)) !== null) {
      if (match[2]) {
        runs.push(
          new TextRun({
            text: match[2],
            bold: true,
            italics: true,
            font: "Times New Roman",
            size: 22,
          })
        );
      } else if (match[3]) {
        runs.push(
          new TextRun({
            text: match[3],
            bold: true,
            font: "Times New Roman",
            size: 22,
          })
        );
      } else if (match[4]) {
        runs.push(
          new TextRun({
            text: match[4],
            italics: true,
            font: "Times New Roman",
            size: 22,
          })
        );
      } else if (match[5]) {
        runs.push(
          new TextRun({ text: match[5], font: "Times New Roman", size: 22 })
        );
      }
    }
    if (runs.length === 0) {
      runs.push(
        new TextRun({ text: text || "", font: "Times New Roman", size: 22 })
      );
    }
    return runs;
  }

  for (const sec of sections) {
    switch (sec.type) {
      case "h1":
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            children: [new TextRun({ text: sec.text })],
          })
        );
        break;
      case "h2":
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_2,
            children: [new TextRun({ text: sec.text })],
          })
        );
        break;
      case "h3":
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_3,
            children: [new TextRun({ text: sec.text })],
          })
        );
        break;
      case "h4":
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_4,
            children: [new TextRun({ text: sec.text })],
          })
        );
        break;
      case "bullet":
        children.push(
          new Paragraph({
            numbering: { reference: "bullets", level: 0 },
            children: parseInlineFormatting(sec.text),
            spacing: { after: 80 },
          })
        );
        break;
      case "numbered":
        children.push(
          new Paragraph({
            numbering: { reference: "numbers", level: 0 },
            children: parseInlineFormatting(sec.text),
            spacing: { after: 80 },
          })
        );
        break;
      case "body":
      default:
        if (sec.text.trim()) {
          children.push(
            new Paragraph({
              children: parseInlineFormatting(sec.text),
              spacing: { after: 160 },
            })
          );
        } else {
          children.push(
            new Paragraph({ children: [], spacing: { after: 0 } })
          );
        }
        break;
    }
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: "Times New Roman", size: 22 },
          paragraph: { spacing: { after: 160, line: 276 } },
        },
      },
      paragraphStyles: [
        {
          id: "Heading1",
          name: "Heading 1",
          basedOn: "Normal",
          next: "Normal",
          quickFormat: true,
          run: {
            font: CONFIG.font,
            size: 50,
            bold: true,
            color: "0D0D0D",
          },
          paragraph: {
            keepNext: true,
            keepLines: true,
            spacing: { before: 500, line: 240 },
            outlineLevel: 0,
          },
        },
        {
          id: "Heading2",
          name: "Heading 2",
          basedOn: "Normal",
          next: "Normal",
          quickFormat: true,
          run: {
            font: CONFIG.font,
            size: 34,
            bold: true,
            color: "0D0D0D",
          },
          paragraph: {
            keepNext: true,
            keepLines: true,
            spacing: { before: 480, after: 120, line: 240 },
            outlineLevel: 1,
          },
        },
        {
          id: "Heading3",
          name: "Heading 3",
          basedOn: "Normal",
          next: "Normal",
          quickFormat: true,
          run: {
            font: CONFIG.font,
            size: 26,
            bold: true,
            color: "0D0D0D",
          },
          paragraph: {
            keepNext: true,
            keepLines: true,
            spacing: { before: 400, after: 120 },
            outlineLevel: 2,
          },
        },
        {
          id: "Heading4",
          name: "Heading 4",
          basedOn: "Normal",
          next: "Normal",
          quickFormat: true,
          run: { font: CONFIG.font, italics: true, color: "0D0D0D" },
          paragraph: {
            keepNext: true,
            keepLines: true,
            spacing: { before: 360, after: 120 },
            outlineLevel: 3,
          },
        },
      ],
    },
    numbering: {
      config: [
        {
          reference: "bullets",
          levels: [
            {
              level: 0,
              format: LevelFormat.BULLET,
              text: "\u2022",
              alignment: AlignmentType.LEFT,
              style: {
                paragraph: { indent: { left: 720, hanging: 360 } },
              },
            },
          ],
        },
        {
          reference: "numbers",
          levels: [
            {
              level: 0,
              format: LevelFormat.DECIMAL,
              text: "%1.",
              alignment: AlignmentType.LEFT,
              style: {
                paragraph: { indent: { left: 720, hanging: 360 } },
              },
            },
          ],
        },
      ],
    },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: CONFIG.docx.pageWidth,
              height: CONFIG.docx.pageHeight,
            },
            margin: {
              top: CONFIG.docx.marginTop,
              bottom: CONFIG.docx.marginBottom,
              left: CONFIG.docx.marginLeft,
              right: CONFIG.docx.marginRight,
              header: 737,
              footer: 284,
            },
          },
          titlePage: true,
        },
        headers: { first: pageHeader, default: pageHeader },
        footers: { first: firstPageFooter, default: pageFooter },
        children,
      },
    ],
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outputPath, buffer);
}

// ============================================================================
// EXPORTS
// ============================================================================

module.exports = { formatPptx, formatDocx };
