import path from "node:path";
import PptxGenJS from "pptxgenjs";

const COLORS = {
  canvas: "F7F4EF",
  surface: "FFFFFF",
  ink: "2C2C2C",
  muted: "6B7280",
  border: "D7D5CF",
  accent: "EF4444",
  accentAlt: "E97132",
  cyan: "0F9ED5",
  paleAccent: "FDE8E8",
  paleAlt: "FDEDDC",
  paleBlue: "E8F6FB",
};

const FONTS = {
  heading: "Libre Baskerville",
  body: "Inter",
};

const SLIDE = {
  width: 13.333,
  height: 7.5,
};

const SHAPES = {
  rect: "rect",
  roundRect: "roundRect",
};

function compact(text, max = 220) {
  if (text.length <= max) {
    return text;
  }
  return `${text.slice(0, max - 1).trimEnd()}…`;
}

function splitSentences(text) {
  return text
    .split(/(?<=[.!?])\s+/)
    .map((sentence) => sentence.trim())
    .filter(Boolean);
}

function blockText(block) {
  if (block.type === "paragraph") {
    return [block.text];
  }
  if (block.type === "list") {
    return block.items;
  }
  if (block.type === "table") {
    return [block.header.join(" "), ...block.rows.map((row) => row.join(" "))];
  }
  return [];
}

function getContentSummary(blocks) {
  return blocks.flatMap(blockText);
}

function collectParagraphs(blocks) {
  return blocks
    .filter((block) => block.type === "paragraph")
    .map((block) => block.text);
}

function collectLists(blocks) {
  return blocks
    .filter((block) => block.type === "list")
    .flatMap((block) => block.items);
}

function collectTables(blocks) {
  return blocks.filter((block) => block.type === "table");
}

function collectImages(blocks) {
  return blocks.filter((block) => block.type === "image");
}

function deriveBullets(blocks, limit = 4) {
  const listItems = collectLists(blocks);
  if (listItems.length > 0) {
    return listItems.slice(0, limit).map((item) => compact(item, 120));
  }

  return collectParagraphs(blocks)
    .flatMap(splitSentences)
    .slice(0, limit)
    .map((sentence) => compact(sentence, 120));
}

function deriveCards(blocks, limit = 4) {
  return deriveBullets(blocks, limit).map((item) => {
    const pieces = item.split(":");
    if (pieces.length > 1 && pieces[0].length <= 42) {
      return {
        title: pieces[0].trim(),
        body: compact(pieces.slice(1).join(":").trim(), 110),
      };
    }

    const sentence = item.replace(/\.$/, "");
    const words = sentence.split(/\s+/);
    return {
      title: compact(words.slice(0, 4).join(" "), 28),
      body: compact(sentence, 110),
    };
  });
}

function metricCandidates(text) {
  const matches = text.match(
    /\$?\d[\d,.]*(?:\.\d+)?\s?(?:%|B|M|K|bn|million|billion|\+)?/gi,
  );
  if (!matches) {
    return [];
  }
  return matches.filter((value) => !["1", "2", "3"].includes(value));
}

function deriveMetrics(blocks, limit = 4) {
  const metrics = [];
  for (const line of getContentSummary(blocks)) {
    const candidates = metricCandidates(line);
    if (candidates.length === 0) {
      continue;
    }

    const value = candidates[0];
    const label = compact(
      line.replace(value, "").replace(/\(\)/g, "").replace(/\s+/g, " ").trim(),
      56,
    );
    metrics.push({ value, label: label || "Key data point" });
  }

  const deduped = [];
  const seen = new Set();
  for (const metric of metrics) {
    const key = `${metric.value}-${metric.label}`;
    if (seen.has(key)) {
      continue;
    }
    seen.add(key);
    deduped.push(metric);
    if (deduped.length >= limit) {
      break;
    }
  }

  return deduped;
}

function sectionLabel(section, subsection) {
  const part = subsection?.meta?.index || section?.meta?.index || "";
  return part ? `SECTION ${part}` : "SECTION";
}

function displayTitle(section, subsection) {
  return subsection?.meta?.label || subsection?.title || section?.meta?.label || section?.title;
}

function addCanvas(slide) {
  slide.background = { color: COLORS.canvas };
  slide.addShape(SHAPES.rect, {
    x: 0,
    y: 0,
    w: SLIDE.width,
    h: SLIDE.height,
    line: { color: COLORS.canvas, transparency: 100 },
    fill: { color: COLORS.canvas },
  });
}

function addFooter(slide, docTitle, slideNumber) {
  slide.addText(compact(docTitle, 54), {
    x: 0.7,
    y: 7.05,
    w: 3.9,
    h: 0.16,
    fontFace: FONTS.body,
    fontSize: 7,
    color: COLORS.muted,
    margin: 0,
  });

  slide.addText(String(slideNumber), {
    x: 12.1,
    y: 6.98,
    w: 0.45,
    h: 0.2,
    fontFace: FONTS.body,
    fontSize: 8,
    bold: true,
    color: COLORS.ink,
    align: "right",
    margin: 0,
  });
}

function addSectionHeader(slide, docTitle, section, subsection, slideNumber) {
  addCanvas(slide);

  slide.addShape(SHAPES.roundRect, {
    x: 0.65,
    y: 0.38,
    w: 1.5,
    h: 0.28,
    rectRadius: 0.08,
    line: { color: COLORS.accent, transparency: 100 },
    fill: { color: COLORS.paleAccent },
  });

  slide.addText(sectionLabel(section, subsection), {
    x: 0.8,
    y: 0.44,
    w: 1.25,
    h: 0.12,
    fontFace: FONTS.body,
    fontSize: 8,
    bold: true,
    color: COLORS.accent,
    margin: 0,
  });

  slide.addText(displayTitle(section, subsection), {
    x: 0.65,
    y: 0.82,
    w: 8.8,
    h: 0.55,
    fontFace: FONTS.heading,
    fontSize: 20,
    bold: true,
    color: COLORS.ink,
    margin: 0,
    valign: "mid",
  });

  addFooter(slide, docTitle, slideNumber);
}

function addTitleSlide(pptx, document, sourcePath) {
  const slide = pptx.addSlide();
  addCanvas(slide);

  slide.addShape(SHAPES.rect, {
    x: 0.55,
    y: 0.55,
    w: 0.18,
    h: 5.9,
    line: { color: COLORS.accent, transparency: 100 },
    fill: { color: COLORS.accent },
  });

  slide.addShape(SHAPES.roundRect, {
    x: 0.95,
    y: 0.7,
    w: 2.2,
    h: 0.32,
    rectRadius: 0.08,
    line: { color: COLORS.accentAlt, transparency: 100 },
    fill: { color: COLORS.paleAlt },
  });

  slide.addText("Markdown to Presentation", {
    x: 1.15,
    y: 0.78,
    w: 1.9,
    h: 0.12,
    fontFace: FONTS.body,
    fontSize: 9,
    bold: true,
    color: COLORS.accentAlt,
    margin: 0,
  });

  slide.addText(document.title || path.basename(sourcePath), {
    x: 1.0,
    y: 1.35,
    w: 7.8,
    h: 1.55,
    fontFace: FONTS.heading,
    fontSize: 24,
    bold: true,
    color: COLORS.ink,
    margin: 0,
    valign: "mid",
  });

  if (document.subtitle) {
    slide.addText(compact(document.subtitle, 180), {
      x: 1.05,
      y: 3.15,
      w: 6.8,
      h: 0.7,
      fontFace: FONTS.body,
      fontSize: 13,
      color: COLORS.muted,
      margin: 0,
    });
  }

  slide.addShape(SHAPES.roundRect, {
    x: 8.85,
    y: 1.15,
    w: 3.75,
    h: 4.85,
    rectRadius: 0.08,
    line: { color: COLORS.border, pt: 1 },
    fill: { color: COLORS.surface },
    shadow: {
      type: "outer",
      color: "B8B3A8",
      blur: 1,
      angle: 45,
      distance: 1,
      opacity: 0.18,
    },
  });

  slide.addText("Deck Principles", {
    x: 9.15,
    y: 1.45,
    w: 2.5,
    h: 0.25,
    fontFace: FONTS.body,
    fontSize: 11,
    bold: true,
    color: COLORS.ink,
    margin: 0,
  });

  const principles = [
    "Strong visual hierarchy over document-like slides",
    "Numbers highlighted as metrics, not buried in paragraphs",
    "Tables trimmed and paired with takeaway narratives",
    "Inline charts promoted to full visual elements",
  ];

  slide.addText(
    principles.map((line) => ({ text: `• ${line}` })),
    {
      x: 9.1,
      y: 1.85,
      w: 3.0,
      h: 2.5,
      fontFace: FONTS.body,
      fontSize: 10,
      color: COLORS.ink,
      breakLine: true,
      margin: 0.04,
      paraSpaceAfterPt: 10,
    },
  );

  slide.addShape(SHAPES.rect, {
    x: 9.1,
    y: 4.8,
    w: 2.95,
    h: 0.02,
    line: { color: COLORS.border, pt: 1 },
  });

  slide.addText(path.basename(sourcePath), {
    x: 9.15,
    y: 5.0,
    w: 3.0,
    h: 0.55,
    fontFace: FONTS.body,
    fontSize: 9,
    color: COLORS.muted,
    margin: 0,
  });

  addFooter(slide, document.title || "Presentation", 1);
}

function addExecutiveSummarySlide(pptx, document, slideNumber) {
  if (!document.executiveSummary) {
    return;
  }

  const slide = pptx.addSlide();
  addSectionHeader(
    slide,
    document.title,
    { meta: { index: "00" } },
    { meta: { label: "Executive Summary" } },
    slideNumber,
  );

  const blocks = document.executiveSummary.content;
  const metrics = deriveMetrics(blocks, 5);
  const bullets = deriveBullets(blocks, 5);

  const metricWidth = 2.35;
  metrics.slice(0, 5).forEach((metric, index) => {
    const x = 0.75 + index * 2.45;
    slide.addShape(SHAPES.roundRect, {
      x,
      y: 1.55,
      w: metricWidth,
      h: 1.15,
      rectRadius: 0.08,
      line: { color: COLORS.border, pt: 1 },
      fill: { color: COLORS.surface },
    });

    slide.addText(metric.value, {
      x: x + 0.16,
      y: 1.78,
      w: metricWidth - 0.32,
      h: 0.28,
      fontFace: FONTS.body,
      fontSize: 19,
      bold: true,
      color: index % 2 === 0 ? COLORS.accent : COLORS.cyan,
      margin: 0,
      align: "center",
    });

    slide.addText(metric.label, {
      x: x + 0.14,
      y: 2.12,
      w: metricWidth - 0.28,
      h: 0.36,
      fontFace: FONTS.body,
      fontSize: 8.5,
      color: COLORS.muted,
      margin: 0,
      align: "center",
      valign: "mid",
    });
  });

  slide.addShape(SHAPES.roundRect, {
    x: 0.75,
    y: 3.05,
    w: 12.0,
    h: 3.2,
    rectRadius: 0.08,
    line: { color: COLORS.border, pt: 1 },
    fill: { color: COLORS.surface },
  });

  slide.addText("What matters most", {
    x: 1.0,
    y: 3.32,
    w: 2.5,
    h: 0.18,
    fontFace: FONTS.body,
    fontSize: 11,
    bold: true,
    color: COLORS.ink,
    margin: 0,
  });

  slide.addText(
    bullets.map((bullet) => ({ text: `• ${bullet}` })),
    {
      x: 1.0,
      y: 3.7,
      w: 6.6,
      h: 2.1,
      fontFace: FONTS.body,
      fontSize: 12,
      color: COLORS.ink,
      breakLine: true,
      margin: 0.02,
      paraSpaceAfterPt: 13,
    },
  );

  slide.addShape(SHAPES.roundRect, {
    x: 8.15,
    y: 3.55,
    w: 3.95,
    h: 2.15,
    rectRadius: 0.08,
    line: { color: COLORS.paleAccent, transparency: 100 },
    fill: { color: COLORS.paleAccent },
  });

  slide.addText("Narrative arc", {
    x: 8.45,
    y: 3.8,
    w: 2.4,
    h: 0.18,
    fontFace: FONTS.body,
    fontSize: 10,
    bold: true,
    color: COLORS.accent,
    margin: 0,
  });

  slide.addText(compact(collectParagraphs(blocks).join(" "), 280), {
    x: 8.45,
    y: 4.12,
    w: 3.3,
    h: 1.35,
    fontFace: FONTS.body,
    fontSize: 10,
    color: COLORS.ink,
    margin: 0,
    fit: "shrink",
  });
}

function addCardsSlide(pptx, document, section, subsection, slideNumber, blocks) {
  const slide = pptx.addSlide();
  addSectionHeader(slide, document.title, section, subsection, slideNumber);

  const cards = deriveCards(blocks, 4);
  const metrics = deriveMetrics(blocks, 3);
  const positions = [
    { x: 0.75, y: 1.55 },
    { x: 6.65, y: 1.55 },
    { x: 0.75, y: 4.0 },
    { x: 6.65, y: 4.0 },
  ];

  cards.forEach((card, index) => {
    const position = positions[index];
    slide.addShape(SHAPES.roundRect, {
      x: position.x,
      y: position.y,
      w: 5.9,
      h: 1.95,
      rectRadius: 0.08,
      line: { color: COLORS.border, pt: 1 },
      fill: { color: COLORS.surface },
    });

    slide.addShape(SHAPES.roundRect, {
      x: position.x + 0.22,
      y: position.y + 0.22,
      w: 0.42,
      h: 0.42,
      rectRadius: 0.08,
      line: { color: COLORS.accent, transparency: 100 },
      fill: { color: index % 2 === 0 ? COLORS.paleAccent : COLORS.paleBlue },
    });

    slide.addText(card.title, {
      x: position.x + 0.8,
      y: position.y + 0.22,
      w: 4.7,
      h: 0.28,
      fontFace: FONTS.body,
      fontSize: 12,
      bold: true,
      color: COLORS.ink,
      margin: 0,
    });

    slide.addText(card.body, {
      x: position.x + 0.8,
      y: position.y + 0.62,
      w: 4.7,
      h: 0.9,
      fontFace: FONTS.body,
      fontSize: 10,
      color: COLORS.muted,
      margin: 0,
      fit: "shrink",
    });
  });

  metrics.forEach((metric, index) => {
    slide.addShape(SHAPES.roundRect, {
      x: 9.9,
      y: 0.78 + index * 0.64,
      w: 2.45,
      h: 0.58,
      rectRadius: 0.08,
      line: { color: COLORS.border, transparency: 100 },
      fill: { color: COLORS.surface },
    });

    slide.addText(`${metric.value}  ${metric.label}`, {
      x: 10.08,
      y: 0.96 + index * 0.64,
      w: 2.1,
      h: 0.14,
      fontFace: FONTS.body,
      fontSize: 8.5,
      color: COLORS.ink,
      margin: 0,
      fit: "shrink",
    });
  });
}

function addNarrativeSlide(pptx, document, section, subsection, slideNumber, blocks) {
  const slide = pptx.addSlide();
  addSectionHeader(slide, document.title, section, subsection, slideNumber);

  const bullets = deriveBullets(blocks, 5);
  const metrics = deriveMetrics(blocks, 3);

  slide.addShape(SHAPES.roundRect, {
    x: 0.75,
    y: 1.55,
    w: 7.75,
    h: 4.95,
    rectRadius: 0.08,
    line: { color: COLORS.border, pt: 1 },
    fill: { color: COLORS.surface },
  });

  slide.addText(
    bullets.map((bullet) => ({ text: `• ${bullet}` })),
    {
      x: 1.0,
      y: 1.95,
      w: 7.15,
      h: 4.0,
      fontFace: FONTS.body,
      fontSize: 13,
      color: COLORS.ink,
      breakLine: true,
      margin: 0.02,
      paraSpaceAfterPt: 15,
      fit: "shrink",
    },
  );

  slide.addShape(SHAPES.roundRect, {
    x: 8.85,
    y: 1.55,
    w: 3.75,
    h: 4.95,
    rectRadius: 0.08,
    line: { color: COLORS.border, pt: 1 },
    fill: { color: COLORS.surface },
  });

  slide.addText("Signal", {
    x: 9.15,
    y: 1.84,
    w: 1.2,
    h: 0.18,
    fontFace: FONTS.body,
    fontSize: 10,
    bold: true,
    color: COLORS.accent,
    margin: 0,
  });

  metrics.forEach((metric, index) => {
    slide.addShape(SHAPES.roundRect, {
      x: 9.15,
      y: 2.2 + index * 1.0,
      w: 3.1,
      h: 0.78,
      rectRadius: 0.06,
      line: { color: COLORS.paleAccent, transparency: 100 },
      fill: { color: index % 2 === 0 ? COLORS.paleAccent : COLORS.paleBlue },
    });

    slide.addText(metric.value, {
      x: 9.38,
      y: 2.38 + index * 1.0,
      w: 2.6,
      h: 0.18,
      fontFace: FONTS.body,
      fontSize: 14,
      bold: true,
      color: COLORS.ink,
      margin: 0,
    });

    slide.addText(metric.label, {
      x: 9.38,
      y: 2.62 + index * 1.0,
      w: 2.55,
      h: 0.2,
      fontFace: FONTS.body,
      fontSize: 8.5,
      color: COLORS.muted,
      margin: 0,
      fit: "shrink",
    });
  });

  slide.addText("Why it matters", {
    x: 9.15,
    y: 5.0,
    w: 1.6,
    h: 0.18,
    fontFace: FONTS.body,
    fontSize: 10,
    bold: true,
    color: COLORS.accentAlt,
    margin: 0,
  });

  slide.addText(compact(collectParagraphs(blocks).join(" "), 220), {
    x: 9.15,
    y: 5.28,
    w: 3.0,
    h: 0.9,
    fontFace: FONTS.body,
    fontSize: 9.5,
    color: COLORS.ink,
    margin: 0,
    fit: "shrink",
  });
}

function addTableSlide(pptx, document, section, subsection, slideNumber, blocks) {
  const slide = pptx.addSlide();
  addSectionHeader(slide, document.title, section, subsection, slideNumber);

  const table = collectTables(blocks)[0];
  const metrics = deriveMetrics(blocks, 3);
  const bullets = deriveBullets(blocks, 3);
  const headerRow = table.header.map((cell) => ({
    text: compact(cell, 28),
    options: {
      bold: true,
      color: COLORS.surface,
      fill: COLORS.ink,
      align: "center",
      valign: "mid",
      margin: 0.04,
    },
  }));
  const bodyRows = table.rows.slice(0, 6).map((row) =>
    row.map((cell) => ({
      text: compact(cell, 34),
      options: {
        color: COLORS.ink,
        fill: COLORS.surface,
        valign: "mid",
        margin: 0.04,
      },
    })),
  );

  slide.addTable([headerRow, ...bodyRows], {
    x: 0.78,
    y: 1.62,
    w: 8.05,
    h: 4.9,
    border: { type: "solid", color: COLORS.border, pt: 1 },
    fontFace: FONTS.body,
    fontSize: 9,
    color: COLORS.ink,
    rowH: 0.42,
    margin: 0.03,
    autoFit: false,
    fill: COLORS.surface,
  });

  slide.addShape(SHAPES.roundRect, {
    x: 9.05,
    y: 1.62,
    w: 3.45,
    h: 4.9,
    rectRadius: 0.08,
    line: { color: COLORS.border, pt: 1 },
    fill: { color: COLORS.surface },
  });

  slide.addText("Key takeaways", {
    x: 9.32,
    y: 1.92,
    w: 1.8,
    h: 0.18,
    fontFace: FONTS.body,
    fontSize: 10.5,
    bold: true,
    color: COLORS.accent,
    margin: 0,
  });

  slide.addText(
    bullets.map((bullet) => ({ text: `• ${bullet}` })),
    {
      x: 9.32,
      y: 2.28,
      w: 2.82,
      h: 1.55,
      fontFace: FONTS.body,
      fontSize: 9.5,
      color: COLORS.ink,
      breakLine: true,
      margin: 0.02,
      paraSpaceAfterPt: 10,
      fit: "shrink",
    },
  );

  metrics.forEach((metric, index) => {
    slide.addShape(SHAPES.roundRect, {
      x: 9.32,
      y: 4.2 + index * 0.68,
      w: 2.76,
      h: 0.48,
      rectRadius: 0.06,
      line: { color: COLORS.paleAlt, transparency: 100 },
      fill: { color: COLORS.paleAlt },
    });

    slide.addText(`${metric.value}  ${metric.label}`, {
      x: 9.48,
      y: 4.35 + index * 0.68,
      w: 2.38,
      h: 0.12,
      fontFace: FONTS.body,
      fontSize: 8,
      color: COLORS.ink,
      margin: 0,
      fit: "shrink",
    });
  });
}

function addVisualSlide(pptx, document, section, subsection, slideNumber, blocks) {
  const slide = pptx.addSlide();
  addSectionHeader(slide, document.title, section, subsection, slideNumber);

  const image = collectImages(blocks)[0];
  const bullets = deriveBullets(blocks, 4);
  const metrics = deriveMetrics(blocks, 2);

  slide.addShape(SHAPES.roundRect, {
    x: 0.78,
    y: 1.58,
    w: 7.55,
    h: 4.98,
    rectRadius: 0.08,
    line: { color: COLORS.border, pt: 1 },
    fill: { color: COLORS.surface },
  });

  slide.addImage({
    data: image.src,
    x: 1.0,
    y: 1.84,
    w: 7.1,
    h: 4.46,
    sizing: { type: "contain", x: 1.0, y: 1.84, w: 7.1, h: 4.46 },
  });

  slide.addShape(SHAPES.roundRect, {
    x: 8.65,
    y: 1.58,
    w: 3.82,
    h: 4.98,
    rectRadius: 0.08,
    line: { color: COLORS.border, pt: 1 },
    fill: { color: COLORS.surface },
  });

  slide.addText("Visual interpretation", {
    x: 8.95,
    y: 1.9,
    w: 2.2,
    h: 0.18,
    fontFace: FONTS.body,
    fontSize: 10.5,
    bold: true,
    color: COLORS.cyan,
    margin: 0,
  });

  slide.addText(
    bullets.map((bullet) => ({ text: `• ${bullet}` })),
    {
      x: 8.95,
      y: 2.22,
      w: 2.95,
      h: 1.85,
      fontFace: FONTS.body,
      fontSize: 9.6,
      color: COLORS.ink,
      breakLine: true,
      margin: 0.02,
      paraSpaceAfterPt: 10,
      fit: "shrink",
    },
  );

  metrics.forEach((metric, index) => {
    slide.addShape(SHAPES.roundRect, {
      x: 8.95,
      y: 4.5 + index * 0.78,
      w: 2.8,
      h: 0.56,
      rectRadius: 0.06,
      line: { color: COLORS.paleBlue, transparency: 100 },
      fill: { color: COLORS.paleBlue },
    });

    slide.addText(metric.value, {
      x: 9.14,
      y: 4.66 + index * 0.78,
      w: 1.0,
      h: 0.14,
      fontFace: FONTS.body,
      fontSize: 10,
      bold: true,
      color: COLORS.ink,
      margin: 0,
    });

    slide.addText(metric.label, {
      x: 10.0,
      y: 4.64 + index * 0.78,
      w: 1.55,
      h: 0.18,
      fontFace: FONTS.body,
      fontSize: 8,
      color: COLORS.muted,
      margin: 0,
      fit: "shrink",
    });
  });
}

function addReferenceSlides(pptx, document, section, slideNumberStart) {
  const lines = getContentSummary([
    ...section.content,
    ...section.subsections.flatMap((subsection) => subsection.content),
  ]).slice(0, 14);

  if (lines.length === 0) {
    return 0;
  }

  const chunkSize = 7;
  let added = 0;
  for (let start = 0; start < lines.length; start += chunkSize) {
    const slide = pptx.addSlide();
    addSectionHeader(
      slide,
      document.title,
      section,
      { meta: { label: start === 0 ? "References Appendix" : "References Continued" } },
      slideNumberStart + added,
    );

    slide.addShape(SHAPES.roundRect, {
      x: 0.78,
      y: 1.58,
      w: 11.8,
      h: 5.02,
      rectRadius: 0.08,
      line: { color: COLORS.border, pt: 1 },
      fill: { color: COLORS.surface },
    });

    slide.addText(
      lines.slice(start, start + chunkSize).map((line) => ({ text: `• ${compact(line, 180)}` })),
      {
        x: 1.02,
        y: 1.92,
        w: 11.25,
        h: 4.3,
        fontFace: FONTS.body,
        fontSize: 10,
        color: COLORS.ink,
        breakLine: true,
        margin: 0.02,
        paraSpaceAfterPt: 12,
        fit: "shrink",
      },
    );

    added += 1;
  }

  return added;
}

function slideKindFor(blocks) {
  if (collectTables(blocks).length > 0) {
    return "table";
  }
  if (collectImages(blocks).length > 0) {
    return "visual";
  }
  if (deriveCards(blocks, 4).length >= 4) {
    return "cards";
  }
  return "narrative";
}

export async function buildPresentation(document, options) {
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: "CODE_EZ_WIDE", width: SLIDE.width, height: SLIDE.height });
  pptx.layout = "CODE_EZ_WIDE";
  pptx.author = "OpenAI Codex";
  pptx.company = "OpenAI";
  pptx.subject = document.title;
  pptx.title = document.title;
  pptx.lang = "en-US";
  pptx.theme = {
    headFontFace: FONTS.heading,
    bodyFontFace: FONTS.body,
    lang: "en-US",
  };

  let slideNumber = 1;
  addTitleSlide(pptx, document, options.sourcePath);
  slideNumber += 1;

  if (document.executiveSummary) {
    addExecutiveSummarySlide(pptx, document, slideNumber);
    slideNumber += 1;
  }

  for (const section of document.sections) {
    if (/references|source/i.test(section.title)) {
      slideNumber += addReferenceSlides(pptx, document, section, slideNumber);
      continue;
    }

    const items =
      section.subsections.length > 0
        ? section.subsections.map((subsection) => ({
            section,
            subsection,
            blocks: subsection.content,
          }))
        : [{ section, subsection: null, blocks: section.content }];

    for (const item of items) {
      if (item.blocks.length === 0) {
        continue;
      }

      const kind = slideKindFor(item.blocks);
      if (kind === "table") {
        addTableSlide(pptx, document, item.section, item.subsection, slideNumber, item.blocks);
      } else if (kind === "visual") {
        addVisualSlide(pptx, document, item.section, item.subsection, slideNumber, item.blocks);
      } else if (kind === "cards") {
        addCardsSlide(pptx, document, item.section, item.subsection, slideNumber, item.blocks);
      } else {
        addNarrativeSlide(pptx, document, item.section, item.subsection, slideNumber, item.blocks);
      }
      slideNumber += 1;
    }
  }

  await pptx.writeFile({ fileName: options.outputPath });

  return {
    slideCount: slideNumber - 1,
  };
}
