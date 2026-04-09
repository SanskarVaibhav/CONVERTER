function stripMarkdownLinks(text) {
  return text.replace(/\[([^\]]+)\]\(([^)]+)\)/g, "$1");
}

function stripFormatting(text) {
  return text
    .replace(/[*_`~>#]/g, "")
    .replace(/!\[[^\]]*]\(([^)]+)\)/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function cleanText(text) {
  return stripFormatting(stripMarkdownLinks(text));
}

function parseHeading(line) {
  const match = /^(#{1,6})\s+(.*)$/.exec(line.trim());
  if (!match) {
    return null;
  }

  return {
    level: match[1].length,
    text: cleanText(match[2]),
  };
}

function isTableLine(line) {
  const trimmed = line.trim();
  return trimmed.startsWith("|") && trimmed.endsWith("|");
}

function isSeparatorLine(line) {
  return /^\|?[\s:-|]+\|?$/.test(line.trim());
}

function isListLine(line) {
  return /^(\s*[-*+]\s+|\s*\d+\.\s+)/.test(line);
}

function isImageLine(line) {
  return /^!\[[^\]]*]\((.+)\)\s*$/.test(line.trim());
}

function parseImage(line) {
  const match = /^!\[([^\]]*)]\((.+)\)\s*$/.exec(line.trim());
  if (!match) {
    return null;
  }

  return {
    type: "image",
    alt: cleanText(match[1]),
    src: match[2].trim(),
  };
}

function parseList(lines) {
  return {
    type: "list",
    ordered: /^\s*\d+\.\s+/.test(lines[0] ?? ""),
    items: lines
      .map((line) => line.replace(/^(\s*[-*+]\s+|\s*\d+\.\s+)/, ""))
      .map(cleanText)
      .filter(Boolean),
  };
}

function parseTable(lines) {
  const rows = lines.map((line) =>
    line
      .trim()
      .replace(/^\|/, "")
      .replace(/\|$/, "")
      .split("|")
      .map((cell) => cleanText(cell)),
  );

  const [header, , ...body] = rows;

  return {
    type: "table",
    header,
    rows: body.filter((row) => row.some(Boolean)),
  };
}

function createSection(title, level) {
  return {
    title,
    level,
    content: [],
    subsections: [],
  };
}

function targetFor(section, subsection, document) {
  if (subsection) {
    return subsection.content;
  }
  if (section) {
    return section.content;
  }
  return document.frontMatter;
}

function pushParagraph(target, buffer) {
  const text = cleanText(buffer.join(" "));
  if (!text) {
    return;
  }

  target.push({
    type: "paragraph",
    text,
  });
}

function splitNumberedTitle(title) {
  const match = /^(\d+(?:\.\d+)*)\.?\s+(.*)$/.exec(title);
  if (!match) {
    return { index: "", label: title };
  }

  return {
    index: match[1],
    label: match[2],
  };
}

function normalizeSections(document) {
  const normalizedSections = [];
  for (const section of document.sections) {
    if (/^table of contents$/i.test(section.title)) {
      continue;
    }

    if (/^executive summary$/i.test(section.title) && section.content.length > 0) {
      document.executiveSummary = section;
      continue;
    }

    if (section.content.length > 0 && section.subsections.length > 0) {
      section.subsections[0].content = [
        ...section.content,
        ...section.subsections[0].content,
      ];
      section.content = [];
    }

    normalizedSections.push({
      ...section,
      meta: splitNumberedTitle(section.title),
      subsections: section.subsections.map((subsection) => ({
        ...subsection,
        meta: splitNumberedTitle(subsection.title),
      })),
    });
  }

  document.sections = normalizedSections;
}

export function parseMarkdownDocument(markdown, options = {}) {
  const lines = markdown.replace(/\r\n/g, "\n").split("\n");
  const document = {
    title: "",
    subtitle: "",
    sourcePath: options.sourcePath ?? "",
    frontMatter: [],
    sections: [],
    executiveSummary: null,
  };

  let currentSection = null;
  let currentSubsection = null;
  let paragraphBuffer = [];

  const flushParagraph = () => {
    const destination = targetFor(currentSection, currentSubsection, document);
    pushParagraph(destination, paragraphBuffer);
    paragraphBuffer = [];
  };

  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index];
    const trimmed = line.trim();
    const heading = parseHeading(line);

    if (heading) {
      flushParagraph();

      if (heading.level === 1) {
        document.title = heading.text;
        continue;
      }

      if (heading.level === 3 && !document.subtitle && document.sections.length === 0) {
        document.subtitle = heading.text;
        continue;
      }

      if (heading.level === 2) {
        currentSection = createSection(heading.text, heading.level);
        document.sections.push(currentSection);
        currentSubsection = null;
        continue;
      }

      if (heading.level === 3) {
        if (!currentSection) {
          document.frontMatter.push({
            type: "paragraph",
            text: heading.text,
          });
          continue;
        }

        currentSubsection = createSection(heading.text, heading.level);
        currentSection.subsections.push(currentSubsection);
      }

      continue;
    }

    if (!trimmed) {
      flushParagraph();
      continue;
    }

    if (isImageLine(line)) {
      flushParagraph();
      targetFor(currentSection, currentSubsection, document).push(parseImage(line));
      continue;
    }

    if (isTableLine(line)) {
      flushParagraph();
      const tableLines = [line];
      index += 1;
      while (index < lines.length && isTableLine(lines[index])) {
        tableLines.push(lines[index]);
        index += 1;
      }
      index -= 1;
      targetFor(currentSection, currentSubsection, document).push(parseTable(tableLines));
      continue;
    }

    if (isListLine(line)) {
      flushParagraph();
      const listLines = [line];
      index += 1;
      while (index < lines.length && isListLine(lines[index])) {
        listLines.push(lines[index]);
        index += 1;
      }
      index -= 1;
      targetFor(currentSection, currentSubsection, document).push(parseList(listLines));
      continue;
    }

    paragraphBuffer.push(trimmed);
  }

  flushParagraph();
  normalizeSections(document);

  return document;
}
