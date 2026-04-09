import test from "node:test";
import assert from "node:assert/strict";
import { parseMarkdownDocument } from "../src/lib/parseMarkdown.js";

test("parseMarkdownDocument extracts title subtitle sections and structured blocks", () => {
  const markdown = `
# Sample Report

### A short subtitle

## Table of Contents

- ignore this

## Executive Summary

The market grew 25% year over year.

## 1. Analysis

### 1.1. Drivers

- Growth: Strong demand
- Margin: Better mix

| Year | Revenue |
| ---- | ------- |
| 2024 | $10M |

![Chart](data:image/png;base64,abc123)
`;

  const document = parseMarkdownDocument(markdown);

  assert.equal(document.title, "Sample Report");
  assert.equal(document.subtitle, "A short subtitle");
  assert.ok(document.executiveSummary);
  assert.equal(document.sections.length, 1);
  assert.equal(document.sections[0].meta.index, "1");
  assert.equal(document.sections[0].subsections.length, 1);

  const subsection = document.sections[0].subsections[0];
  assert.equal(subsection.meta.index, "1.1");
  assert.equal(subsection.content.some((block) => block.type === "list"), true);
  assert.equal(subsection.content.some((block) => block.type === "table"), true);
  assert.equal(subsection.content.some((block) => block.type === "image"), true);
});
