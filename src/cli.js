import path from "node:path";
import { mkdir, readFile } from "node:fs/promises";
import { parseMarkdownDocument } from "./lib/parseMarkdown.js";
import { buildPresentation } from "./lib/buildDeck.js";

function parseArgs(argv) {
  const args = {
    input: "",
    output: "",
  };

  for (let index = 0; index < argv.length; index += 1) {
    const value = argv[index];
    if (!args.input && !value.startsWith("--")) {
      args.input = value;
      continue;
    }

    if (value === "--output" || value === "-o") {
      args.output = argv[index + 1] ?? "";
      index += 1;
    }
  }

  return args;
}

function usage() {
  console.log("Usage: node src/cli.js <input.md> [--output <output.pptx>]");
}

async function main() {
  const { input, output } = parseArgs(process.argv.slice(2));
  if (!input) {
    usage();
    process.exitCode = 1;
    return;
  }

  const inputPath = path.resolve(input);
  const outputPath = output
    ? path.resolve(output)
    : path.join(
        path.dirname(inputPath),
        `${path.basename(inputPath, path.extname(inputPath))}.pptx`,
      );

  const markdown = await readFile(inputPath, "utf8");
  const document = parseMarkdownDocument(markdown, { sourcePath: inputPath });

  await mkdir(path.dirname(outputPath), { recursive: true });

  const result = await buildPresentation(document, {
    outputPath,
    sourcePath: inputPath,
  });

  console.log(`Generated ${result.slideCount} slides: ${outputPath}`);
}

main().catch((error) => {
  console.error(error instanceof Error ? error.message : String(error));
  process.exitCode = 1;
});
