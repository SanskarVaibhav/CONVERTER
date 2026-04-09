# Markdown to PPTX Generator

CLI to convert long-form markdown reports into structured `.pptx` decks with:

- title and subtitle extraction
- executive summary slide with metric cards
- subsection-driven narrative, card, table, and visual slides
- support for markdown tables
- support for inline `data:image/...;base64,...` charts
- a presentation theme derived from the provided Code EZ slide master palette and fonts

## Usage

1. Install dependencies:

```powershell
npm install
```

2. Generate a deck:

```powershell
node src/cli.js "C:\path\to\report.md" --output "C:\path\to\report.pptx"
```

If `--output` is omitted, the generator writes a `.pptx` next to the input markdown file.

## Notes

- The generator skips markdown table-of-contents sections automatically.
- References sections are condensed into appendix slides instead of rendering every source line as a full-content slide.
- The theme uses the slide-master palette discovered in the provided template:
  - accent red `#EF4444`
  - accent orange `#E97132`
  - dark text `#2C2C2C`
  - fonts `Libre Baskerville` and `Inter`
- This implementation recreates the design system in code. It does not directly inherit PowerPoint master layouts from the original template file.

## Development

Run parser tests:

```powershell
npm test
```
