# slide-deck-builder

Generates styled PowerPoint (.pptx) decks from a simple JSON file, so a full slide series can be rebuilt in seconds after any edit.

![Four slides from the sample deck](docs/preview.png)

## Features

- Seven slide layouts: title, section, bullets, two columns, table, key point and closing
- Two colour themes (navy and slate) with consistent fonts, footer and slide numbers
- Speaker notes written in the same content file
- Clear error messages when a slide is missing a field or uses an unknown layout

## Built with

Node.js and [pptxgenjs](https://gitbrent.github.io/PptxGenJS/)

## How to run

```
npm install
npm run build
```

The deck is saved in the `output` folder. A finished example is in [`examples/medication-safety-essentials.pptx`](examples/medication-safety-essentials.pptx).

To build your own deck, copy `content/sample-deck.json`, edit the text, then run:

```
node build.js content/your-deck.json
```

## Content format

```json
{
  "title": "Deck title",
  "theme": "navy",
  "slides": [
    { "type": "title", "title": "Deck title", "subtitle": "Subtitle" },
    { "type": "bullets", "title": "Objectives", "items": ["First point", { "text": "Second point", "sub": ["Detail"] }] },
    { "type": "table", "title": "Summary", "columns": ["A", "B"], "rows": [["1", "2"]] }
  ]
}
```

| Layout | Required fields | Optional fields |
|---|---|---|
| `title` | `title` | `subtitle`, `presenter`, `date` |
| `section` | `title` | `label` |
| `bullets` | `title`, `items` | `note` |
| `twoColumn` | `title`, `left`, `right` (each with `heading` and `items`) | |
| `table` | `title`, `columns`, `rows` | `columnWeights`, `note` |
| `keyPoint` | `text` | `caption` |
| `closing` | | `title`, `subtitle` |

Any slide can also carry `notes` for the speaker.
