#!/usr/bin/env node
// Builds a styled PowerPoint deck from a JSON content file.
// Usage: node build.js [path/to/deck.json]

const fs = require('fs');
const path = require('path');
const PptxGenJS = require('pptxgenjs');
const themes = require('./themes');

const SLIDE_W = 13.333; // LAYOUT_WIDE, in inches
const MARGIN = 0.6;
const CONTENT_W = SLIDE_W - MARGIN * 2;
const RECT = 'rect';

// Fields each slide type must have.
const REQUIRED = {
  title: ['title'],
  section: ['title'],
  bullets: ['title', 'items'],
  twoColumn: ['title', 'left', 'right'],
  table: ['title', 'columns', 'rows'],
  keyPoint: ['text'],
  closing: []
};

function loadDeck(file) {
  const deck = JSON.parse(fs.readFileSync(file, 'utf8'));
  if (!deck.title) throw new Error('The deck needs a "title".');
  if (!Array.isArray(deck.slides) || deck.slides.length === 0) {
    throw new Error('The deck needs a non-empty "slides" list.');
  }
  if (deck.theme && !themes[deck.theme]) {
    throw new Error(`Unknown theme "${deck.theme}". Available themes: ${Object.keys(themes).join(', ')}.`);
  }
  deck.slides.forEach((s, i) => {
    if (!REQUIRED[s.type]) {
      throw new Error(`Slide ${i + 1}: unknown type "${s.type}". Use one of: ${Object.keys(REQUIRED).join(', ')}.`);
    }
    for (const field of REQUIRED[s.type]) {
      if (s[field] === undefined) throw new Error(`Slide ${i + 1} (${s.type}) is missing "${field}".`);
    }
  });
  return deck;
}

function slugify(text) {
  return String(text).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'deck';
}

// Turns ["a", { "text": "b", "sub": ["c"] }] into pptxgenjs bullet paragraphs.
function bulletRuns(items, t, size = 22) {
  const runs = [];
  for (const item of items) {
    const text = typeof item === 'string' ? item : item.text;
    runs.push({
      text,
      options: { bullet: { indent: 18 }, fontSize: size, color: t.text, paraSpaceAfter: 12, breakLine: true }
    });
    const subs = item && Array.isArray(item.sub) ? item.sub : [];
    for (const sub of subs) {
      runs.push({
        text: sub,
        options: { bullet: { indent: 18 }, indentLevel: 1, fontSize: size - 4, color: t.muted, paraSpaceAfter: 8, breakLine: true }
      });
    }
  }
  if (runs.length) delete runs[runs.length - 1].options.breakLine;
  return runs;
}

function bar(slide, x, y, w, h, color) {
  slide.addShape(RECT, { x, y, w, h, fill: { color }, line: { color } });
}

function addHeading(slide, text, t) {
  slide.addText(text, {
    x: MARGIN, y: 0.45, w: CONTENT_W, h: 0.8,
    fontFace: t.headingFont, fontSize: 30, bold: true, color: t.primary, margin: 0
  });
  bar(slide, MARGIN, 1.28, 0.9, 0.06, t.highlight);
}

function addNote(slide, text, t, y) {
  bar(slide, MARGIN, y, CONTENT_W, 0.85, t.soft);
  bar(slide, MARGIN, y, 0.08, 0.85, t.accent);
  slide.addText(text, {
    x: MARGIN + 0.3, y, w: CONTENT_W - 0.5, h: 0.85,
    fontFace: t.bodyFont, fontSize: 16, color: t.text, valign: 'middle', margin: 0
  });
}

function defineMaster(pptx, t, deck) {
  pptx.defineSlideMaster({
    title: 'CONTENT',
    background: { color: t.background },
    objects: [
      { rect: { x: 0, y: 0, w: SLIDE_W, h: 0.1, fill: { color: t.accent } } },
      { line: { x: MARGIN, y: 6.85, w: CONTENT_W, h: 0, line: { color: 'E5E7EB', width: 0.75 } } },
      {
        text: {
          text: deck.footer || deck.title,
          options: { x: MARGIN, y: 6.95, w: 9, h: 0.35, fontFace: t.bodyFont, fontSize: 11, color: t.muted, margin: 0 }
        }
      }
    ],
    slideNumber: {
      x: SLIDE_W - MARGIN - 0.8, y: 6.95, w: 0.8, h: 0.35,
      fontFace: t.bodyFont, fontSize: 11, color: t.muted, align: 'right'
    }
  });
}

const layouts = {
  title(pptx, s, t) {
    const slide = pptx.addSlide();
    slide.background = { color: t.primary };
    bar(slide, 0, 6.9, SLIDE_W, 0.6, t.accent);
    bar(slide, MARGIN + 0.2, 2.05, 1.2, 0.08, t.highlight);
    slide.addText(s.title, {
      x: MARGIN + 0.2, y: 2.3, w: 11, h: 1.5,
      fontFace: t.headingFont, fontSize: 44, bold: true, color: t.onDark, margin: 0, valign: 'top'
    });
    if (s.subtitle) {
      slide.addText(s.subtitle, {
        x: MARGIN + 0.2, y: 3.85, w: 11, h: 0.7,
        fontFace: t.bodyFont, fontSize: 22, color: t.onDarkMuted, margin: 0
      });
    }
    const meta = [s.presenter, s.date].filter(Boolean).join('  ·  ');
    if (meta) {
      slide.addText(meta, {
        x: MARGIN + 0.2, y: 5.4, w: 11, h: 0.5,
        fontFace: t.bodyFont, fontSize: 16, color: t.onDarkMuted, margin: 0
      });
    }
    return slide;
  },

  section(pptx, s, t) {
    const slide = pptx.addSlide();
    slide.background = { color: t.primary };
    if (s.label) {
      slide.addText(s.label.toUpperCase(), {
        x: MARGIN + 0.2, y: 2.7, w: 11, h: 0.5,
        fontFace: t.bodyFont, fontSize: 16, bold: true, color: t.highlight, charSpacing: 2, margin: 0
      });
    }
    slide.addText(s.title, {
      x: MARGIN + 0.2, y: 3.2, w: 11, h: 1.2,
      fontFace: t.headingFont, fontSize: 38, bold: true, color: t.onDark, margin: 0, valign: 'top'
    });
    return slide;
  },

  bullets(pptx, s, t) {
    const slide = pptx.addSlide({ masterName: 'CONTENT' });
    addHeading(slide, s.title, t);
    slide.addText(bulletRuns(s.items, t), {
      x: MARGIN, y: 1.65, w: CONTENT_W, h: s.note ? 3.8 : 4.9,
      fontFace: t.bodyFont, valign: 'top', margin: 0
    });
    if (s.note) addNote(slide, s.note, t, 5.65);
    return slide;
  },

  twoColumn(pptx, s, t) {
    const slide = pptx.addSlide({ masterName: 'CONTENT' });
    addHeading(slide, s.title, t);
    const gap = 0.4;
    const colW = (CONTENT_W - gap) / 2;
    [s.left, s.right].forEach((col, i) => {
      const x = MARGIN + i * (colW + gap);
      bar(slide, x, 1.65, colW, 4.85, t.soft);
      slide.addText(col.heading || '', {
        x: x + 0.3, y: 1.85, w: colW - 0.6, h: 0.5,
        fontFace: t.headingFont, fontSize: 20, bold: true, color: t.accent, margin: 0
      });
      slide.addText(bulletRuns(col.items || [], t, 20), {
        x: x + 0.3, y: 2.45, w: colW - 0.6, h: 3.85,
        fontFace: t.bodyFont, valign: 'top', margin: 0
      });
    });
    return slide;
  },

  table(pptx, s, t) {
    const slide = pptx.addSlide({ masterName: 'CONTENT' });
    addHeading(slide, s.title, t);
    const header = s.columns.map((c) => ({
      text: c, options: { bold: true, color: t.onDark, fill: { color: t.primary } }
    }));
    const body = s.rows.map((row, r) => row.map((cell) => ({
      text: String(cell), options: { color: t.text, fill: { color: r % 2 ? 'FFFFFF' : t.soft } }
    })));
    const weights = s.columnWeights || s.columns.map(() => 1);
    const total = weights.reduce((a, b) => a + b, 0);
    slide.addTable([header, ...body], {
      x: MARGIN, y: 1.65, w: CONTENT_W,
      colW: weights.map((wt) => (CONTENT_W * wt) / total),
      rowH: 0.55, fontFace: t.bodyFont, fontSize: 16, valign: 'middle',
      margin: [0.08, 0.12, 0.08, 0.12],
      border: { type: 'solid', pt: 0.75, color: 'D9DEE5' }
    });
    if (s.note) addNote(slide, s.note, t, 5.65);
    return slide;
  },

  keyPoint(pptx, s, t) {
    const slide = pptx.addSlide({ masterName: 'CONTENT' });
    bar(slide, MARGIN + 0.6, 2.1, 0.12, 2.4, t.highlight);
    slide.addText(s.text, {
      x: MARGIN + 1.1, y: 2.0, w: CONTENT_W - 1.7, h: 2.6,
      fontFace: t.headingFont, fontSize: 34, bold: true, color: t.primary, valign: 'middle', margin: 0
    });
    if (s.caption) {
      slide.addText(s.caption, {
        x: MARGIN + 1.1, y: 4.75, w: CONTENT_W - 1.7, h: 0.6,
        fontFace: t.bodyFont, fontSize: 18, color: t.muted, margin: 0
      });
    }
    return slide;
  },

  closing(pptx, s, t) {
    const slide = pptx.addSlide();
    slide.background = { color: t.primary };
    bar(slide, SLIDE_W / 2 - 0.6, 2.35, 1.2, 0.08, t.highlight);
    slide.addText(s.title || 'Questions?', {
      x: MARGIN, y: 2.6, w: CONTENT_W, h: 1.2,
      fontFace: t.headingFont, fontSize: 48, bold: true, color: t.onDark, align: 'center', margin: 0
    });
    if (s.subtitle) {
      slide.addText(s.subtitle, {
        x: MARGIN, y: 3.9, w: CONTENT_W, h: 0.6,
        fontFace: t.bodyFont, fontSize: 20, color: t.onDarkMuted, align: 'center', margin: 0
      });
    }
    return slide;
  }
};

async function main() {
  const input = process.argv[2] || path.join(__dirname, 'content', 'sample-deck.json');
  const deck = loadDeck(input);
  const t = themes[deck.theme || 'navy'];

  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.title = deck.title;
  if (deck.author) pptx.author = deck.author;
  defineMaster(pptx, t, deck);

  for (const s of deck.slides) {
    const slide = layouts[s.type](pptx, s, t);
    if (s.notes) slide.addNotes(s.notes);
  }

  const outDir = path.join(__dirname, 'output');
  fs.mkdirSync(outDir, { recursive: true });
  const file = path.join(outDir, `${deck.fileName || slugify(deck.title)}.pptx`);
  await pptx.writeFile({ fileName: file });
  console.log(`Built ${deck.slides.length} slides: ${path.relative(process.cwd(), file)}`);
}

main().catch((err) => {
  console.error(`Error: ${err.message}`);
  process.exit(1);
});
