const PptxGenJS = require("pptxgenjs");

// Create presentation
const prs = new PptxGenJS();
prs.defineLayout({ name: "16x9", width: 10, height: 5.625 });
prs.addSlide("16x9");

const slide = prs.slides[0];

// Colors
const BLACK = "111111";
const NIKE_RED = "E5001B";
const LIGHT_GREY = "F7F7F7";
const WHITE = "FFFFFF";
const DARK_GREY = "333333";
const MID_GREY = "666666";
const LIGHT_DIVIDER = "CCCCCC";

// ============ LEFT PANEL (45%) ============
const leftX = 0;
const leftWidth = 4.5; // 45% of 10"

// Black background rectangle
slide.addShape(prs.ShapeType.rect, {
  x: leftX,
  y: 0,
  w: leftWidth,
  h: 5.625,
  fill: { color: BLACK },
  line: { type: "none" }
});

// Small red spaced label at top
slide.addText("COMPANY OVERVIEW", {
  x: leftX + 0.3,
  y: 0.3,
  w: leftWidth - 0.6,
  h: 0.3,
  fontSize: 9,
  bold: true,
  color: NIKE_RED,
  fontFace: "Arial",
  align: "left",
  valign: "top",
  charSpacing: 2
});

// Large bold white serif hook text
slide.addText("The world's largest sports brand.", {
  x: leftX + 0.3,
  y: 0.75,
  w: leftWidth - 0.6,
  h: 1.2,
  fontSize: 28,
  bold: true,
  color: WHITE,
  fontFace: "Cambria",
  align: "left",
  valign: "top"
});

// Red italic subline
slide.addText("At a moment that demands a sharper digital strategy.", {
  x: leftX + 0.3,
  y: 1.95,
  w: leftWidth - 0.6,
  h: 0.5,
  fontSize: 11,
  italic: true,
  color: NIKE_RED,
  fontFace: "Arial",
  align: "left",
  valign: "top"
});

// Thin grey divider line
slide.addShape(prs.ShapeType.line, {
  x: leftX + 0.3,
  y: 2.55,
  w: leftWidth - 0.6,
  h: 0,
  line: { color: LIGHT_DIVIDER, width: 1 }
});

// Three key stats
const statsY = 2.8;
const statHeight = 0.9;

// Stat 1: USD 46.3B
slide.addText("USD 46.3B", {
  x: leftX + 0.3,
  y: statsY,
  w: leftWidth - 0.6,
  h: 0.4,
  fontSize: 14,
  bold: true,
  color: WHITE,
  fontFace: "Cambria",
  align: "left"
});

slide.addText("FY2025 Revenue", {
  x: leftX + 0.3,
  y: statsY + 0.35,
  w: leftWidth - 0.6,
  h: 0.3,
  fontSize: 8,
  color: MID_GREY,
  fontFace: "Arial",
  align: "left"
});

// Stat 2: 190+
slide.addText("190+", {
  x: leftX + 0.3,
  y: statsY + statHeight,
  w: leftWidth - 0.6,
  h: 0.4,
  fontSize: 14,
  bold: true,
  color: WHITE,
  fontFace: "Cambria",
  align: "left"
});

slide.addText("Countries", {
  x: leftX + 0.3,
  y: statsY + statHeight + 0.35,
  w: leftWidth - 0.6,
  h: 0.3,
  fontSize: 8,
  color: MID_GREY,
  fontFace: "Arial",
  align: "left"
});

// Stat 3: 1964
slide.addText("1964", {
  x: leftX + 0.3,
  y: statsY + statHeight * 2,
  w: leftWidth - 0.6,
  h: 0.4,
  fontSize: 14,
  bold: true,
  color: WHITE,
  fontFace: "Cambria",
  align: "left"
});

slide.addText("Founded", {
  x: leftX + 0.3,
  y: statsY + statHeight * 2 + 0.35,
  w: leftWidth - 0.6,
  h: 0.3,
  fontSize: 8,
  color: MID_GREY,
  fontFace: "Arial",
  align: "left"
});

// ============ RIGHT PANEL (55%) ============
const rightX = 4.5;
const rightWidth = 5.5; // 55% of 10"

// Light grey background
slide.addShape(prs.ShapeType.rect, {
  x: rightX,
  y: 0,
  w: rightWidth,
  h: 5.625,
  fill: { color: LIGHT_GREY },
  line: { type: "none" }
});

// Thin Nike red accent line across the top
slide.addShape(prs.ShapeType.line, {
  x: rightX,
  y: 0.15,
  w: rightWidth,
  h: 0,
  line: { color: NIKE_RED, width: 2 }
});

// Italic grey intro line at top
slide.addText("Strategic initiatives driving digital transformation", {
  x: rightX + 0.3,
  y: 0.3,
  w: rightWidth - 0.6,
  h: 0.3,
  fontSize: 10,
  italic: true,
  color: MID_GREY,
  fontFace: "Arial",
  align: "left"
});

// Card data
const cards = [
  { label: "WHO", title: "Customer", subtitle: "Understanding our audience" },
  { label: "SCALE", title: "Growth", subtitle: "Expanding global reach" },
  { label: "DIGITAL", title: "Innovation", subtitle: "Technology-first approach" },
  { label: "NOW", title: "Urgency", subtitle: "Act with immediate impact" }
];

const cardStartY = 0.85;
const cardHeight = 1.05;
const cardSpacing = 0.05;

cards.forEach((card, index) => {
  const cardY = cardStartY + index * (cardHeight + cardSpacing);

  // White rounded rectangle card with shadow
  slide.addShape(prs.ShapeType.roundRect, {
    x: rightX + 0.25,
    y: cardY,
    w: rightWidth - 0.5,
    h: cardHeight,
    fill: { color: WHITE },
    line: { color: LIGHT_DIVIDER, width: 0.5 },
    shadow: {
      type: "outer",
      blur: 4,
      offset: 2,
      angle: 45,
      color: "000000",
      opacity: 0.15
    }
  });

  // Small filled red pill with white label
  slide.addShape(prs.ShapeType.ellipseRect, {
    x: rightX + 0.4,
    y: cardY + 0.15,
    w: 0.5,
    h: 0.25,
    fill: { color: NIKE_RED },
    line: { type: "none" }
  });

  slide.addText(card.label, {
    x: rightX + 0.4,
    y: cardY + 0.15,
    w: 0.5,
    h: 0.25,
    fontSize: 7,
    bold: true,
    color: WHITE,
    fontFace: "Arial",
    align: "center",
    valign: "middle"
  });

  // Bold dark title next to the pill
  slide.addText(card.title, {
    x: rightX + 1.0,
    y: cardY + 0.15,
    w: rightWidth - 1.65,
    h: 0.25,
    fontSize: 12,
    bold: true,
    color: DARK_GREY,
    fontFace: "Cambria",
    align: "left",
    valign: "middle"
  });

  // Smaller grey subtext below
  slide.addText(card.subtitle, {
    x: rightX + 0.4,
    y: cardY + 0.5,
    w: rightWidth - 0.8,
    h: 0.4,
    fontSize: 9,
    color: MID_GREY,
    fontFace: "Arial",
    align: "left",
    valign: "top"
  });
});

// Save presentation
prs.save({ fileName: "Nike_Overview_Slide.pptx" });

console.log("✅ PowerPoint presentation created: Nike_Overview_Slide.pptx");
