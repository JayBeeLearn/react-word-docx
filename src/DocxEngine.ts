/**
 * DocxEngine.ts
 * ─────────────────────────────────────────────────────────────────────────────
 * Converts a simple JSON "Block Schema" array into a fully-featured native
 * .docx file and triggers a browser download — no server required.
 *
 * Dependencies: docx ^9.x
 * Browser:      Yes  (uses URL.createObjectURL)
 * Node / SSR:   blocksToBlob() works; downloadDocx() requires a browser DOM.
 * ─────────────────────────────────────────────────────────────────────────────
 */

import {
  AlignmentType,
  convertInchesToTwip,
  Document,
  Header,
  HeadingLevel,
  HorizontalPositionAlign,
  HorizontalPositionRelativeFrom,
  ImageRun,
  LevelFormat,
  Packer,
  PageBreak,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  Tab,
  TextRun,
  UnderlineType,
  VerticalPositionAlign,
  VerticalPositionRelativeFrom,
  WidthType,
} from "docx";

// ─── Public Types ─────────────────────────────────────────────────────────────

/** All recognised block element types. */
export type BlockType =
  | "p"          // Paragraph (default)
  | "h1"         // Heading level 1
  | "h2"         // Heading level 2
  | "h3"         // Heading level 3
  | "h4"         // Heading level 4
  | "h5"         // Heading level 5
  | "table"      // Table (first row auto-formatted as header)
  | "ol"         // Ordered / numbered list
  | "ul"         // Unordered / bullet list
  | "image"      // Inline image (URL or base64 data URI)
  | "page-break"; // Hard page break

/** Text alignment options. */
export type AlignValue = "left" | "center" | "right" | "justify";

/**
 * Image format types supported by docx v9's ImageRun (non-SVG raster formats).
 * SVG requires a raster fallback image and is not supported by the simple `src` flow.
 */
export type ImageType = "jpg" | "png" | "gif" | "bmp";

/**
 * Optional watermark stamped on every page via the document header.
 * Provide `text`, `image`, or both — they stack in the same header.
 */
export interface WatermarkOptions {
  /**
   * Text to stamp diagonally across every page (e.g. "DRAFT", "CONFIDENTIAL").
   * Rendered centred in the header at a large font size.
   */
  text?: string;

  /**
   * Hex colour for the text watermark.
   * @default "#C0C0C0"  (light gray)
   */
  color?: string;

  /**
   * Font size for the text watermark in typographic points.
   * @default 72
   */
  fontSize?: number;

  /**
   * Orientation of the text watermark.
   * - `"diagonal"` — rotated −45° across the page (like a real Word watermark).
   * - `"horizontal"` — flat across the centre of the page.
   * @default "diagonal"
   */
  orientation?: "diagonal" | "horizontal";

  /**
   * URL or base64 data URI of an image to float behind every page.
   * @example "https://example.com/logo.png"
   */
  image?: string;

  /**
   * Rendered width of the image watermark in pixels.
   * @default 300
   */
  imageWidth?: number;

  /**
   * Rendered height of the image watermark in pixels.
   * @default 200
   */
  imageHeight?: number;

  /**
   * Override auto-detected image format for the image watermark.
   * @default auto-detected from `image`
   */
  imageType?: ImageType;
}

/**
 * A single content block fed to DocxEngine.
 * All properties are optional — supply only what you need.
 */
export interface Block {
  /**
   * Element type.
   * @default "p"
   */
  type?: BlockType;

  /** Text content — used by: p, h1, h2, h3, h4, h5. */
  text?: string;

  /**
   * 2-D array of cell strings — used by: table.
   * @example [["Name","Age"],["Alice","30"],["Bob","25"]]
   */
  rows?: string[][];

  /**
   * Array of list item strings — used by: ol, ul.
   * @example ["First item", "Second item"]
   */
  li?: string[];

  /** Horizontal text alignment. */
  align?: AlignValue;

  /**
   * Font family name.
   * @default "Arial"
   */
  font?: string;

  /**
   * Font size in typographic points (e.g. 12).
   * DocxEngine automatically converts to Word's half-point unit (×2).
   * @example 14  →  28 half-points inside the .docx
   */
  fontSize?: number;

  /** Bold text. */
  bold?: boolean;

  /** Italic text. */
  italic?: boolean;

  /** Single underline. */
  underline?: boolean;

  /**
   * Text colour as a hex string.
   * The leading "#" is optional — both "#FF0000" and "FF0000" are accepted.
   */
  color?: string;

  /**
   * Image source — used by: image.
   * Accepts an absolute URL or a base64 data URI.
   * @example "https://example.com/logo.png"
   * @example "data:image/png;base64,iVBOR..."
   */
  src?: string;

  /**
   * Rendered image width in pixels — used by: image.
   * @default 400
   */
  width?: number;

  /**
   * Rendered image height in pixels — used by: image.
   * @default 300
   */
  height?: number;

  /**
   * Override the auto-detected image format — used by: image.
   * DocxEngine detects the format from the URL or data URI; set this when
   * auto-detection produces the wrong result.
   * @default auto-detected from `src`
   */
  imageType?: ImageType;
}

// ─── Internal Constants ───────────────────────────────────────────────────────

const DEFAULT_FONT = "Arial";

/** 12 pt expressed in Word half-points. */
const DEFAULT_SIZE_HP = 24;

/** Paragraph spacing applied to every block (in twips, 1 pt = 20 twips). */
const PARA_SPACING = { before: 120, after: 120 } as const;

/** Lighter spacing inside list items so they feel tighter than block gaps. */
const LIST_SPACING = { before: 60, after: 60 } as const;

/** Minimal spacing inside table cells. */
const CELL_SPACING = { before: 80, after: 80 } as const;

/** numbering.xml reference IDs — must be unique per document. */
const OL_REF = "docx-engine-ordered";
const UL_REF = "docx-engine-unordered";

// ─── Lookup Maps ──────────────────────────────────────────────────────────────

const ALIGNMENT_MAP = {
  left: AlignmentType.LEFT,
  center: AlignmentType.CENTER,
  right: AlignmentType.RIGHT,
  justify: AlignmentType.JUSTIFIED,
} as const;

const HEADING_MAP = {
  h1: HeadingLevel.HEADING_1,
  h2: HeadingLevel.HEADING_2,
  h3: HeadingLevel.HEADING_3,
  h4: HeadingLevel.HEADING_4,
  h5: HeadingLevel.HEADING_5,
} as const;

// ─── Numbering Configuration ──────────────────────────────────────────────────
// Injected once per document. Produces proper Word list numbering so that
// items auto-indent, auto-increment, and survive copy-paste into other docs.

const NUMBERING_CONFIG = {
  config: [
    {
      reference: OL_REF,
      levels: [
        {
          level: 0,
          format: LevelFormat.DECIMAL,
          text: "%1.",
          alignment: AlignmentType.LEFT,
          style: {
            paragraph: {
              indent: {
                left: convertInchesToTwip(0.5),
                hanging: convertInchesToTwip(0.25),
              },
            },
          },
        },
      ],
    },
    {
      reference: UL_REF,
      levels: [
        {
          level: 0,
          format: LevelFormat.BULLET,
          text: "\u2022", // •
          alignment: AlignmentType.LEFT,
          style: {
            paragraph: {
              indent: {
                left: convertInchesToTwip(0.5),
                hanging: convertInchesToTwip(0.25),
              },
            },
          },
        },
      ],
    },
  ],
} as const;

// ─── Utility Helpers ──────────────────────────────────────────────────────────

/**
 * Strip an optional leading "#" from a hex colour string and upper-case it.
 * Returns undefined if the input is falsy, preserving optional semantics.
 */
function normalizeColor(color?: string): string | undefined {
  if (!color) return undefined;
  const raw = color.startsWith("#") ? color.slice(1) : color;
  return raw.toUpperCase();
}

/**
 * Resolve the half-point font size to pass to TextRun.
 * Returns undefined for headings without an explicit override so that Word's
 * built-in heading style governs the size (keeps Navigation Pane hierarchy).
 */
function resolveSize(block: Block, isHeading: boolean): number | undefined {
  if (block.fontSize !== undefined) return block.fontSize * 2;
  return isHeading ? undefined : DEFAULT_SIZE_HP;
}

/**
 * Build a styled TextRun from a block's formatting properties.
 * Shared by list items and reusable wherever a single run suffices.
 */
function makeTextRun(text: string, block: Block, bold?: boolean): TextRun {
  return new TextRun({
    text,
    font: block.font ?? DEFAULT_FONT,
    size: block.fontSize ? block.fontSize * 2 : DEFAULT_SIZE_HP,
    bold: bold ?? block.bold,
    italics: block.italic,
    underline: block.underline ? { type: UnderlineType.SINGLE } : undefined,
    color: normalizeColor(block.color),
  });
}

// ─── Block Builders ───────────────────────────────────────────────────────────

/** Build a Paragraph node for "p" and "h1"–"h5" blocks. */
function buildParagraph(block: Block): Paragraph {
  const type = block.type ?? "p";
  const isHeading = type !== "p" && type in HEADING_MAP;

  return new Paragraph({
    heading: isHeading ? HEADING_MAP[type as keyof typeof HEADING_MAP] : undefined,
    alignment: block.align ? ALIGNMENT_MAP[block.align] : AlignmentType.LEFT,
    spacing: PARA_SPACING,
    children: [
      new TextRun({
        text: block.text ?? "",
        font: block.font ?? DEFAULT_FONT,
        size: resolveSize(block, isHeading),
        // For headings: let Word's style govern boldness unless the caller
        // explicitly sets bold. For "p" blocks default to non-bold.
        bold: block.bold ?? (isHeading ? undefined : false),
        italics: block.italic,
        underline: block.underline ? { type: UnderlineType.SINGLE } : undefined,
        color: normalizeColor(block.color),
      }),
    ],
  });
}

/**
 * Split a list item string on `\n` and `\t` into multiple TextRuns:
 * - `\n` inserts a soft line break (`<w:br/>`, Word's Shift+Enter) so the
 *   numbering is NOT broken.
 * - `\t` inserts a proper `<w:tab/>` element, giving a wider space (jumps to
 *   the next tab stop) rather than just a regular space.
 */
function makeListItemRuns(item: string, block: Block): TextRun[] {
  const baseProps = {
    font: block.font ?? DEFAULT_FONT,
    size: block.fontSize ? block.fontSize * 2 : DEFAULT_SIZE_HP,
    bold: block.bold,
    italics: block.italic,
    underline: block.underline ? { type: UnderlineType.SINGLE } : undefined,
    color: normalizeColor(block.color),
  };

  const runs: TextRun[] = [];

  item.split("\n").forEach((line, lineIndex) => {
    const parts = line.split("\t");
    parts.forEach((part, partIndex) => {
      runs.push(
        new TextRun({
          ...baseProps,
          text: part,
          break: lineIndex > 0 && partIndex === 0 ? 1 : undefined,
        })
      );
      if (partIndex < parts.length - 1) {
        runs.push(new TextRun({ children: [new Tab()] }));
      }
    });
  });

  return runs;
}

/** Build one Paragraph per list item with the correct numbering reference. */
function buildListItems(block: Block, listType: "ol" | "ul"): Paragraph[] {
  const ref = listType === "ol" ? OL_REF : UL_REF;
  return (block.li ?? []).map(
    (item) =>
      new Paragraph({
        numbering: { reference: ref, level: 0 },
        spacing: LIST_SPACING,
        children: makeListItemRuns(item, block),
      })
  );
}

/**
 * Build a full-width Table.
 * The first row is automatically styled as a header:
 *   • Bold text
 *   • Light gray background (#F2F2F2)
 *   • tableHeader flag set so Word repeats it on multi-page tables
 */
function buildTable(block: Block): Table {
  const rows = block.rows ?? [];

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: rows.map((row, rowIndex) => {
      const isHeader = rowIndex === 0;

      return new TableRow({
        tableHeader: isHeader,
        children: row.map((cellText) =>
          new TableCell({
            shading: isHeader
              ? {
                  fill: "F2F2F2",
                  type: ShadingType.CLEAR,
                  color: "auto",
                }
              : undefined,
            children: [
              new Paragraph({
                spacing: CELL_SPACING,
                children: [makeTextRun(cellText, block, isHeader ? true : block.bold)],
              }),
            ],
          })
        ),
      });
    }),
  });
}

/**
 * Infer the image format from a URL path or data URI MIME type.
 * docx v9 requires an explicit `type` discriminator on every ImageRun.
 * Falls back to "png" — the safest raster format for Word's renderer.
 */
function detectImageType(src: string): ImageType {
  const lower = src.toLowerCase();
  if (lower.includes("image/jpeg") || /\.jpe?g(\?|$|#)/.test(lower)) return "jpg";
  if (lower.includes("image/gif")  || /\.gif(\?|$|#)/.test(lower))   return "gif";
  if (lower.includes("image/bmp")  || /\.bmp(\?|$|#)/.test(lower))   return "bmp";
  if (lower.includes("image/png")  || /\.png(\?|$|#)/.test(lower))   return "png";
  return "png"; // safe default
}

/**
 * Fetch or decode an image block and wrap it in a Paragraph > ImageRun.
 *
 * Supports:
 *   - Absolute URLs  (fetched via the browser's fetch API)
 *   - base64 data URIs  (decoded to raw base64 without the header)
 *
 * If the image cannot be loaded a warning is logged and an empty Paragraph
 * is returned so the rest of the document renders without throwing.
 */
async function buildImage(block: Block): Promise<Paragraph> {
  if (!block.src) {
    console.warn("[DocxEngine] Image block is missing a `src` property — skipping.");
    return new Paragraph({ children: [] });
  }

  // docx v9 requires an explicit type discriminator on ImageRun.
  const type: ImageType = block.imageType ?? detectImageType(block.src);
  let data: ArrayBuffer | string;

  if (block.src.startsWith("data:")) {
    // ── base64 data URI ───────────────────────────────────────────────────────
    const commaIdx = block.src.indexOf(",");
    if (commaIdx === -1) {
      console.warn("[DocxEngine] Malformed data URI in image block — skipping.");
      return new Paragraph({ children: [] });
    }
    // docx's ImageRun accepts raw base64 (no "data:…;base64," prefix).
    data = block.src.slice(commaIdx + 1);
  } else {
    // ── Remote URL ────────────────────────────────────────────────────────────
    try {
      const response = await fetch(block.src);
      if (!response.ok) {
        throw new Error(`HTTP ${response.status} ${response.statusText}`);
      }
      data = await response.arrayBuffer();
    } catch (err) {
      console.warn("[DocxEngine] Failed to fetch image:", err, "— skipping.");
      return new Paragraph({ children: [] });
    }
  }

  return new Paragraph({
    alignment: block.align ? ALIGNMENT_MAP[block.align] : AlignmentType.LEFT,
    spacing: PARA_SPACING,
    children: [
      new ImageRun({
        type,
        data,
        transformation: {
          width: block.width ?? 400,
          height: block.height ?? 300,
        },
      }),
    ],
  });
}

/** Insert a hard page break as a zero-content Paragraph. */
function buildPageBreak(): Paragraph {
  return new Paragraph({ children: [new PageBreak()] });
}

// ─── Watermark Builders ───────────────────────────────────────────────────────

/**
 * Render a text watermark on an HTML Canvas and return a PNG data URI.
 * Returns `null` in non-browser environments (Canvas API unavailable).
 *
 * The canvas is sized to fit the text without clipping after rotation.
 * For diagonal orientation the text is rotated −45°; for horizontal it
 * is drawn flat.  A low global-alpha (~0.25) gives the semi-transparent
 * appearance expected of a real watermark.
 */
function renderTextAsWatermarkImage(
  text: string,
  hexColor: string,  // e.g. "C0C0C0"  (no leading #)
  fontSize: number,
  diagonal: boolean
): string | null {
  if (typeof document === "undefined") return null;

  const canvas = document.createElement("canvas");
  const probCtx = canvas.getContext("2d");
  if (!probCtx) return null;

  const fontStr = `bold ${fontSize}px Arial`;
  probCtx.font = fontStr;
  const textW = probCtx.measureText(text).width;
  const textH = fontSize * 1.2; // approximate cap-height + descender

  let cw: number;
  let ch: number;
  if (diagonal) {
    // Bounding box of text rotated 45° — add generous padding so no clipping.
    const diag = Math.ceil(Math.sqrt(textW * textW + textH * textH));
    cw = ch = diag + fontSize * 2;
  } else {
    cw = Math.ceil(textW) + fontSize * 2;
    ch = Math.ceil(textH) + fontSize * 2;
  }

  canvas.width  = cw;
  canvas.height = ch;

  const ctx = canvas.getContext("2d")!;
  ctx.font        = fontStr; // re-apply after resize (resize clears state)
  ctx.fillStyle   = `#${hexColor}`;
  ctx.globalAlpha = 0.25;
  ctx.textAlign   = "center";
  ctx.textBaseline = "middle";

  ctx.save();
  ctx.translate(cw / 2, ch / 2);
  if (diagonal) ctx.rotate(-Math.PI / 4); // −45°
  ctx.fillText(text, 0, 0);
  ctx.restore();

  return canvas.toDataURL("image/png");
}

/**
 * Fetch / decode raw image data and return a floating ImageRun Paragraph
 * positioned at the centre of every page, drawn behind the main content.
 */
async function buildWatermarkImageParagraph(
  wm: WatermarkOptions
): Promise<Paragraph | null> {
  if (!wm.image) return null;

  const type: ImageType = wm.imageType ?? detectImageType(wm.image);
  let data: ArrayBuffer | string;

  if (wm.image.startsWith("data:")) {
    const commaIdx = wm.image.indexOf(",");
    if (commaIdx === -1) {
      console.warn("[DocxEngine] Malformed watermark image data URI — skipping.");
      return null;
    }
    data = wm.image.slice(commaIdx + 1);
  } else {
    try {
      const response = await fetch(wm.image);
      if (!response.ok) throw new Error(`HTTP ${response.status} ${response.statusText}`);
      data = await response.arrayBuffer();
    } catch (err) {
      console.warn("[DocxEngine] Failed to fetch watermark image:", err, "— skipping.");
      return null;
    }
  }

  return new Paragraph({
    children: [
      new ImageRun({
        type,
        data,
        transformation: {
          width: wm.imageWidth ?? 300,
          height: wm.imageHeight ?? 200,
        },
        floating: {
          // Centre the image on the page so it overlays all content.
          horizontalPosition: {
            relative: HorizontalPositionRelativeFrom.PAGE,
            align: HorizontalPositionAlign.CENTER,
          },
          verticalPosition: {
            relative: VerticalPositionRelativeFrom.PAGE,
            align: VerticalPositionAlign.CENTER,
          },
          // Render beneath all text and shapes.
          behindDocument: true,
          allowOverlap: true,
        },
      }),
    ],
  });
}

/**
 * Build a Header containing the requested watermark elements.
 * Returns `undefined` when no usable options are supplied so the caller
 * can skip adding the header entirely.
 */
async function buildWatermarkHeader(
  wm: WatermarkOptions
): Promise<Header | undefined> {
  const children: (Paragraph | Table)[] = [];

  // ── Text watermark ─────────────────────────────────────────────────────────
  // Render the text onto a Canvas and float it behind the page content so it
  // looks like a real Word watermark rather than a header line.
  // Falls back to a centred header paragraph in SSR environments.
  if (wm.text) {
    const diagonal = (wm.orientation ?? "diagonal") === "diagonal";
    const hexColor = normalizeColor(wm.color) ?? "C0C0C0";
    const dataUri  = renderTextAsWatermarkImage(wm.text, hexColor, wm.fontSize ?? 72, diagonal);

    if (dataUri) {
      // Browser path — floating image drawn behind the page content.
      const defaultW = diagonal ? 450 : 500;
      const defaultH = diagonal ? 450 : 130;
      const para = await buildWatermarkImageParagraph({
        image:       dataUri,
        imageWidth:  wm.imageWidth  ?? defaultW,
        imageHeight: wm.imageHeight ?? defaultH,
      });
      if (para) children.push(para);
    } else {
      // SSR fallback — centred text in the header area.
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 2880, after: 0 },
          children: [
            new TextRun({
              text:  wm.text,
              color: hexColor,
              size:  (wm.fontSize ?? 72) * 2,
              bold:  true,
            }),
          ],
        })
      );
    }
  }

  // ── Image watermark ────────────────────────────────────────────────────────
  if (wm.image) {
    const imgParagraph = await buildWatermarkImageParagraph(wm);
    if (imgParagraph) children.push(imgParagraph);
  }

  if (children.length === 0) return undefined;
  return new Header({ children });
}

// ─── Document Assembly ────────────────────────────────────────────────────────

/**
 * Walk the blocks array and dispatch each block to its builder.
 * Returns a flat array of docx child nodes ready to place in a Section.
 */
async function assembleChildren(
  blocks: Block[]
): Promise<(Paragraph | Table)[]> {
  const children: (Paragraph | Table)[] = [];

  for (const block of blocks) {
    const type = block.type ?? "p";

    switch (type) {
      case "page-break":
        children.push(buildPageBreak());
        break;

      case "table":
        children.push(buildTable(block));
        break;

      case "ol":
      case "ul":
        children.push(...buildListItems(block, type));
        break;

      case "image":
        children.push(await buildImage(block));
        break;

      // "p" | "h1" | "h2" | "h3" | "h4" | "h5"
      default:
        children.push(buildParagraph(block));
    }
  }

  return children;
}

// ─── Public API ───────────────────────────────────────────────────────────────

/**
 * Convert an array of Block objects to a `.docx` Blob.
 *
 * Use this when you need the raw Blob — e.g. to upload to a server,
 * store in IndexedDB, or pass to a custom download handler.
 *
 * @param blocks     Array of Block descriptors.
 * @param watermark  Optional watermark stamped on every page.
 * @returns          A Blob of MIME type `application/vnd.openxmlformats-officedocument.wordprocessingml.document`.
 *
 * @example
 * const blob = await blocksToBlob(blocks, { text: "CONFIDENTIAL" });
 * await uploadToServer("/api/docs", blob);
 */
export async function blocksToBlob(
  blocks: Block[],
  watermark?: WatermarkOptions
): Promise<Blob> {
  const [children, watermarkHeader] = await Promise.all([
    assembleChildren(blocks),
    watermark ? buildWatermarkHeader(watermark) : Promise.resolve(undefined),
  ]);

  const doc = new Document({
    numbering: NUMBERING_CONFIG,
    sections: [
      {
        headers: watermarkHeader ? { default: watermarkHeader } : undefined,
        children,
      },
    ],
  });

  return Packer.toBlob(doc);
}

/**
 * Convert an array of Block objects into a `.docx` file and trigger a
 * browser download — zero server round-trips.
 *
 * @param blocks     Array of Block descriptors.
 * @param filename   Desired file name. `.docx` is appended automatically if omitted.
 * @param watermark  Optional watermark stamped on every page.
 *
 * @example
 * await downloadDocx(myBlocks, "quarterly-report", { text: "DRAFT" });
 * // → downloads "quarterly-report.docx" with a DRAFT watermark on every page
 */
export async function downloadDocx(
  blocks: Block[],
  filename = "document",
  watermark?: WatermarkOptions
): Promise<void> {
  const blob = await blocksToBlob(blocks, watermark);
  const name = filename.endsWith(".docx") ? filename : `${filename}.docx`;

  const url = URL.createObjectURL(blob);
  try {
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = name;
    anchor.style.display = "none";
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);
  } finally {
    // Always release the object URL to prevent memory leaks.
    URL.revokeObjectURL(url);
  }
}
