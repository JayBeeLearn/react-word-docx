# react-word-docx

> Convert a simple JSON **Block Schema** into a fully-featured, native `.docx` file — entirely in the browser. No server, no canvas tricks, no HTML-to-Word hacks.

Built on top of the excellent [`docx`](https://github.com/dolanmiu/docx) library with a high-level JSON API that handles all the Word-specific quirks for you (half-point font math, real list numbering, heading hierarchy, table headers, and more).

---

## Table of Contents

- [Quick Start](#quick-start)
- [Installation](#installation)
- [API Reference](#api-reference)
- [Block Type Reference](#block-type-reference)
- [Styling Properties](#styling-properties)
- [Smart Layer — What DocxEngine Does Automatically](#smart-layer--what-docxengine-does-automatically)
- [Using in a React Component](#using-in-a-react-component)
- [Advanced: Getting the Raw Blob](#advanced-getting-the-raw-blob)
- [TypeScript Types](#typescript-types)
- [Compatibility](#compatibility)

---

## Quick Start

```tsx
import { downloadDocx } from "react-word-docx";

const blocks = [
  { type: "h1", text: "My Report" },
  { type: "p", text: "Generated entirely in the browser." },
  {
    type: "table",
    rows: [
      ["Name", "Score"],
      ["Alice", "98"],
      ["Bob", "87"],
    ],
  },
  { type: "ul", li: ["Fast", "Native", "No server required"] },
];

// Triggers a browser download of "my-report.docx"
await downloadDocx(blocks, "my-report");
```

---

## Installation

```bash
npm install react-word-docx docx
# or
yarn add react-word-docx docx
# or
pnpm add react-word-docx docx
```

> **Note:** `docx` is a peer dependency. You must install it alongside this package.

---

## API Reference

### `downloadDocx(blocks, filename?)`

Converts the block array into a `.docx` file and triggers an instant browser download.

| Parameter  | Type      | Default      | Description                                                      |
| ---------- | --------- | ------------ | ---------------------------------------------------------------- |
| `blocks`   | `Block[]` | —            | The array of content blocks to render.                           |
| `filename` | `string`  | `"document"` | The file name. `.docx` is appended automatically if not present. |

```ts
await downloadDocx(blocks, "quarterly-report");
// → downloads "quarterly-report.docx"
```

---

### `blocksToBlob(blocks)`

Returns the raw `Blob` without triggering a download. Useful for server uploads, IndexedDB storage, or custom download handlers.

```ts
const blob = await blocksToBlob(blocks);

// Upload to a server
const formData = new FormData();
formData.append("file", blob, "report.docx");
await fetch("/api/upload", { method: "POST", body: formData });
```

---

## Block Type Reference

Every element in the `blocks` array is a **Block** object. The `type` property selects the element; all other properties are optional styling overrides.

| `type`       | Purpose                 | Key Properties           | Notes                                              |
| ------------ | ----------------------- | ------------------------ | -------------------------------------------------- |
| `p`          | Paragraph (default)     | `text`                   | Used when `type` is omitted.                       |
| `h1`         | Heading level 1         | `text`                   | Appears in Word's Navigation Pane.                 |
| `h2`         | Heading level 2         | `text`                   | Appears in Word's Navigation Pane.                 |
| `h3`         | Heading level 3         | `text`                   | Appears in Word's Navigation Pane.                 |
| `h4`         | Heading level 4         | `text`                   | Appears in Word's Navigation Pane.                 |
| `h5`         | Heading level 5         | `text`                   | Appears in Word's Navigation Pane.                 |
| `table`      | Data table              | `rows`                   | Row 0 is auto-formatted as a bold header row.      |
| `ol`         | Ordered / numbered list | `li`                     | True Word list — auto-increments and auto-indents. |
| `ul`         | Unordered / bullet list | `li`                     | True Word list — bullet `•` with hanging indent.   |
| `image`      | Embedded image          | `src`, `width`, `height` | URL or base64 data URI; fetched at render time.    |
| `page-break` | Hard page break         | _(none)_                 | Inserts a `<w:br w:type="page"/>` break.           |

---

## Styling Properties

These properties are available on most block types (see the table above for exceptions).

| Property    | Type                                         | Default   | Description                                                                 |
| ----------- | -------------------------------------------- | --------- | --------------------------------------------------------------------------- |
| `text`      | `string`                                     | `""`      | Text content for `p` and heading blocks.                                    |
| `rows`      | `string[][]`                                 | `[]`      | 2-D array of cell strings for `table` blocks.                               |
| `li`        | `string[]`                                   | `[]`      | Array of list item strings for `ol` / `ul` blocks.                          |
| `align`     | `"left" \| "center" \| "right" \| "justify"` | `"left"`  | Text alignment.                                                             |
| `font`      | `string`                                     | `"Arial"` | Font family name (any font installed on the reader's machine).              |
| `fontSize`  | `number`                                     | `12`      | Font size **in typographic points**. DocxEngine multiplies by 2 internally. |
| `bold`      | `boolean`                                    | `false`   | Bold text.                                                                  |
| `italic`    | `boolean`                                    | `false`   | Italic text.                                                                |
| `underline` | `boolean`                                    | `false`   | Single underline.                                                           |
| `color`     | `string`                                     | _(none)_  | Hex colour — `"#FF0000"` or `"FF0000"` (the `#` is stripped automatically). |
| `src`       | `string`                                     | —         | Image source — absolute URL or `data:image/…;base64,…` URI. (`image` only)  |
| `width`     | `number`                                     | `400`     | Image render width in pixels. (`image` only)                                |
| `height`    | `number`                                     | `300`     | Image render height in pixels. (`image` only)                               |

---

## Smart Layer — What DocxEngine Does Automatically

DocxEngine is not just a thin wrapper. It applies a set of opinionated defaults so your output looks professional out of the box:

### 1 — Font Math (half-points)

Microsoft Word stores font sizes in **half-points**, not points. A 12 pt font is stored as `24`. DocxEngine handles this conversion automatically.

```
You write:  fontSize: 14
Word gets:  size: 28
```

You never have to think about this.

---

### 2 — Heading Styles → Navigation Pane

`h1`–`h5` are mapped to Word's **built-in `Heading 1`–`Heading 5` styles**. This means:

- Word's **Navigation Pane** (`View → Navigation Pane`) works immediately.
- You can generate a **Table of Contents** (`References → Table of Contents`) without any extra work.
- The document outline structure is preserved when converting to PDF.

---

### 3 — Real Word Lists

`ol` and `ul` use Word's native **Numbering XML** (`numbering.xml`), not simulated indentation with spaces. This means:

- Numbers auto-increment correctly even when items are added or removed.
- Bullets survive copy-paste between Word documents without breaking.
- The indent is a proper hanging indent (`left: 0.5"`, `hanging: 0.25"`).

---

### 4 — Table Header Row

For `table` blocks, row 0 is automatically promoted to a **header row**:

- Text is **bold**.
- Background is set to **`#F2F2F2`** (light gray).
- The `tableHeader` flag is set so Word repeats the row at the top of multi-page tables.

---

### 5 — Default Paragraph Spacing

All paragraphs receive `spacing: { before: 120, after: 120 }` (120 twips = 6 pt). This prevents the "wall of text" look you get when every element is crammed together without breathing room. List items use tighter `60/60` spacing so they feel cohesive.

---

## Using in a React Component

```tsx
import React, { useState } from "react";
import { downloadDocx } from "react-word-docx";
import type { Block } from "react-word-docx";

const MY_BLOCKS: Block[] = [
  { type: "h1", text: "Invoice #1042" },
  { type: "p", text: "Issued: February 2026", italic: true },
  {
    type: "table",
    rows: [
      ["Item", "Qty", "Unit Price", "Total"],
      ["Widget Pro", "3", "$29.99", "$89.97"],
      ["Support Plan", "1", "$199.00", "$199.00"],
    ],
  },
  { type: "p", text: "Grand Total: $288.97", bold: true, align: "right" },
];

export function InvoiceButton() {
  const [busy, setBusy] = useState(false);

  async function generate() {
    setBusy(true);
    try {
      await downloadDocx(MY_BLOCKS, "invoice-1042");
    } finally {
      setBusy(false);
    }
  }

  return (
    <button onClick={generate} disabled={busy}>
      {busy ? "Generating…" : "Download Invoice (.docx)"}
    </button>
  );
}
```

---

## Watermarks

Stamp an optional text or image watermark on **every page** by passing a `WatermarkOptions` object as the third argument to `downloadDocx` (or the second argument to `blocksToBlob`).

### Text watermark

```tsx
await downloadDocx(blocks, "report", {
  text: "DRAFT",
  color: "#C0C0C0", // light gray — default
  fontSize: 72,     // points — default
});
```

### Image watermark

The image is fetched (URL) or decoded (base64 data URI) at generation time and floated **behind** the document content, centred on the page.

```tsx
await downloadDocx(blocks, "report", {
  image: "https://example.com/logo.png",
  imageWidth: 300,  // pixels — default
  imageHeight: 200, // pixels — default
});
```

### Text + image together

Both options can be combined in a single call — they both appear in the document header on every page:

```tsx
await downloadDocx(blocks, "report", {
  text: "CONFIDENTIAL",
  color: "#FFB3B3",
  fontSize: 54,
  image: "https://example.com/stamp.png",
  imageWidth: 200,
  imageHeight: 133,
});
```

### `WatermarkOptions` reference

| Property      | Type        | Default              | Description                                                    |
|---------------|-------------|----------------------|----------------------------------------------------------------|
| `text`        | `string`    | —                    | Text stamped on every page (e.g. `"DRAFT"`).                   |
| `color`       | `string`    | `"#C0C0C0"`          | Hex colour of the text watermark.                              |
| `fontSize`    | `number`    | `72`                 | Text watermark font size in typographic points.                |
| `image`       | `string`    | —                    | URL or base64 data URI of an image watermark.                  |
| `imageWidth`  | `number`    | `300`                | Image watermark width in pixels.                               |
| `imageHeight` | `number`    | `200`                | Image watermark height in pixels.                              |
| `imageType`   | `ImageType` | auto-detected        | Override the detected format (`"jpg"`, `"png"`, `"gif"`, `"bmp"`). |

---

## Advanced: Getting the Raw Blob

If you need the `Blob` for further processing instead of an automatic download:

```tsx
import { blocksToBlob } from "react-word-docx";

// Upload directly to an S3-compatible endpoint
async function saveToCloud(blocks: Block[]) {
  const blob = await blocksToBlob(blocks);

  const { url } = await fetch("/api/presigned-url").then((r) => r.json());
  await fetch(url, {
    method: "PUT",
    body: blob,
    headers: {
      "Content-Type":
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    },
  });
}
```

---

## TypeScript Types

Full type definitions are bundled with the package. Import them directly:

```ts
import type { Block, BlockType, AlignValue } from "react-word-docx";
```

### `Block` (interface)

```ts
interface Block {
  type?: BlockType; // "p" | "h1" | … | "page-break"
  text?: string;
  rows?: string[][];
  li?: string[];
  align?: AlignValue; // "left" | "center" | "right" | "justify"
  font?: string;
  fontSize?: number; // points — doubled internally for Word
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string; // hex with or without "#"
  src?: string; // image — URL or data URI
  width?: number; // image pixels
  height?: number; // image pixels
}
```

---

## Compatibility

| Environment       | `downloadDocx` | `blocksToBlob` |
| ----------------- | :------------: | :------------: |
| Modern browsers   |       ✅       |       ✅       |
| React 17 / 18     |       ✅       |       ✅       |
| Next.js (client)  |       ✅       |       ✅       |
| Next.js (SSR/RSC) |      ❌\*      |       ✅       |
| Node.js           |      ❌\*      |       ✅       |

> \* `downloadDocx` requires `document` and `URL.createObjectURL` — browser-only APIs. Call it inside a client component or `useEffect`. Use `blocksToBlob` on the server and stream the blob to the response.

---

## License

MIT — use freely in commercial and open-source projects.
