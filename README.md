# n8n-nodes-excel-binary-writer

> An [n8n](https://n8n.io) community node that fills an Excel form template with data and saves it as a new file.

An [n8n community node](https://docs.n8n.io/integrations/community-nodes/) that loads an existing `.xlsx` template, writes values into specific cells from a dynamic JSON input, and saves the result as a new Excel file — useful for automating reports, invoices, and form-based documents.

[![npm version](https://img.shields.io/npm/v/n8n-nodes-excel-binary-writer.svg)](https://www.npmjs.com/package/n8n-nodes-excel-binary-writer)

---

## 📦 Attribution

This package is a **fork / extension** of [`n8n-nodes-excel-form-writer`](https://github.com/snytex/n8n-nodes-excel-form-writer) by **snytex** ([@snytex](https://github.com/snytex)), used and redistributed under the MIT License.

**My role** (maintained and published as `n8n-nodes-excel-binary-writer` by [Theo Rossetto](https://www.npmjs.com/~th.rossetto)): repackaged and published this version to npm with binary-writing support.

All original copyright is retained — see [`LICENSE`](./LICENSE).

## Features

- Load an Excel template (`.xlsx`) from a given path.
- Write data to any number of cells via a dynamic JSON array.
- Save the modified workbook to a new path.
- Handle existing output files: **overwrite**, **rename**, or **error**.
- Supports strings, numbers, booleans, dates, and formulas.

## Installation

```bash
npm install n8n-nodes-excel-binary-writer
```

Then restart your n8n instance. Full node properties and JSON data examples are in **[USAGE.md](./USAGE.md)** (the original project documentation).

## Quick example

```json
[
  { "cell": "B2", "value": "INV-2024-105" },
  { "cell": "B3", "value": "Max Mustermann" },
  { "cell": "E2", "value": "2024-10-15" }
]
```

## Tech stack

TypeScript · n8n-workflow · [exceljs](https://github.com/exceljs/exceljs)

> **Note:** this repository mirrors the package published to npm (compiled `dist/`). For the original TypeScript sources, see the [upstream repository](https://github.com/snytex/n8n-nodes-excel-form-writer).

## Credits

Powered by the excellent [exceljs](https://github.com/exceljs/exceljs) library. Original node by [snytex](https://github.com/snytex).

## License

[MIT](./LICENSE)
