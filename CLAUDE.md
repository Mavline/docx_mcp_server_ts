# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**docx-mcp-server** is a comprehensive TypeScript-based MCP (Model Context Protocol) server for universal DOCX processing with full OOXML support. It handles Word documents at the ZIP/XML level, providing tools for text manipulation, table operations, image insertion, SDTs, headers/footers, comments, and more.

## Build & Development Commands

```bash
# Install dependencies
npm install

# Build TypeScript
npm run build

# Type checking
npm run type-check

# Development server (with auto-reload)
npm run dev

# Debug mode with inspector
npm run dev:debug

# Lint code
npm run lint

# Start production server
npm start
```

## Architecture & Key Components

### Core Structure

- **src/index.ts**: MCP server entry point, stdio transport setup
- **src/store/docStore.ts**: Document management with LRU cache (max 50 parts per doc, 100MB total)
- **src/mcp/tools.ts**: All 22 MCP tool implementations

### OOXML Processing Pipeline

1. **jszip** reads/writes DOCX as ZIP container
2. **fast-xml-parser** preserves order/attributes when parsing XML (order-safe round-trip)
3. **xmldom + fontoxpath** for DOM navigation with XPath queries
4. **diff-match-patch** for minimal text replacements (preserves run structure)

### Key Modules

- `ooxml/namespaces.ts`: OOXML constants (w:, r:, wp:, a:, etc.)
- `ooxml/emu.ts`: Unit conversions (EMU ↔ mm/inch/points)
- `ooxml/dom.ts`: XML DOM helpers (xmldom + fontoxpath wrappers)
- `ooxml/xmlParser.ts`: FXP with order preservation (lossless round-trip)
- `ooxml/parts.ts`: ZIP part I/O
- `ooxml/rels.ts`: Relationship management
- `ooxml/text.ts`: Text extraction/replacement with diff-match-patch
- `ooxml/tables.ts`: Table ops (insert/delete rows/cols, merge/split)
- `ooxml/sdt.ts`: Structured Data Tags (content controls)
- `ooxml/drawings.ts**: Image insertion (inline/anchor with EMU sizing)
- `ooxml/headersFooters.ts`, `changes.ts`, `comments.ts`: Advanced features
- `store/docStore.ts`: LRU cache + document lifecycle

## Important Design Decisions

### No XML Transformation

- Uses **fast-xml-parser** with `preserveOrder: true, ignoreAttributes: false`
- Ensures XML round-trips are lossless (no structure changes)
- Attributes are prefixed with `@_` in parsed JSON

### Text Preservation

- `diff-match-patch` computes minimal diffs before replacing
- Attempts to preserve run (w:r) boundaries when possible
- Useful for documents with complex formatting

### Memory Management

- Document store keeps only recently-accessed parts in RAM
- LRU cache: max 50 parts × N docs, or 100MB total
- Large files (>100MB) will error; documents should be <10MB

### EMU-Based Sizing

- All image dimensions internally use EMU (English Metric Unit)
- 914,400 EMU = 1 inch; ~36,000 EMU = 1 mm
- Client can request size in mm/inches/EMU via `size` param

## Working with Core Tools

### Text Operations
```typescript
// get_text → extract all text
// replace_text → literal or regex replacement (preserves runs)
// find → locate text with context snippets
```

### Tables
```typescript
// tables_list → get dimensions
// table_edit with operations:
//   setCellText(row, col, text)
//   insertRow(at), deleteRow(at)
//   insertCol(at), deleteCol(at)
```

### Images
```typescript
// images_list → get embedded images
// image_add → insert inline or anchor
// image_update_position → move/resize anchor (EMU coords)
```

### Advanced
```typescript
// part_read/part_write → raw XML access
// sdt_get/sdt_put → structured controls
// comments_list/add/delete
// changes_accept_all → collapse tracked changes
// metadata_get/set → core/app properties
```

## Troubleshooting

### "Part not found" errors
- Always use `list_parts` first to discover structure
- Paths are lowercase: `word/document.xml`, `word/header1.xml`, etc.

### XML roundtrip corruption
- **Never** use generic XML libs (they reorder attributes)
- Always use functions in `xmlParser.ts` with FXP config
- Call `serializeXmlNode()` from `dom.ts` for output

### Memory issues with large docs
- Monitor `docStore.getStoreStats()`
- Call `closeDocument()` to free resources
- Split documents into smaller parts if needed

### Image positioning fails
- Use `image_update_position` (anchor only, not inline)
- EMU coordinates: positive values only
- Width/height: aspect ratio preserved automatically

## Testing Quick Scenarios

1. **Open → Extract Text → Replace → Save**
   - `docx.open` → `docx.get_text` → `docx.replace_text` → `docx.save`

2. **Table Edit**
   - `docx.tables_list` → `docx.table_edit` (setCellText, insertRow)

3. **Image Insert**
   - `docx.image_add` with inline or anchor placement

4. **Track Changes**
   - `docx.changes_accept_all` removes w:del/w:ins markup

## Logging

Set `LOG_LEVEL` env var:
```bash
LOG_LEVEL=DEBUG npm start    # Verbose
LOG_LEVEL=INFO npm start     # Default (info + errors)
LOG_LEVEL=WARN npm start     # Warnings + errors
LOG_LEVEL=ERROR npm start    # Errors only
```

All logs go to **stderr** (stdout reserved for MCP protocol).

## Dependencies

- **@modelcontextprotocol/sdk**: MCP protocol
- **jszip**: ZIP I/O
- **fast-xml-parser**: Order-preserving XML
- **@xmldom/xmldom**: DOM implementation
- **fontoxpath**: XPath queries
- **diff-match-patch**: Minimal text diffs
- **lru-cache**: Memory management

## Known Limitations

- Page layout calculation not supported (Word's engine needed)
- VBA macros & OLE objects not handled
- Advanced DrawingML transforms are read-only
- Very large docs (>500MB) may OOM

## Documentation References

- ECMA-376 OOXML Standard: http://www.ecma-international.org/publications/standards/Ecma-376.htm
- DrawingML: https://docs.microsoft.com/en-us/office/open-xml/drawingml
- jszip: https://stuk.github.io/jszip/
- fast-xml-parser: https://github.com/NaturalIntelligence/fast-xml-parser
- fontoxpath: https://github.com/FontoXML/fontoxpath
