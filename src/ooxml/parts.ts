/**
 * DOCX Parts management - read/write OOXML parts from ZIP
 */

import JSZip from 'jszip';
import { DocxException, ErrorCode } from '../errors';
import { STANDARD_PARTS, CONTENT_TYPES } from './namespaces';

export interface Part {
  path: string;
  contentType?: string;
  xml?: string;
  buffer?: Buffer;
  isXml: boolean;
}

/**
 * Read all parts from DOCX ZIP file
 */
export async function readAllParts(zipData: Buffer): Promise<Map<string, Part>> {
  try {
    const zip = await JSZip.loadAsync(zipData);
    const parts = new Map<string, Part>();

    // Get content types to determine which files are XML
    let contentTypes = new Map<string, string>();
    const contentTypesXml = zip.file('[Content_Types].xml');
    if (contentTypesXml) {
      const contentTypesData = await contentTypesXml.async('string');
      contentTypes = parseContentTypes(contentTypesData);
    }

    // Read all files
    zip.forEach(async (relativePath, file) => {
      if (file.dir) return;

      const contentType = contentTypes.get(relativePath) || '';
      const isXml = contentType.includes('+xml') || relativePath.endsWith('.xml');

      if (isXml) {
        const xml = await file.async('string');
        parts.set(relativePath, { path: relativePath, contentType, xml, isXml: true });
      } else {
        const buffer = await file.async('nodebuffer');
        parts.set(relativePath, { path: relativePath, contentType, buffer, isXml: false });
      }
    });

    return parts;
  } catch (error) {
    throw new DocxException(
      ErrorCode.INVALID_DOCX,
      'Failed to read DOCX parts',
      { originalError: String(error) },
      error as Error
    );
  }
}

/**
 * Read specific part from ZIP
 */
export async function readPart(zip: JSZip, partPath: string): Promise<string> {
  const file = zip.file(partPath);
  if (!file) {
    throw new DocxException(ErrorCode.PART_NOT_FOUND, `Part not found: ${partPath}`);
  }

  try {
    return await file.async('string');
  } catch (error) {
    throw new DocxException(
      ErrorCode.OPERATION_FAILED,
      `Failed to read part: ${partPath}`,
      {},
      error as Error
    );
  }
}

/**
 * Write specific part to ZIP
 */
export async function writePart(zip: JSZip, partPath: string, content: string | Buffer): Promise<void> {
  try {
    zip.file(partPath, content);
  } catch (error) {
    throw new DocxException(
      ErrorCode.OPERATION_FAILED,
      `Failed to write part: ${partPath}`,
      {},
      error as Error
    );
  }
}

/**
 * Delete part from ZIP
 */
export function deletePart(zip: JSZip, partPath: string): void {
  const file = zip.file(partPath);
  if (file) {
    zip.remove(partPath);
  }
}

/**
 * List all parts in ZIP
 */
export function listParts(zip: JSZip): string[] {
  const parts: string[] = [];
  zip.forEach((relativePath) => {
    if (!relativePath.endsWith('/')) {
      parts.push(relativePath);
    }
  });
  return parts.sort();
}

/**
 * Check if part exists
 */
export function partExists(zip: JSZip, partPath: string): boolean {
  return zip.file(partPath) !== null;
}

/**
 * Parse [Content_Types].xml to get content type mappings
 */
function parseContentTypes(xml: string): Map<string, string> {
  const contentTypes = new Map<string, string>();

  // Default extensions mapping
  const defaults = new Map<string, string>([
    ['rels', 'application/vnd.openxmlformats-package.relationships+xml'],
    ['xml', 'application/xml'],
  ]);

  // Extract Default elements
  const defaultRegex = /<Default\s+Extension="([^"]+)"\s+ContentType="([^"]+)"/g;
  let match;
  while ((match = defaultRegex.exec(xml)) !== null) {
    defaults.set(match[1], match[2]);
  }

  // Extract Override elements
  const overrideRegex = /<Override\s+PartName="([^"]+)"\s+ContentType="([^"]+)"/g;
  while ((match = overrideRegex.exec(xml)) !== null) {
    contentTypes.set(match[1].startsWith('/') ? match[1].slice(1) : match[1], match[2]);
  }

  // Apply defaults
  defaults.forEach((contentType, ext) => {
    if (!contentTypes.has(`word/document.${ext}`) && !contentTypes.has(`word/styles.${ext}`)) {
      // Store for later use
    }
  });

  return contentTypes;
}

/**
 * Generate [Content_Types].xml from parts
 */
export function generateContentTypesXml(parts: Map<string, string>): string {
  const overrides: string[] = [];
  const defaults = new Map<string, string>();

  parts.forEach((contentType, partPath) => {
    if (!contentType) return;

    // Extract file extension
    const ext = partPath.split('.').pop();
    if (!ext) return;

    // Check if it's a standard extension
    if (ext === 'rels' || ext === 'xml' || ext === 'png' || ext === 'jpg' || ext === 'jpeg' || ext === 'gif') {
      defaults.set(ext, contentType);
    } else {
      overrides.push(
        `  <Override PartName="/${partPath}" ContentType="${contentType}"/>`
      );
    }
  });

  let xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  xml += '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n';

  defaults.forEach((contentType, ext) => {
    xml += `  <Default Extension="${ext}" ContentType="${contentType}"/>\n`;
  });

  overrides.forEach((override) => {
    xml += override + '\n';
  });

  xml += '</Types>';
  return xml;
}

/**
 * Get part content type
 */
export function getContentType(partPath: string): string {
  const ext = partPath.split('.').pop()?.toLowerCase() || '';

  // Map by extension
  const extMap: Record<string, string> = {
    'xml': 'application/xml',
    'rels': 'application/vnd.openxmlformats-package.relationships+xml',
    'png': CONTENT_TYPES.IMAGE_PNG,
    'jpg': CONTENT_TYPES.IMAGE_JPEG,
    'jpeg': CONTENT_TYPES.IMAGE_JPEG,
    'gif': CONTENT_TYPES.IMAGE_GIF,
    'bmp': CONTENT_TYPES.IMAGE_BMP,
    'tiff': CONTENT_TYPES.IMAGE_TIFF,
    'svg': CONTENT_TYPES.IMAGE_SVG,
  };

  if (extMap[ext]) {
    return extMap[ext];
  }

  // Map by path pattern
  if (partPath.includes('word/document')) return CONTENT_TYPES.DOCUMENT;
  if (partPath.includes('word/styles')) return CONTENT_TYPES.STYLES;
  if (partPath.includes('word/numbering')) return CONTENT_TYPES.NUMBERING;
  if (partPath.includes('word/header')) return CONTENT_TYPES.HEADER;
  if (partPath.includes('word/footer')) return CONTENT_TYPES.FOOTER;
  if (partPath.includes('word/comments')) return CONTENT_TYPES.COMMENTS;
  if (partPath.includes('word/footnotes')) return CONTENT_TYPES.FOOTNOTES;
  if (partPath.includes('word/endnotes')) return CONTENT_TYPES.ENDNOTES;
  if (partPath.includes('word/theme')) return CONTENT_TYPES.WORD_THEME;
  if (partPath.includes('word/fontTable')) return CONTENT_TYPES.FONT_TABLE;
  if (partPath.includes('docProps/core')) return CONTENT_TYPES.CORE_PROPERTIES;
  if (partPath.includes('docProps/app')) return CONTENT_TYPES.APP_PROPERTIES;

  return 'application/octet-stream';
}

/**
 * Is part an XML file?
 */
export function isXmlPart(partPath: string): boolean {
  return (
    partPath.endsWith('.xml') ||
    partPath.endsWith('.rels') ||
    getContentType(partPath).includes('+xml')
  );
}

/**
 * Generate new unique relationship ID
 */
export function generateRelId(existingIds: string[]): string {
  let id = 1;
  const usedNumbers = new Set<number>();

  existingIds.forEach((rId) => {
    const match = rId.match(/^rId(\d+)$/);
    if (match) {
      usedNumbers.add(parseInt(match[1], 10));
    }
  });

  while (usedNumbers.has(id)) {
    id++;
  }

  return `rId${id}`;
}
