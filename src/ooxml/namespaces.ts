/**
 * OOXML Namespaces and constants
 */

export const NS = {
  // Main Word Processing namespaces
  W: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  R: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',

  // Drawing and Shapes
  WP: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  WPS: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  WPG: 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
  A: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  PIC: 'http://schemas.openxmlformats.org/drawingml/2006/picture',

  // Relationships
  RELS: 'http://schemas.openxmlformats.org/package/2006/relationships',

  // Content Types
  CT: 'http://schemas.openxmlformats.org/package/2006/content-types',

  // Core Properties
  CP: 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
  CORE_PROPS: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
  DC: 'http://purl.org/dc/elements/1.1/',
  DCTERMS: 'http://purl.org/dc/terms/',
  DCMITYPE: 'http://purl.org/dc/dcmitype/',
  XSI: 'http://www.w3.org/2001/XMLSchema-instance',

  // VML (for legacy shapes and headers/footers)
  VML: 'urn:schemas-microsoft-com:vml',
  O: 'urn:schemas-microsoft-com:office:office',

  // Extended properties
  EXTENDED_PROPS: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
  V: 'urn:schemas-microsoft-com:vml',
};

export const NS_PREFIXES: Record<string, string> = {
  [NS.W]: 'w',
  [NS.R]: 'r',
  [NS.WP]: 'wp',
  [NS.WPS]: 'wps',
  [NS.WPG]: 'wpg',
  [NS.A]: 'a',
  [NS.PIC]: 'pic',
  [NS.RELS]: 'rels',
  [NS.CT]: 'ct',
  [NS.CP]: 'cp',
  [NS.CORE_PROPS]: 'cp',
  [NS.DC]: 'dc',
  [NS.DCTERMS]: 'dcterms',
  [NS.XSI]: 'xsi',
  [NS.VML]: 'v',
  [NS.O]: 'o',
  [NS.EXTENDED_PROPS]: 'ep',
};

export const PREFIX_NS: Record<string, string> = Object.fromEntries(
  Object.entries(NS_PREFIXES).map(([ns, prefix]) => [prefix, ns])
);

export interface NamespaceResolver {
  getNamespace(prefix: string): string | null;
  getPrefix(namespace: string): string;
}

export const createNamespaceResolver = (): NamespaceResolver => ({
  getNamespace: (prefix: string): string | null => PREFIX_NS[prefix] || null,
  getPrefix: (namespace: string): string => NS_PREFIXES[namespace] || '',
});

/**
 * Common XPath contexts for fontoxpath
 */
export const XPATH_NAMESPACES = {
  w: NS.W,
  r: NS.R,
  wp: NS.WP,
  wps: NS.WPS,
  wpg: NS.WPG,
  a: NS.A,
  pic: NS.PIC,
  v: NS.VML,
  o: NS.O,
  dc: NS.DC,
  dcterms: NS.DCTERMS,
  cp: NS.CORE_PROPS,
  xsi: NS.XSI,
  ep: NS.EXTENDED_PROPS,
};

/**
 * Standard DOCX content types for relationships
 */
export const CONTENT_TYPES = {
  DOCUMENT: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  STYLES: 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
  NUMBERING: 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
  HEADER: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  FOOTER: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
  FOOTNOTES: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
  ENDNOTES: 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
  COMMENTS: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
  SETTINGS: 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
  FONT_TABLE: 'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
  WORD_THEME: 'application/vnd.openxmlformats-officedocument.theme+xml',
  IMAGE_JPEG: 'image/jpeg',
  IMAGE_PNG: 'image/png',
  IMAGE_GIF: 'image/gif',
  IMAGE_BMP: 'image/bmp',
  IMAGE_TIFF: 'image/tiff',
  IMAGE_EMF: 'image/x-emf',
  IMAGE_WMF: 'image/x-wmf',
  IMAGE_SVG: 'image/svg+xml',
  CORE_PROPERTIES: 'application/vnd.openxmlformats-package.core-properties+xml',
  APP_PROPERTIES: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
};

/**
 * Standard DOCX part paths
 */
export const STANDARD_PARTS = {
  DOCUMENT: 'word/document.xml',
  STYLES: 'word/styles.xml',
  NUMBERING: 'word/numbering.xml',
  SETTINGS: 'word/settings.xml',
  FONT_TABLE: 'word/fontTable.xml',
  THEME: 'word/theme/theme1.xml',
  CORE_PROPERTIES: 'docProps/core.xml',
  APP_PROPERTIES: 'docProps/app.xml',
  RELATIONSHIPS: 'word/_rels/document.xml.rels',
  RELS: '_rels/.rels',
  CONTENT_TYPES: '[Content_Types].xml',
} as const;

export const MEDIA_DIR = 'word/media';
export const HEADERS_DIR = 'word';
export const FOOTERS_DIR = 'word';
export const COMMENTS_DIR = 'word';

export const EMU_PER_MM = 36000; // EMU = English Metric Unit, 914400 EMU = 1 inch
export const EMU_PER_INCH = 914400;
export const EMU_PER_TWIP = 20; // TWIP = 1/20 of a point
