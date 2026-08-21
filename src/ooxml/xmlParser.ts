/**
 * XML Parser using fast-xml-parser with order preservation
 */

import { XMLParser, XMLBuilder, X2jOptions } from 'fast-xml-parser';

export interface ParsedXmlNode {
  '#text'?: string;
  [key: string]: unknown;
}

/**
 * Parse XML string to JSON object preserving order and attributes
 * Used for lossless XML round-tripping
 */
export function parseXmlToJson(xml: string): Record<string, unknown> {
  const options: X2jOptions = {
    preserveOrder: true,
    ignoreAttributes: false,
    attributeNamePrefix: '@_',
    textNodeName: '#text',
    removeNSPrefix: false,
    parseTagValue: false,
    parseAttributeValue: false,
  };

  const parser = new XMLParser(options);
  return parser.parse(xml);
}

/**
 * Convert JSON object back to XML string preserving structure
 */
export function jsonToXmlString(json: Record<string, unknown>): string {
  const options = {
    preserveOrder: true,
    ignoreAttributes: false,
    attributeNamePrefix: '@_',
    textNodeName: '#text',
    removeNSPrefix: false,
    parseTagValue: false,
    parseAttributeValue: false,
    cdataTagName: '__cdata',
    cdataPositionChar: '\\\\',
  } as any;

  const builder = new XMLBuilder(options);
  return builder.build(json);
}

/**
 * Alias for jsonToXmlString for compatibility
 */
export function serializeXmlNode(node: any): string {
  if (typeof node === 'string') {
    return node;
  }
  if (node.documentElement) {
    return jsonToXmlString({ [node.documentElement.tagName]: {} });
  }
  return jsonToXmlString(node);
}

/**
 * Alias for parseXmlToJson for compatibility
 */
export function parseXmlString(xml: string): any {
  return parseXmlToJson(xml);
}

/**
 * Simple lossless XML round-trip (parse and serialize)
 */
export function roundTripXml(xml: string): string {
  const json = parseXmlToJson(xml);
  return jsonToXmlString(json);
}

/**
 * Fast XML format - adds minimal indentation
 */
export function formatXml(xml: string, indent: number = 2): string {
  const options: X2jOptions = {
    preserveOrder: true,
    ignoreAttributes: false,
    attributeNamePrefix: '@_',
    textNodeName: '#text',
    removeNSPrefix: false,
    parseTagValue: false,
    parseAttributeValue: false,
  };

  try {
    const parser = new XMLParser(options);
    const json = parser.parse(xml);

    const builderOptions = {
      preserveOrder: true,
      ignoreAttributes: false,
      attributeNamePrefix: '@_',
      textNodeName: '#text',
      removeNSPrefix: false,
      parseTagValue: false,
      parseAttributeValue: false,
      indentBy: ' '.repeat(indent),
    };

    const builder = new XMLBuilder(builderOptions as any);
    return builder.build(json);
  } catch (error) {
    // Return original if formatting fails
    return xml;
  }
}

/**
 * Extract namespace definitions from XML
 */
export function extractNamespaces(xml: string): Record<string, string> {
  const namespaces: Record<string, string> = {};
  const nsRegex = /xmlns(?::(\w+))?="([^"]+)"/g;
  let match;

  while ((match = nsRegex.exec(xml)) !== null) {
    const prefix = match[1] || '__default__';
    namespaces[prefix] = match[2];
  }

  return namespaces;
}

/**
 * Check if XML is valid (basic check)
 */
export function isValidXml(xml: string): boolean {
  try {
    const options: X2jOptions = {
      preserveOrder: true,
      ignoreAttributes: false,
      attributeNamePrefix: '@_',
      textNodeName: '#text',
    };
    const parser = new XMLParser(options);
    parser.parse(xml);
    return true;
  } catch {
    return false;
  }
}

/**
 * Get XML declaration
 */
export function getXmlDeclaration(xml: string): string | null {
  const match = xml.match(/^<\?xml\s+[^?]*\?>/);
  return match ? match[0] : null;
}

/**
 * Add or update XML declaration
 */
export function ensureXmlDeclaration(
  xml: string,
  version: string = '1.0',
  encoding: string = 'UTF-8',
  standalone?: boolean
): string {
  const declaration = `<?xml version="${version}" encoding="${encoding}"${standalone !== undefined ? ` standalone="${standalone ? 'yes' : 'no'}"` : ''}?>`;

  if (xml.startsWith('<?xml')) {
    // Replace existing declaration
    const match = xml.match(/^<\?xml\s+[^?]*\?>/);
    if (match) {
      return declaration + xml.slice(match[0].length);
    }
  }

  // Add new declaration
  return declaration + xml;
}

/**
 * Normalize XML whitespace
 */
export function normalizeXmlWhitespace(xml: string): string {
  // Remove unnecessary whitespace between tags
  return xml.replace(/>\s+</g, '><');
}

/**
 * Pretty-print XML with custom indentation
 */
export function prettyPrintXmlFxp(xml: string, indentSize: number = 2): string {
  try {
    const formatXmlRegex = /(<\/?\w[^>]*>)|\s+/g;
    let level = 0;
    const indent = ' '.repeat(indentSize);
    let formatted = '';
    let lastIndex = 0;

    xml.replace(formatXmlRegex, (match, tag, offset) => {
      if (tag) {
        if (lastIndex < offset) {
          const text = xml.substring(lastIndex, offset).trim();
          if (text) {
            formatted += text;
          }
        }

        const isClosing = tag.startsWith('</');
        const isSelfClosing = tag.endsWith('/>');

        if (isClosing) {
          level = Math.max(0, level - 1);
        }

        if (!formatted.endsWith('\n')) {
          formatted += '\n';
        }

        formatted += indent.repeat(level) + tag;

        if (!isSelfClosing && !isClosing) {
          level++;
        }
      } else if (!formatted.endsWith(' ')) {
        // Handle whitespace
      }

      lastIndex = offset + match.length;
      return match;
    });

    if (lastIndex < xml.length) {
      const remaining = xml.substring(lastIndex).trim();
      if (remaining) {
        formatted += '\n' + remaining;
      }
    }

    return formatted.trim();
  } catch {
    return xml;
  }
}
