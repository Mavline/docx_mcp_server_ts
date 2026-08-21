/**
 * DOM utilities using @xmldom/xmldom and fontoxpath
 */

import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import * as fontoxpath from 'fontoxpath';
import { NS, XPATH_NAMESPACES, NS_PREFIXES } from './namespaces';

export type XMLDocument = any;
export type XMLElement = any;
export type XMLNode = any;

export interface XPathContext {
  namespaces?: Record<string, string>;
}

/**
 * Create a DOM parser with DOCX-friendly settings
 */
export function createDOMParser(): DOMParser {
  return new DOMParser({
    errorHandler: {
      warning: (): void => {}, // Suppress warnings
      error: (): void => {}, // Suppress errors to be more lenient
      fatalError: (msg: string): void => {
        console.error('Fatal XML error:', msg);
      },
    },
  });
}

/**
 * Parse XML string to DOM Document
 */
export function parseXmlString(xml: string): XMLDocument {
  const parser = createDOMParser();
  return parser.parseFromString(xml, 'text/xml');
}

/**
 * Serialize DOM Document/Element to string
 */
export function serializeXmlNode(node: XMLNode | XMLDocument): string {
  const serializer = new XMLSerializer();
  return serializer.serializeToString(node);
}

/**
 * Select first element matching XPath
 */
export function selectOne(
  node: XMLNode | XMLDocument,
  xpath: string,
  namespaces?: Record<string, string>
): XMLElement | null {
  const ns = namespaces || XPATH_NAMESPACES;
  try {
    const results = fontoxpath.evaluateXPathToNodes(xpath, node, {
      namespaceResolver: (prefix: string): string | null => {
        if (ns[prefix as keyof typeof ns]) {
          return ns[prefix as keyof typeof ns];
        }
        return null;
      },
    } as any) as XMLNode[];

    return (results.length > 0 ? results[0] : null) as XMLElement | null;
  } catch (error) {
    console.error('XPath error:', xpath, error);
    return null;
  }
}

/**
 * Select all elements matching XPath
 */
export function selectAll(
  node: XMLNode | XMLDocument,
  xpath: string,
  namespaces?: Record<string, string>
): XMLElement[] {
  const ns = namespaces || XPATH_NAMESPACES;
  try {
    return fontoxpath.evaluateXPathToNodes(xpath, node, {
      namespaceResolver: (prefix: string): string | null => {
        if (ns[prefix as keyof typeof ns]) {
          return ns[prefix as keyof typeof ns];
        }
        return null;
      },
    } as any) as XMLElement[];
  } catch (error) {
    console.error('XPath error:', xpath, error);
    return [];
  }
}

/**
 * Get element's text content (concatenate all text nodes)
 */
export function getTextContent(element: XMLElement): string {
  const texts: string[] = [];
  const walker = element.firstChild;
  if (!walker) return '';

  let current: XMLNode | null = element.firstChild;
  while (current) {
    if (current.nodeType === 3) {
      // TEXT_NODE
      texts.push(current.nodeValue || '');
    } else if (current.nodeType === 1) {
      // ELEMENT_NODE
      texts.push(getTextContent(current as XMLElement));
    }
    current = current.nextSibling;
  }
  return texts.join('');
}

/**
 * Set element's text content (replace all children with text node)
 */
export function setTextContent(element: XMLElement, text: string): void {
  while (element.firstChild) {
    element.removeChild(element.firstChild);
  }
  if (text) {
    element.appendChild(element.ownerDocument!.createTextNode(text));
  }
}

/**
 * Create element with namespace
 */
export function createElement(
  doc: XMLDocument,
  localName: string,
  namespace?: string
): XMLElement {
  if (namespace) {
    const prefix = NS_PREFIXES[namespace] || '';
    const tagName = prefix ? `${prefix}:${localName}` : localName;
    const elem = doc.createElementNS(namespace, tagName);
    return elem;
  }
  return doc.createElement(localName);
}

/**
 * Set attributes with namespace handling
 */
export function setAttributes(
  element: XMLElement,
  attrs: Record<string, string | number | boolean | undefined>
): void {
  Object.entries(attrs).forEach(([name, value]) => {
    if (value !== undefined && value !== null) {
      element.setAttribute(name, String(value));
    }
  });
}

/**
 * Get attribute value
 */
export function getAttribute(element: XMLElement, name: string, defaultValue?: string): string | undefined {
  const value = element.getAttribute(name);
  return value || defaultValue;
}

/**
 * Check if element has attribute
 */
export function hasAttribute(element: XMLElement, name: string): boolean {
  return element.hasAttribute(name);
}

/**
 * Get child element by tag name (considering namespaces)
 */
export function getChildByTagName(element: XMLElement, tagName: string, namespace?: string): XMLElement | null {
  let current = element.firstChild;
  while (current) {
    if (
      current.nodeType === 1 &&
      (current as XMLElement).localName === tagName &&
      (!namespace || (current as XMLElement).namespaceURI === namespace)
    ) {
      return current as XMLElement;
    }
    current = current.nextSibling;
  }
  return null;
}

/**
 * Get all child elements
 */
export function getChildren(element: XMLElement, namespace?: string): XMLElement[] {
  const children: XMLElement[] = [];
  let current = element.firstChild;
  while (current) {
    if (
      current.nodeType === 1 &&
      (!namespace || (current as XMLElement).namespaceURI === namespace)
    ) {
      children.push(current as XMLElement);
    }
    current = current.nextSibling;
  }
  return children;
}

/**
 * Get element's parent
 */
export function getParent(element: XMLElement): XMLElement | null {
  return (element.parentNode as XMLElement) || null;
}

/**
 * Create a deep clone of element
 */
export function cloneElement(element: XMLElement, deep: boolean = true): XMLElement {
  return element.cloneNode(deep) as XMLElement;
}

/**
 * Remove element from DOM
 */
export function removeElement(element: XMLElement): void {
  if (element.parentNode) {
    element.parentNode.removeChild(element);
  }
}

/**
 * Get element's index among siblings of same type
 */
export function getElementIndex(element: XMLElement): number {
  let index = 0;
  let current = element.previousSibling;
  while (current) {
    if (current.nodeType === 1 && (current as XMLElement).tagName === element.tagName) {
      index++;
    }
    current = current.previousSibling;
  }
  return index;
}

/**
 * Convert element to XPath string
 */
export function getElementXPath(element: XMLElement): string {
  const paths: string[] = [];
  let current: XMLNode | null = element;

  while (current && current.nodeType === 1) {
    const elem = current as XMLElement;
    const index = getElementIndex(elem) + 1;
    const tagName = elem.prefix ? `${elem.prefix}:${elem.localName}` : elem.localName;
    paths.unshift(`${tagName}[${index}]`);
    current = elem.parentNode;
  }

  return '/' + paths.join('/');
}

/**
 * Pretty print XML (with indentation)
 */
export function prettyPrintXml(xmlString: string, indent: string = '  '): string {
  const doc = parseXmlString(xmlString);
  return prettyPrintNode(doc.documentElement, 0, indent);
}

function prettyPrintNode(node: XMLNode | null, level: number, indent: string): string {
  if (!node) return '';

  if (node.nodeType === 3) {
    // TEXT_NODE
    const text = (node.nodeValue || '').trim();
    if (!text) return '';
    return `${indent.repeat(level)}${text}\n`;
  }

  if (node.nodeType !== 1) return '';

  const elem = node as XMLElement;
  const tagName = elem.prefix ? `${elem.prefix}:${elem.localName}` : elem.localName;
  let result = `${indent.repeat(level)}<${tagName}`;

  // Add attributes
  if (elem.attributes) {
    for (let i = 0; i < elem.attributes.length; i++) {
      const attr = elem.attributes[i];
      result += ` ${attr.name}="${attr.value}"`;
    }
  }

  // Check for children
  let hasElementChildren = false;
  let child = elem.firstChild;
  while (child) {
    if (child.nodeType === 1) {
      hasElementChildren = true;
      break;
    }
    child = child.nextSibling;
  }

  if (!elem.firstChild) {
    result += ' />\n';
  } else if (!hasElementChildren) {
    // Only text nodes
    result += '>';
    child = elem.firstChild;
    while (child) {
      if (child.nodeType === 3) {
        result += (child.nodeValue || '').trim();
      }
      child = child.nextSibling;
    }
    result += `</${tagName}>\n`;
  } else {
    result += '>\n';
    child = elem.firstChild;
    while (child) {
      result += prettyPrintNode(child, level + 1, indent);
      child = child.nextSibling;
    }
    result += `${indent.repeat(level)}</${tagName}>\n`;
  }

  return result;
}
