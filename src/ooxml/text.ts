/**
 * Text operations for DOCX - preserving run structure with diff-match-patch
 */

import { diff_match_patch } from 'diff-match-patch';
import { selectAll, selectOne, getTextContent, setTextContent, createElement } from './dom';
import { NS } from './namespaces';
import { DocxException, ErrorCode } from '../errors';
import type { XMLDocument, XMLElement } from './dom';

const dmp = new diff_match_patch();

export interface TextNode {
  path: string;
  text: string;
  runs: XMLElement[];
}

/**
 * Extract all text from document body
 */
export function getDocumentText(doc: XMLDocument): string {
  const body = selectOne(doc, '//w:body', { w: NS.W });
  if (!body) return '';

  const texts: string[] = [];
  const textElements = selectAll(body as XMLElement, './/w:t', { w: NS.W });

  textElements.forEach((elem) => {
    const text = elem.textContent || '';
    texts.push(text);
  });

  return texts.join('');
}

/**
 * Get text nodes grouped by paragraph/section
 */
export function getTextNodes(element: XMLElement, scope: string = 'all'): TextNode[] {
  const nodes: TextNode[] = [];

  const xpathMap: Record<string, string> = {
    document: '//w:p',
    headers: '//w:hdr//w:p',
    footers: '//w:ftr//w:p',
    all: '//w:p',
  };

  const xpath = xpathMap[scope] || xpathMap.all;

  try {
    // Using simple DOM navigation since we don't have easy XPath here
    const paragraphs = getAllParagraphs(element);

    paragraphs.forEach((para, idx) => {
      const textElems = getAllTextElements(para);
      if (textElems.length > 0) {
        const texts: string[] = [];
        textElems.forEach((t) => {
          texts.push(t.textContent || '');
        });
        nodes.push({
          path: `//w:p[${idx + 1}]`,
          text: texts.join(''),
          runs: textElems.map((t) => t.parentNode as XMLElement).filter(Boolean),
        });
      }
    });
  } catch (error) {
    console.error('Error getting text nodes:', error);
  }

  return nodes;
}

/**
 * Replace text preserving run structure using diff-match-patch
 */
export function replaceTextInElement(
  element: XMLElement,
  match: string,
  replacement: string,
  mode: 'literal' | 'regex' = 'literal'
): number {
  const currentText = getElementText(element);
  let replaced = 0;

  if (mode === 'regex') {
    const regex = new RegExp(match, 'g');
    if (regex.test(currentText)) {
      const newText = currentText.replace(regex, replacement);
      setElementTextPreserveRuns(element, newText);
      replaced = (currentText.match(regex) || []).length;
    }
  } else {
    // Literal replacement
    let newText = currentText;
    let count = 0;
    let lastIndex = 0;

    while (lastIndex < newText.length) {
      const index = newText.indexOf(match, lastIndex);
      if (index === -1) break;
      newText = newText.substring(0, index) + replacement + newText.substring(index + match.length);
      lastIndex = index + replacement.length;
      count++;
    }

    if (count > 0) {
      setElementTextPreserveRuns(element, newText);
      replaced = count;
    }
  }

  return replaced;
}

/**
 * Get element text content
 */
export function getElementText(element: XMLElement): string {
  const textElems = getAllTextElements(element);
  return textElems.map((t) => t.textContent || '').join('');
}

/**
 * Set element text while preserving run structure
 */
export function setElementTextPreserveRuns(element: XMLElement, newText: string): void {
  const currentText = getElementText(element);

  // Use diff-match-patch to find minimal changes
  const diffs = dmp.diff_main(currentText, newText);
  dmp.diff_cleanupSemantic(diffs);

  if (diffs.length === 1 && diffs[0][0] === 0) {
    // No changes
    return;
  }

  let pos = 0;
  const textElems = getAllTextElements(element);

  if (textElems.length === 0) {
    // No text elements, create one
    const run = createElement(element.ownerDocument!, 'r', NS.W);
    const text = createElement(element.ownerDocument!, 't', NS.W);
    text.setAttribute('xml:space', 'preserve');
    setTextContent(text, newText);
    run.appendChild(text);
    element.appendChild(run);
    return;
  }

  // Apply diffs to existing text elements
  diffs.forEach(([op, text]) => {
    if (op === 1) {
      // Insert
      if (pos < textElems.length) {
        // Insert into existing element
        const existing = textElems[pos].textContent || '';
        textElems[pos].textContent = text + existing;
        pos++;
      } else {
        // Create new run
        const run = createElement(element.ownerDocument!, 'r', NS.W);
        const textElem = createElement(element.ownerDocument!, 't', NS.W);
        textElem.setAttribute('xml:space', 'preserve');
        setTextContent(textElem, text);
        run.appendChild(textElem);
        element.appendChild(run);
        pos++;
      }
    } else if (op === 0) {
      // Keep
      pos += text.length;
    } else if (op === -1) {
      // Delete - skip in current text
      pos += text.length;
    }
  });
}

/**
 * Find text and return context
 */
export function findTextInElement(
  element: XMLElement,
  query: string,
  mode: 'literal' | 'regex' = 'literal',
  contextChars: number = 50
): Array<{ text: string; context: string; offset: number }> {
  const fullText = getElementText(element);
  const results: Array<{ text: string; context: string; offset: number }> = [];

  if (mode === 'regex') {
    try {
      const regex = new RegExp(query, 'g');
      let match;
      while ((match = regex.exec(fullText)) !== null) {
        const offset = match.index;
        const contextStart = Math.max(0, offset - contextChars);
        const contextEnd = Math.min(fullText.length, offset + match[0].length + contextChars);
        const context = fullText.substring(contextStart, contextEnd);

        results.push({
          text: match[0],
          context,
          offset,
        });
      }
    } catch (error) {
      console.error('Regex error:', error);
    }
  } else {
    // Literal search
    let offset = 0;
    while (offset < fullText.length) {
      const index = fullText.indexOf(query, offset);
      if (index === -1) break;

      const contextStart = Math.max(0, index - contextChars);
      const contextEnd = Math.min(fullText.length, index + query.length + contextChars);
      const context = fullText.substring(contextStart, contextEnd);

      results.push({
        text: query,
        context,
        offset: index,
      });

      offset = index + query.length;
    }
  }

  return results;
}

/**
 * Get all text elements in element tree
 */
function getAllTextElements(element: XMLElement): XMLElement[] {
  const result: XMLElement[] = [];

  function walk(el: XMLElement): void {
    if (el.localName === 't' && el.namespaceURI === NS.W) {
      result.push(el);
    }

    let child = el.firstChild;
    while (child) {
      if (child.nodeType === 1) {
        walk(child as XMLElement);
      }
      child = child.nextSibling;
    }
  }

  walk(element);
  return result;
}

/**
 * Get all paragraphs
 */
function getAllParagraphs(element: XMLElement): XMLElement[] {
  const result: XMLElement[] = [];

  function walk(el: XMLElement): void {
    if (el.localName === 'p' && el.namespaceURI === NS.W) {
      result.push(el);
    }

    let child = el.firstChild;
    while (child) {
      if (child.nodeType === 1) {
        walk(child as XMLElement);
      }
      child = child.nextSibling;
    }
  }

  walk(element);
  return result;
}

/**
 * Extract plain text from XML with preserving logical structure
 */
export function extractPlainText(element: XMLElement): string {
  const texts: string[] = [];

  function walk(el: XMLElement): void {
    if (el.nodeType === 3) {
      texts.push(el.textContent || '');
      return;
    }

    if (el.localName === 'p' && el.namespaceURI === NS.W) {
      let paraText = '';
      let child = el.firstChild;
      while (child) {
        if (child.nodeType === 3) {
          paraText += child.nodeValue || '';
        } else if (child.nodeType === 1) {
          paraText += extractPlainText(child as XMLElement);
        }
        child = child.nextSibling;
      }
      if (paraText) texts.push(paraText);
      texts.push('\n');
      return;
    }

    if (el.localName === 'tab' && el.namespaceURI === NS.W) {
      texts.push('\t');
      return;
    }

    if (el.localName === 'br' && el.namespaceURI === NS.W) {
      texts.push('\n');
      return;
    }

    let child = el.firstChild;
    while (child) {
      if (child.nodeType === 1) {
        walk(child as XMLElement);
      } else if (child.nodeType === 3) {
        texts.push(child.nodeValue || '');
      }
      child = child.nextSibling;
    }
  }

  walk(element);
  return texts.join('');
}
