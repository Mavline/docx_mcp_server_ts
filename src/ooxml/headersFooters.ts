/**
 * Headers and Footers operations for DOCX
 */

import { selectAll, selectOne } from './dom';
import { NS } from './namespaces';
import { DocxException, ErrorCode } from '../errors';
import type { XMLElement } from './dom';

export interface HeaderFooterInfo {
  part: string;
  type: 'header' | 'footer';
  sectionIndex: number;
  rId: string;
}

/**
 * Find headers in document.xml relationships
 */
export function getHeaderFooterRelationships(docRelsXml: string, type: 'header' | 'footer'): HeaderFooterInfo[] {
  const results: HeaderFooterInfo[] = [];

  const typeUrl =
    type === 'header'
      ? 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header'
      : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';

  const relRegex = /Type="([^"]*)"[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g;
  let match;

  let sectionIndex = 0;
  while ((match = relRegex.exec(docRelsXml)) !== null) {
    if (match[1] === typeUrl) {
      results.push({
        part: match[3],
        type,
        sectionIndex,
        rId: match[2],
      });
      sectionIndex++;
    }
  }

  return results;
}

/**
 * Check if element is header
 */
export function isHeader(element: XMLElement): boolean {
  return element.localName === 'hdr' && element.namespaceURI === NS.W;
}

/**
 * Check if element is footer
 */
export function isFooter(element: XMLElement): boolean {
  return element.localName === 'ftr' && element.namespaceURI === NS.W;
}

/**
 * Get all sections (sectPr elements)
 */
export function getSections(document: XMLElement): XMLElement[] {
  const sections: XMLElement[] = [];

  // Get from document properties
  const docPr = selectOne(document, '//w:body/w:p[last()]/w:pPr/w:sectPr', { w: NS.W });
  if (docPr) {
    sections.push(docPr as XMLElement);
  }

  // Get from other paragraphs
  const allSectPr = selectAll(document, '//w:sectPr', { w: NS.W });
  allSectPr.forEach((sect) => {
    if (!sections.includes(sect as XMLElement)) {
      sections.push(sect as XMLElement);
    }
  });

  return sections;
}

/**
 * Get header reference rId from section
 */
export function getHeaderRIdFromSection(section: XMLElement, headerType: 'default' | 'first' | 'even' = 'default'): string | null {
  const typeAttr = headerType === 'default' ? 'w:headerReference' : `w:${headerType}PgHdr`;

  let child = section.firstChild;
  while (child) {
    if (
      child.nodeType === 1 &&
      (child as XMLElement).localName === 'headerReference' &&
      (child as XMLElement).namespaceURI === NS.W
    ) {
      const type = (child as XMLElement).getAttribute('w:type') || 'default';
      if (
        (headerType === 'default' && type === 'default') ||
        (headerType === 'first' && type === 'first') ||
        (headerType === 'even' && type === 'even')
      ) {
        return (child as XMLElement).getAttribute(`${NS.R}:id`) || null;
      }
    }
    child = child.nextSibling;
  }

  return null;
}

/**
 * Get footer reference rId from section
 */
export function getFooterRIdFromSection(section: XMLElement, footerType: 'default' | 'first' | 'even' = 'default'): string | null {
  const typeAttr = footerType === 'default' ? 'w:footerReference' : `w:${footerType}PgFtr`;

  let child = section.firstChild;
  while (child) {
    if (
      child.nodeType === 1 &&
      (child as XMLElement).localName === 'footerReference' &&
      (child as XMLElement).namespaceURI === NS.W
    ) {
      const type = (child as XMLElement).getAttribute('w:type') || 'default';
      if (
        (footerType === 'default' && type === 'default') ||
        (footerType === 'first' && type === 'first') ||
        (footerType === 'even' && type === 'even')
      ) {
        return (child as XMLElement).getAttribute(`${NS.R}:id`) || null;
      }
    }
    child = child.nextSibling;
  }

  return null;
}

/**
 * Count headers/footers used
 */
export function countHeadersFooters(document: XMLElement, type: 'header' | 'footer'): number {
  const sections = getSections(document);
  const rIds = new Set<string>();

  sections.forEach((section) => {
    if (type === 'header') {
      const rId = getHeaderRIdFromSection(section);
      if (rId) rIds.add(rId);
    } else {
      const rId = getFooterRIdFromSection(section);
      if (rId) rIds.add(rId);
    }
  });

  return rIds.size;
}
