/**
 * Structured Data Tags (SDT) operations for DOCX
 */

import { selectAll, selectOne, serializeXmlNode } from './dom';
import { NS } from './namespaces';
import { DocxException, ErrorCode } from '../errors';
import { parseXmlString } from './xmlParser';
import { getElementText } from './text';
import type { XMLElement } from './dom';

export interface SdtInfo {
  tag: string;
  alias?: string;
  title?: string;
  placeholder?: string;
  element: XMLElement;
}

/**
 * Get all SDTs in element
 */
export function getAllSdts(element: XMLElement): SdtInfo[] {
  const sdts: SdtInfo[] = [];

  function walk(el: XMLElement): void {
    if (el.localName === 'sdt' && el.namespaceURI === NS.W) {
      const info = parseSdtInfo(el);
      if (info) {
        sdts.push(info);
      }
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
  return sdts;
}

/**
 * Find SDT by tag or alias
 */
export function findSdtByTagOrAlias(element: XMLElement, tagOrAlias: string): XMLElement | null {
  const sdts = getAllSdts(element);
  const sdt = sdts.find((s) => s.tag === tagOrAlias || s.alias === tagOrAlias);
  return sdt?.element || null;
}

/**
 * Get SDT content XML
 */
export function getSdtContent(sdt: XMLElement): string {
  const sdtContent = selectOne(sdt, './w:sdtContent', { w: NS.W });
  if (!sdtContent) {
    throw new DocxException(ErrorCode.SDT_NOT_FOUND, 'SDT content not found');
  }

  return serializeXmlNode(sdtContent);
}

/**
 * Get SDT text content
 */
export function getSdtText(sdt: XMLElement): string {
  const sdtContent = selectOne(sdt, './w:sdtContent', { w: NS.W });
  if (!sdtContent) {
    return '';
  }

  return getElementText(sdtContent as XMLElement);
}

/**
 * Set SDT content XML
 */
export function setSdtContent(sdt: XMLElement, xml: string): void {
  const sdtContent = selectOne(sdt, './w:sdtContent', { w: NS.W });
  if (!sdtContent) {
    throw new DocxException(ErrorCode.SDT_NOT_FOUND, 'SDT content not found');
  }

  try {
    const doc = parseXmlString(xml);
    const root = doc.documentElement;

    // Clear existing content
    while (sdtContent.firstChild) {
      sdtContent.removeChild(sdtContent.firstChild);
    }

    // Add new content
    let child = root.firstChild;
    while (child) {
      const cloned = child.cloneNode(true);
      sdtContent.appendChild(cloned);
      child = child.nextSibling;
    }
  } catch (error) {
    throw new DocxException(
      ErrorCode.INVALID_XML,
      'Invalid XML for SDT content',
      {},
      error as Error
    );
  }
}

/**
 * Parse SDT properties
 */
function parseSdtInfo(sdt: XMLElement): SdtInfo | null {
  const sdtPr = selectOne(sdt, './w:sdtPr', { w: NS.W });
  if (!sdtPr) {
    return null;
  }

  // Get tag
  const tagElem = selectOne(sdtPr as XMLElement, './w:tag', { w: NS.W });
  const tag = tagElem?.getAttribute('w:val') || '';

  // Get alias
  const aliasElem = selectOne(sdtPr as XMLElement, './w:alias', { w: NS.W });
  const alias = aliasElem?.getAttribute('w:val');

  // Get title
  const titleElem = selectOne(sdtPr as XMLElement, './w:title', { w: NS.W });
  const title = titleElem?.getAttribute('w:val');

  // Get placeholder
  const placeholderElem = selectOne(sdtPr as XMLElement, './w:placeholder', { w: NS.W });
  const placeholder = placeholderElem?.getAttribute('w:val');

  return { tag, alias, title, placeholder, element: sdt };
}

/**
 * Create SDT
 */
export function createSdt(
  doc: any,
  content: XMLElement,
  tag: string,
  alias?: string,
  title?: string
): XMLElement {
  const sdt = doc.createElement('w:sdt');
  sdt.setAttribute('xmlns:w', NS.W);

  // Create sdtPr
  const sdtPr = doc.createElement('w:sdtPr');
  const tagElem = doc.createElement('w:tag');
  tagElem.setAttribute('w:val', tag);
  sdtPr.appendChild(tagElem);

  if (alias) {
    const aliasElem = doc.createElement('w:alias');
    aliasElem.setAttribute('w:val', alias);
    sdtPr.appendChild(aliasElem);
  }

  if (title) {
    const titleElem = doc.createElement('w:title');
    titleElem.setAttribute('w:val', title);
    sdtPr.appendChild(titleElem);
  }

  sdt.appendChild(sdtPr);

  // Create sdtContent
  const sdtContent = doc.createElement('w:sdtContent');
  sdtContent.appendChild(content.cloneNode(true));
  sdt.appendChild(sdtContent);

  return sdt;
}
