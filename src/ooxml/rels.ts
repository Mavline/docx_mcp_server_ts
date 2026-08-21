/**
 * Relationship management for DOCX
 */

import { parseXmlString, serializeXmlNode } from './xmlParser';
import { selectAll, selectOne, createElement, setAttributes } from './dom';
import { NS } from './namespaces';
import { DocxException, ErrorCode } from '../errors';
import type { XMLElement, XMLDocument } from './dom';

export interface Relationship {
  id: string;
  type: string;
  target: string;
  targetMode?: string;
}

export interface RelationshipTarget {
  rId: string;
  type: string;
  target: string;
  targetMode?: string;
}

/**
 * Parse relationships XML
 */
export function parseRelationships(relsXml: string): Relationship[] {
  const doc = parseXmlString(relsXml);
  const rels: Relationship[] = [];

  const relationships = selectAll(doc, '//rels:Relationship', { rels: NS.RELS });

  relationships.forEach((rel) => {
    const elem = rel as XMLElement;
    const id = elem.getAttribute('Id') || '';
    const type = elem.getAttribute('Type') || '';
    const target = elem.getAttribute('Target') || '';
    const targetMode = elem.getAttribute('TargetMode');

    rels.push({ id, type, target, targetMode });
  });

  return rels;
}

/**
 * Serialize relationships to XML
 */
export function serializeRelationships(rels: Relationship[]): string {
  const doc = parseXmlString(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  );
  const root = doc.documentElement as XMLElement;

  rels.forEach((rel) => {
    const elem = createElement(doc, 'Relationship', NS.RELS);
    setAttributes(elem, {
      Id: rel.id,
      Type: rel.type,
      Target: rel.target,
      ...(rel.targetMode ? { TargetMode: rel.targetMode } : {}),
    });
    root.appendChild(elem);
  });

  return serializeXmlNode(doc);
}

/**
 * Add relationship
 */
export function addRelationship(
  relsXml: string,
  id: string,
  type: string,
  target: string,
  targetMode?: string
): string {
  const rels = parseRelationships(relsXml);

  // Check if relationship with this ID already exists
  if (rels.some((r) => r.id === id)) {
    throw new DocxException(
      ErrorCode.REL_CONFLICT,
      `Relationship with ID ${id} already exists`
    );
  }

  rels.push({ id, type, target, targetMode });
  return serializeRelationships(rels);
}

/**
 * Update relationship
 */
export function updateRelationship(
  relsXml: string,
  id: string,
  target: string,
  targetMode?: string
): string {
  const rels = parseRelationships(relsXml);
  const rel = rels.find((r) => r.id === id);

  if (!rel) {
    throw new DocxException(ErrorCode.REL_NOT_FOUND, `Relationship ${id} not found`);
  }

  rel.target = target;
  if (targetMode !== undefined) {
    rel.targetMode = targetMode;
  }

  return serializeRelationships(rels);
}

/**
 * Remove relationship
 */
export function removeRelationship(relsXml: string, id: string): string {
  const rels = parseRelationships(relsXml).filter((r) => r.id !== id);
  return serializeRelationships(rels);
}

/**
 * Get relationship by ID
 */
export function getRelationship(relsXml: string, id: string): Relationship | null {
  const rels = parseRelationships(relsXml);
  return rels.find((r) => r.id === id) || null;
}

/**
 * Get relationships by type
 */
export function getRelationshipsByType(relsXml: string, type: string): Relationship[] {
  const rels = parseRelationships(relsXml);
  return rels.filter((r) => r.type === type);
}

/**
 * Find all used relationship IDs
 */
export function getUsedRelIds(relsXml: string): string[] {
  const rels = parseRelationships(relsXml);
  return rels.map((r) => r.id);
}

/**
 * Generate next available relationship ID
 */
export function generateNextRelId(relsXml: string): string {
  const usedIds = getUsedRelIds(relsXml);
  let id = 1;
  const usedNumbers = new Set<number>();

  usedIds.forEach((rId) => {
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

/**
 * Get target path from relationship
 */
export function getRelativeTarget(fromPath: string, relTarget: string): string {
  if (relTarget.startsWith('http://') || relTarget.startsWith('https://') || relTarget.startsWith('mailto:')) {
    return relTarget;
  }

  const fromDir = fromPath.substring(0, fromPath.lastIndexOf('/'));

  // Resolve relative path
  let parts = fromDir.split('/').filter(Boolean);
  const targetParts = relTarget.split('/');

  for (const part of targetParts) {
    if (part === '..') {
      parts.pop();
    } else if (part !== '.') {
      parts.push(part);
    }
  }

  return parts.join('/');
}

/**
 * Get relative path from one part to another
 */
export function getRelativeRelationshipTarget(fromPartPath: string, toPartPath: string): string {
  const fromDir = fromPartPath.substring(0, fromPartPath.lastIndexOf('/') + 1);
  const toDir = toPartPath.substring(0, toPartPath.lastIndexOf('/') + 1);

  // If in same directory, just use filename
  if (fromDir === toDir) {
    return toPartPath.substring(toPartPath.lastIndexOf('/') + 1);
  }

  // Calculate relative path
  const fromParts = fromDir.split('/').filter(Boolean);
  const toParts = toPartPath.split('/').filter(Boolean);

  // Find common prefix
  let commonIndex = 0;
  for (let i = 0; i < Math.min(fromParts.length, toParts.length); i++) {
    if (fromParts[i] === toParts[i]) {
      commonIndex = i + 1;
    } else {
      break;
    }
  }

  // Build relative path
  const upCount = fromParts.length - commonIndex;
  const downPath = toParts.slice(commonIndex).join('/');

  const ups = Array(upCount).fill('..').join('/');
  return ups ? `${ups}/${downPath}` : downPath;
}

/**
 * Build absolute path from relative relationship target
 */
export function resolveRelativeTarget(fromPartPath: string, relativeTarget: string): string {
  // Handle absolute URLs and external references
  if (
    relativeTarget.startsWith('http://') ||
    relativeTarget.startsWith('https://') ||
    relativeTarget.startsWith('mailto:') ||
    relativeTarget.startsWith('/')
  ) {
    return relativeTarget;
  }

  const fromDir = fromPartPath.substring(0, fromPartPath.lastIndexOf('/'));
  const parts = [...fromDir.split('/').filter(Boolean)];

  const targetParts = relativeTarget.split('/');
  for (const part of targetParts) {
    if (part === '..') {
      parts.pop();
    } else if (part !== '.') {
      parts.push(part);
    }
  }

  return parts.join('/');
}
