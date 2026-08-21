/**
 * Track changes handling for DOCX
 */

import { selectAll, removeElement } from './dom';
import { NS } from './namespaces';
import { serializeXmlNode } from './xmlParser';
import type { XMLElement, XMLDocument } from './dom';

export interface ChangeInfo {
  type: 'insert' | 'delete';
  author?: string;
  date?: string;
}

/**
 * Find all inserted content (w:ins)
 */
export function getInsertedElements(element: XMLElement): XMLElement[] {
  return selectAll(element, './/w:ins', { w: NS.W }) as XMLElement[];
}

/**
 * Find all deleted content (w:del)
 */
export function getDeletedElements(element: XMLElement): XMLElement[] {
  return selectAll(element, './/w:del', { w: NS.W }) as XMLElement[];
}

/**
 * Accept all changes (remove tracking)
 * Deletes w:del sections and unwraps w:ins sections
 */
export function acceptAllChanges(doc: XMLDocument): { removedDel: number; flattenedIns: number } {
  let removedDel = 0;
  let flattenedIns = 0;

  // Remove all deleted content
  const deletedElems = selectAll(doc, '//w:del', { w: NS.W });
  deletedElems.forEach((elem) => {
    removeElement(elem as XMLElement);
    removedDel++;
  });

  // Unwrap inserted content
  const insertedElems = selectAll(doc, '//w:ins', { w: NS.W });
  insertedElems.forEach((elem) => {
    const parent = (elem as XMLElement).parentNode as XMLElement;
    if (parent) {
      let child = elem.firstChild;
      while (child) {
        const next = child.nextSibling;
        const cloned = child.cloneNode(true);
        parent.insertBefore(cloned, elem);
        child = next;
      }
      removeElement(elem as XMLElement);
      flattenedIns++;
    }
  });

  return { removedDel, flattenedIns };
}

/**
 * Reject all changes (remove inserted, keep deleted)
 */
export function rejectAllChanges(doc: XMLDocument): { removedIns: number; unmaskedDel: number } {
  let removedIns = 0;
  let unmaskedDel = 0;

  // Remove all inserted content
  const insertedElems = selectAll(doc, '//w:ins', { w: NS.W });
  insertedElems.forEach((elem) => {
    removeElement(elem as XMLElement);
    removedIns++;
  });

  // Unmask deleted content (remove w:del wrapper, keep content)
  const deletedElems = selectAll(doc, '//w:del', { w: NS.W });
  deletedElems.forEach((elem) => {
    const parent = (elem as XMLElement).parentNode as XMLElement;
    if (parent) {
      let child = elem.firstChild;
      while (child) {
        const next = child.nextSibling;
        const cloned = child.cloneNode(true);
        parent.insertBefore(cloned, elem);
        child = next;
      }
      removeElement(elem as XMLElement);
      unmaskedDel++;
    }
  });

  return { removedIns, unmaskedDel };
}

/**
 * Get change statistics
 */
export function getChangeStatistics(element: XMLElement): {
  insertedCount: number;
  deletedCount: number;
  hasChanges: boolean;
} {
  const insertedElems = getInsertedElements(element);
  const deletedElems = getDeletedElements(element);

  return {
    insertedCount: insertedElems.length,
    deletedCount: deletedElems.length,
    hasChanges: insertedElems.length > 0 || deletedElems.length > 0,
  };
}

/**
 * Accept specific insertion
 */
export function acceptInsertion(element: XMLElement): void {
  const parent = element.parentNode as XMLElement;
  if (!parent) return;

  // Move children out of w:ins wrapper
  let child = element.firstChild;
  while (child) {
    const next = child.nextSibling;
    const cloned = child.cloneNode(true);
    parent.insertBefore(cloned, element);
    child = next;
  }

  removeElement(element);
}

/**
 * Reject specific insertion
 */
export function rejectInsertion(element: XMLElement): void {
  removeElement(element);
}

/**
 * Accept specific deletion
 */
export function acceptDeletion(element: XMLElement): void {
  removeElement(element);
}

/**
 * Reject specific deletion
 */
export function rejectDeletion(element: XMLElement): void {
  const parent = element.parentNode as XMLElement;
  if (!parent) return;

  // Move children out of w:del wrapper
  let child = element.firstChild;
  while (child) {
    const next = child.nextSibling;
    const cloned = child.cloneNode(true);
    parent.insertBefore(cloned, element);
    child = next;
  }

  removeElement(element);
}
