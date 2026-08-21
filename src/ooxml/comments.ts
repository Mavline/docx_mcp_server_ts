/**
 * Comments handling for DOCX
 */

import { selectAll, selectOne, getTextContent } from './dom';
import { NS } from './namespaces';
import { parseXmlString, serializeXmlNode } from './xmlParser';
import type { XMLElement, XMLDocument } from './dom';

export interface Comment {
  id: number;
  author?: string;
  date?: string;
  text: string;
  initials?: string;
}

/**
 * Parse comments from comments.xml
 */
export function parseComments(commentsXml: string): Comment[] {
  const comments: Comment[] = [];

  try {
    const doc = parseXmlString(commentsXml);
    const commentElems = selectAll(doc, '//w:comment', { w: NS.W });

    commentElems.forEach((elem) => {
      const id = parseInt((elem as XMLElement).getAttribute('w:id') || '0', 10);
      const author = (elem as XMLElement).getAttribute('w:author');
      const date = (elem as XMLElement).getAttribute('w:date');
      const initials = (elem as XMLElement).getAttribute('w:initials');

      // Extract text from paragraphs
      const paras = selectAll(elem, './/w:p', { w: NS.W });
      const texts: string[] = [];

      paras.forEach((para) => {
        const text = getTextContent(para as XMLElement);
        if (text.trim()) {
          texts.push(text);
        }
      });

      comments.push({
        id,
        author,
        date,
        text: texts.join('\n'),
        initials,
      });
    });
  } catch (error) {
    console.error('Error parsing comments:', error);
  }

  return comments;
}

/**
 * Add comment to comments.xml
 */
export function addComment(commentsXml: string, comment: Comment): string {
  try {
    const doc = parseXmlString(commentsXml);
    const root = doc.documentElement as XMLElement;

    // Find max ID
    const existing = selectAll(doc, '//w:comment', { w: NS.W });
    let maxId = 0;
    existing.forEach((elem) => {
      const id = parseInt((elem as XMLElement).getAttribute('w:id') || '0', 10);
      maxId = Math.max(maxId, id);
    });

    // Create comment element
    const commentElem = doc.createElementNS(NS.W, 'w:comment');
    commentElem.setAttribute('w:id', String(comment.id || maxId + 1));
    if (comment.author) {
      commentElem.setAttribute('w:author', comment.author);
    }
    if (comment.date) {
      commentElem.setAttribute('w:date', comment.date);
    }
    if (comment.initials) {
      commentElem.setAttribute('w:initials', comment.initials);
    }

    // Add paragraph with text
    const para = doc.createElementNS(NS.W, 'w:p');
    const run = doc.createElementNS(NS.W, 'w:r');
    const text = doc.createElementNS(NS.W, 'w:t');
    text.textContent = comment.text;
    run.appendChild(text);
    para.appendChild(run);
    commentElem.appendChild(para);

    root.appendChild(commentElem);

    return serializeXmlNode(doc);
  } catch (error) {
    console.error('Error adding comment:', error);
    return commentsXml;
  }
}

/**
 * Delete comment
 */
export function deleteComment(commentsXml: string, commentId: number): string {
  try {
    const doc = parseXmlString(commentsXml);
    const commentElem = selectOne(doc, `//w:comment[@w:id='${commentId}']`, { w: NS.W });

    if (commentElem) {
      if (commentElem.parentNode) {
        commentElem.parentNode.removeChild(commentElem);
      }
    }

    return serializeXmlNode(doc);
  } catch (error) {
    console.error('Error deleting comment:', error);
    return commentsXml;
  }
}

/**
 * Generate default comments.xml
 */
export function generateCommentsXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"
/>`;
}
