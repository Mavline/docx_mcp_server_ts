/**
 * Document store with LRU cache for parts
 */

import { randomUUID } from 'crypto';
import JSZip from 'jszip';
import { LRUCache } from 'lru-cache';
import { readAllParts, readPart, writePart, listParts, getContentType } from '../ooxml/parts';
import { parseXmlString, serializeXmlNode } from '../ooxml/xmlParser';
import { STANDARD_PARTS } from '../ooxml/namespaces';
import { DocxException, ErrorCode } from '../errors';
import { logger } from '../logger';
import type { OpenDocument, CachedPart } from './types';
import type { XMLDocument } from '../ooxml/dom';

const MAX_PART_CACHE_SIZE = 50; // Max parts per document
const MAX_PART_SIZE_BYTES = 10 * 1024 * 1024; // 10MB per part
const MAX_TOTAL_SIZE = 100 * 1024 * 1024; // 100MB total

export class DocumentStore {
  private documents = new Map<string, OpenDocument>();
  private partCache: LRUCache<string, CachedPart>;

  constructor() {
    this.partCache = new LRUCache<string, CachedPart>({
      max: MAX_PART_CACHE_SIZE * 10, // Global cache for all documents
      maxSize: MAX_TOTAL_SIZE,
      sizeCalculation: (part) => (part.xml?.length || part.buffer?.length || 0),
    });
  }

  /**
   * Open a DOCX document from buffer
   */
  async openDocument(docxBuffer: Buffer): Promise<string> {
    if (docxBuffer.length > MAX_TOTAL_SIZE) {
      throw new DocxException(
        ErrorCode.FILE_TOO_LARGE,
        `Document exceeds maximum size of ${MAX_TOTAL_SIZE / 1024 / 1024}MB`
      );
    }

    try {
      const zip = await JSZip.loadAsync(docxBuffer);
      const docId = randomUUID();

      const doc: OpenDocument = {
        id: docId,
        zip,
        buffer: docxBuffer,
        parts: new Map(),
        dirty: false,
        lastAccess: Date.now(),
      };

      this.documents.set(docId, doc);
      logger.info('Document opened', { docId });

      return docId;
    } catch (error) {
      throw new DocxException(
        ErrorCode.INVALID_DOCX,
        'Failed to open DOCX file',
        {},
        error as Error
      );
    }
  }

  /**
   * Close a document
   */
  closeDocument(docId: string): void {
    this.documents.delete(docId);
    logger.info('Document closed', { docId });
  }

  /**
   * Get open document
   */
  getDocument(docId: string): OpenDocument {
    const doc = this.documents.get(docId);
    if (!doc) {
      throw new DocxException(
        ErrorCode.DOCUMENT_NOT_FOUND,
        `Document not found: ${docId}`
      );
    }
    doc.lastAccess = Date.now();
    return doc;
  }

  /**
   * List all open documents
   */
  listDocuments(): string[] {
    return Array.from(this.documents.keys());
  }

  /**
   * Get part from document (with caching)
   */
  async getPart(docId: string, partPath: string): Promise<string> {
    const doc = this.getDocument(docId);
    const cacheKey = `${docId}:${partPath}`;

    // Check cache
    let cached = this.partCache.get(cacheKey);
    if (cached && cached.xml) {
      cached.lastAccess = Date.now();
      return cached.xml;
    }

    // Read from ZIP
    try {
      const xml = await readPart(doc.zip, partPath);

      // Cache it
      const part: CachedPart = {
        path: partPath,
        xml,
        dirty: false,
        lastAccess: Date.now(),
      };

      this.partCache.set(cacheKey, part);
      doc.parts.set(partPath, part);

      return xml;
    } catch (error) {
      throw new DocxException(
        ErrorCode.PART_NOT_FOUND,
        `Failed to read part: ${partPath}`,
        {},
        error as Error
      );
    }
  }

  /**
   * Get part as DOM
   */
  async getPartAsDOM(docId: string, partPath: string): Promise<XMLDocument> {
    const xml = await this.getPart(docId, partPath);
    return parseXmlString(xml);
  }

  /**
   * Set part content
   */
  async setPart(docId: string, partPath: string, xml: string): Promise<void> {
    const doc = this.getDocument(docId);
    const cacheKey = `${docId}:${partPath}`;

    // Update cache
    let part = this.partCache.get(cacheKey);
    if (!part) {
      part = {
        path: partPath,
        dirty: true,
        lastAccess: Date.now(),
        xml,
      };
    } else {
      part.xml = xml;
      part.dirty = true;
      part.lastAccess = Date.now();
    }

    this.partCache.set(cacheKey, part);
    doc.parts.set(partPath, part);
    doc.dirty = true;

    logger.debug('Part updated', { partPath, docId });
  }

  /**
   * Save document to buffer
   */
  async saveDocument(docId: string): Promise<Buffer> {
    const doc = this.getDocument(docId);

    // Write all dirty parts back to ZIP
    for (const [partPath, part] of doc.parts) {
      if (part.dirty && part.xml) {
        await writePart(doc.zip, partPath, part.xml);
        part.dirty = false;
      }
    }

    // Generate ZIP buffer
    const buffer = await doc.zip.generateAsync({ type: 'nodebuffer' });
    doc.buffer = buffer;
    doc.dirty = false;

    logger.info('Document saved', { docId, size: buffer.length });

    return buffer;
  }

  /**
   * List parts in document
   */
  async listDocumentParts(docId: string): Promise<string[]> {
    const doc = this.getDocument(docId);
    return listParts(doc.zip);
  }

  /**
   * Clear cache for a document
   */
  clearDocumentCache(docId: string): void {
    const doc = this.getDocument(docId);

    // Remove all cached parts for this document
    const keysToDelete: string[] = [];
    for (const key of this.partCache.keys()) {
      if (key.startsWith(`${docId}:`)) {
        keysToDelete.push(key);
      }
    }

    keysToDelete.forEach((key) => this.partCache.delete(key));
    logger.debug('Document cache cleared', { docId });
  }

  /**
   * Get document statistics
   */
  getDocumentStats(docId: string): {
    partCount: number;
    cachedParts: number;
    dirty: boolean;
  } {
    const doc = this.getDocument(docId);

    let cachedCount = 0;
    for (const key of this.partCache.keys()) {
      if (key.startsWith(`${docId}:`)) {
        cachedCount++;
      }
    }

    return {
      partCount: doc.parts.size,
      cachedParts: cachedCount,
      dirty: doc.dirty,
    };
  }

  /**
   * Get store statistics
   */
  getStoreStats(): {
    documentCount: number;
    cachedParts: number;
    cacheSize: number;
  } {
    return {
      documentCount: this.documents.size,
      cachedParts: this.partCache.size,
      cacheSize: this.partCache.calculatedSize || 0,
    };
  }

  /**
   * Close all documents
   */
  closeAll(): void {
    this.documents.clear();
    this.partCache.clear();
    logger.info('All documents closed');
  }
}

// Singleton instance
export const docStore = new DocumentStore();
