/**
 * Store types
 */

import type JSZip from 'jszip';
import type { XMLDocument } from '../ooxml/dom';

export interface CachedPart {
  path: string;
  xml?: string;
  buffer?: Buffer;
  dirty: boolean;
  lastAccess: number;
  dom?: XMLDocument;
}

export interface OpenDocument {
  id: string;
  filePath?: string;
  zip: JSZip;
  buffer: Buffer;
  parts: Map<string, CachedPart>;
  dirty: boolean;
  lastAccess: number;
}

export interface DocProperties {
  core?: Record<string, unknown>;
  app?: Record<string, unknown>;
}
