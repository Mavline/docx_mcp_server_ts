/**
 * Drawings and image handling for DOCX
 */

import { selectAll, selectOne, createElement, setAttributes } from './dom';
import { NS } from './namespaces';
import { emuToMm, mmToEmu, resizePreserveAspectRatio } from './emu';
import { DocxException, ErrorCode } from '../errors';
import type { XMLElement, XMLDocument } from './dom';

export interface ImageInfo {
  rId: string;
  partPath: string;
  element?: XMLElement;
  sizeEmu?: { cx: number; cy: number };
  position?: { xEmu: number; yEmu: number };
}

/**
 * Get all images in element
 */
export function getImages(element: XMLElement): ImageInfo[] {
  const images: ImageInfo[] = [];

  // Find inline shapes
  const inlineShapes = selectAll(element, './/wp:inline', { wp: NS.WP });
  inlineShapes.forEach((inline) => {
    const rId = getImageRIdFromInline(inline as XMLElement);
    if (rId) {
      const size = getInlineSize(inline as XMLElement);
      images.push({
        rId,
        partPath: '', // Will be resolved from relationships
        element: inline as XMLElement,
        sizeEmu: size,
      });
    }
  });

  // Find anchor shapes
  const anchorShapes = selectAll(element, './/wp:anchor', { wp: NS.WP });
  anchorShapes.forEach((anchor) => {
    const rId = getImageRIdFromAnchor(anchor as XMLElement);
    if (rId) {
      const size = getAnchorSize(anchor as XMLElement);
      const position = getAnchorPosition(anchor as XMLElement);
      images.push({
        rId,
        partPath: '',
        element: anchor as XMLElement,
        sizeEmu: size,
        position,
      });
    }
  });

  return images;
}

/**
 * Insert image inline (in paragraph)
 */
export function insertImageInline(
  para: XMLElement,
  rId: string,
  filename: string,
  widthEmu: number,
  heightEmu: number,
  altText?: string
): XMLElement {
  const doc = para.ownerDocument!;

  const run = createElement(doc, 'r', NS.W);
  const drawing = createElement(doc, 'drawing', NS.W);

  const inline = createInlineShape(doc, rId, filename, widthEmu, heightEmu, altText);
  drawing.appendChild(inline);
  run.appendChild(drawing);
  para.appendChild(run);

  return inline;
}

/**
 * Insert image as anchor (floating, positioned)
 */
export function insertImageAnchor(
  para: XMLElement,
  rId: string,
  filename: string,
  widthEmu: number,
  heightEmu: number,
  xEmu: number,
  yEmu: number,
  altText?: string
): XMLElement {
  const doc = para.ownerDocument!;

  const run = createElement(doc, 'r', NS.W);
  const drawing = createElement(doc, 'drawing', NS.W);

  const anchor = createAnchorShape(doc, rId, filename, widthEmu, heightEmu, xEmu, yEmu, altText);
  drawing.appendChild(anchor);
  run.appendChild(drawing);
  para.appendChild(run);

  return anchor;
}

/**
 * Update image size
 */
export function updateImageSize(image: ImageInfo, widthEmu?: number, heightEmu?: number): void {
  if (!image.element || !image.sizeEmu) return;

  const resized = resizePreserveAspectRatio(image.sizeEmu.cx, image.sizeEmu.cy, widthEmu, heightEmu);

  if (image.element.localName === 'inline') {
    setInlineSize(image.element as XMLElement, resized.width, resized.height);
  } else if (image.element.localName === 'anchor') {
    setAnchorSize(image.element as XMLElement, resized.width, resized.height);
  }

  image.sizeEmu = { cx: resized.width, cy: resized.height };
}

/**
 * Update image position (anchor only)
 */
export function updateImagePosition(image: ImageInfo, xEmu?: number, yEmu?: number): void {
  if (!image.element || image.element.localName !== 'anchor') return;

  if (xEmu !== undefined) {
    setAnchorPositionX(image.element as XMLElement, xEmu);
    image.position = image.position || { xEmu: 0, yEmu: 0 };
    image.position.xEmu = xEmu;
  }

  if (yEmu !== undefined) {
    setAnchorPositionY(image.element as XMLElement, yEmu);
    image.position = image.position || { xEmu: 0, yEmu: 0 };
    image.position.yEmu = yEmu;
  }
}

/**
 * Helper functions
 */

function createInlineShape(
  doc: XMLDocument,
  rId: string,
  filename: string,
  widthEmu: number,
  heightEmu: number,
  altText?: string
): XMLElement {
  const inline = createElement(doc, 'inline', NS.WP);
  setAttributes(inline, {
    distT: 0,
    distB: 0,
    distL: 114300,
    distR: 114300,
  });

  // Extent
  const extent = createElement(doc, 'extent', NS.WP);
  setAttributes(extent, { cx: widthEmu, cy: heightEmu });
  inline.appendChild(extent);

  // EffectExtent
  const effectExtent = createElement(doc, 'effectExtent', NS.WP);
  setAttributes(effectExtent, { l: 0, t: 0, r: 0, b: 0 });
  inline.appendChild(effectExtent);

  // DocPr
  const docPr = createElement(doc, 'docPr', NS.WP);
  setAttributes(docPr, { id: 1, name: filename });
  inline.appendChild(docPr);

  // cNvGraphicFramePr
  const cNvGraphicFramePr = createElement(doc, 'cNvGraphicFramePr', NS.WP);
  inline.appendChild(cNvGraphicFramePr);

  // Graphic
  const graphic = createElement(doc, 'graphic', NS.A);
  const graphicData = createElement(doc, 'graphicData', NS.A);
  setAttributes(graphicData, { uri: 'http://schemas.openxmlformats.org/drawingml/2006/picture' });

  const pic = createPictureElement(doc, rId, filename, widthEmu, heightEmu, altText);
  graphicData.appendChild(pic);
  graphic.appendChild(graphicData);
  inline.appendChild(graphic);

  return inline;
}

function createAnchorShape(
  doc: XMLDocument,
  rId: string,
  filename: string,
  widthEmu: number,
  heightEmu: number,
  xEmu: number,
  yEmu: number,
  altText?: string
): XMLElement {
  const anchor = createElement(doc, 'anchor', NS.WP);
  setAttributes(anchor, {
    distT: 0,
    distB: 0,
    distL: 114300,
    distR: 114300,
    simplePos: 0,
    relativeHeight: 251658240,
    behindDoc: 0,
    locked: 0,
    layoutInCell: 1,
    allowOverlap: 1,
  });

  // simplePos
  const simplePos = createElement(doc, 'simplePos', NS.WP);
  setAttributes(simplePos, { x: 0, y: 0 });
  anchor.appendChild(simplePos);

  // positionH
  const positionH = createElement(doc, 'positionH', NS.WP);
  setAttributes(positionH, { relativeFrom: 'column' });
  const posOffset = createElement(doc, 'posOffset', NS.WP);
  posOffset.textContent = String(xEmu);
  positionH.appendChild(posOffset);
  anchor.appendChild(positionH);

  // positionV
  const positionV = createElement(doc, 'positionV', NS.WP);
  setAttributes(positionV, { relativeFrom: 'paragraph' });
  const posOffsetV = createElement(doc, 'posOffset', NS.WP);
  posOffsetV.textContent = String(yEmu);
  positionV.appendChild(posOffsetV);
  anchor.appendChild(positionV);

  // Extent
  const extent = createElement(doc, 'extent', NS.WP);
  setAttributes(extent, { cx: widthEmu, cy: heightEmu });
  anchor.appendChild(extent);

  // EffectExtent
  const effectExtent = createElement(doc, 'effectExtent', NS.WP);
  setAttributes(effectExtent, { l: 0, t: 0, r: 0, b: 0 });
  anchor.appendChild(effectExtent);

  // WrapNone
  const wrapNone = createElement(doc, 'wrapNone', NS.WP);
  anchor.appendChild(wrapNone);

  // DocPr
  const docPr = createElement(doc, 'docPr', NS.WP);
  setAttributes(docPr, { id: 1, name: filename });
  anchor.appendChild(docPr);

  // cNvGraphicFramePr
  const cNvGraphicFramePr = createElement(doc, 'cNvGraphicFramePr', NS.WP);
  anchor.appendChild(cNvGraphicFramePr);

  // Graphic
  const graphic = createElement(doc, 'graphic', NS.A);
  const graphicData = createElement(doc, 'graphicData', NS.A);
  setAttributes(graphicData, { uri: 'http://schemas.openxmlformats.org/drawingml/2006/picture' });

  const pic = createPictureElement(doc, rId, filename, widthEmu, heightEmu, altText);
  graphicData.appendChild(pic);
  graphic.appendChild(graphicData);
  anchor.appendChild(graphic);

  return anchor;
}

function createPictureElement(
  doc: XMLDocument,
  rId: string,
  filename: string,
  widthEmu: number,
  heightEmu: number,
  altText?: string
): XMLElement {
  const pic = createElement(doc, 'pic', NS.PIC);

  // nvPicPr
  const nvPicPr = createElement(doc, 'nvPicPr', NS.PIC);
  const cNvPr = createElement(doc, 'cNvPr', NS.PIC);
  setAttributes(cNvPr, { id: 0, name: filename });
  nvPicPr.appendChild(cNvPr);

  const cNvPicPr = createElement(doc, 'cNvPicPr', NS.PIC);
  nvPicPr.appendChild(cNvPicPr);
  pic.appendChild(nvPicPr);

  // blipFill
  const blipFill = createElement(doc, 'blipFill', NS.PIC);
  const blip = createElement(doc, 'blip', NS.A);
  setAttributes(blip, { [`${NS.R}:embed`]: rId });
  blipFill.appendChild(blip);

  const stretch = createElement(doc, 'stretch', NS.PIC);
  const fillRect = createElement(doc, 'fillRect', NS.A);
  stretch.appendChild(fillRect);
  blipFill.appendChild(stretch);
  pic.appendChild(blipFill);

  // spPr
  const spPr = createElement(doc, 'spPr', NS.PIC);
  const xfrm = createElement(doc, 'xfrm', NS.A);
  const off = createElement(doc, 'off', NS.A);
  setAttributes(off, { x: 0, y: 0 });
  xfrm.appendChild(off);

  const ext = createElement(doc, 'ext', NS.A);
  setAttributes(ext, { cx: widthEmu, cy: heightEmu });
  xfrm.appendChild(ext);
  spPr.appendChild(xfrm);

  const prstGeom = createElement(doc, 'prstGeom', NS.A);
  setAttributes(prstGeom, { prst: 'rect' });
  const avLst = createElement(doc, 'avLst', NS.A);
  prstGeom.appendChild(avLst);
  spPr.appendChild(prstGeom);
  pic.appendChild(spPr);

  return pic;
}

function getImageRIdFromInline(inline: XMLElement): string | null {
  const blip = selectOne(inline, './/a:blip', { a: NS.A });
  if (!blip) return null;
  return blip.getAttribute(`${NS.R}:embed`) || null;
}

function getImageRIdFromAnchor(anchor: XMLElement): string | null {
  const blip = selectOne(anchor, './/a:blip', { a: NS.A });
  if (!blip) return null;
  return blip.getAttribute(`${NS.R}:embed`) || null;
}

function getInlineSize(inline: XMLElement): { cx: number; cy: number } | undefined {
  const extent = selectOne(inline, './wp:extent', { wp: NS.WP });
  if (!extent) return undefined;

  const cx = parseInt(extent.getAttribute('cx') || '0', 10);
  const cy = parseInt(extent.getAttribute('cy') || '0', 10);

  return { cx, cy };
}

function getAnchorSize(anchor: XMLElement): { cx: number; cy: number } | undefined {
  const extent = selectOne(anchor, './wp:extent', { wp: NS.WP });
  if (!extent) return undefined;

  const cx = parseInt(extent.getAttribute('cx') || '0', 10);
  const cy = parseInt(extent.getAttribute('cy') || '0', 10);

  return { cx, cy };
}

function getAnchorPosition(anchor: XMLElement): { xEmu: number; yEmu: number } | undefined {
  const posH = selectOne(anchor, './wp:positionH/wp:posOffset', { wp: NS.WP });
  const posV = selectOne(anchor, './wp:positionV/wp:posOffset', { wp: NS.WP });

  if (!posH || !posV) return undefined;

  const xEmu = parseInt(posH.textContent || '0', 10);
  const yEmu = parseInt(posV.textContent || '0', 10);

  return { xEmu, yEmu };
}

function setInlineSize(inline: XMLElement, widthEmu: number, heightEmu: number): void {
  const extent = selectOne(inline, './wp:extent', { wp: NS.WP });
  if (extent) {
    extent.setAttribute('cx', String(widthEmu));
    extent.setAttribute('cy', String(heightEmu));
  }
}

function setAnchorSize(anchor: XMLElement, widthEmu: number, heightEmu: number): void {
  const extent = selectOne(anchor, './wp:extent', { wp: NS.WP });
  if (extent) {
    extent.setAttribute('cx', String(widthEmu));
    extent.setAttribute('cy', String(heightEmu));
  }
}

function setAnchorPositionX(anchor: XMLElement, xEmu: number): void {
  const posOffset = selectOne(anchor, './wp:positionH/wp:posOffset', { wp: NS.WP });
  if (posOffset) {
    posOffset.textContent = String(xEmu);
  }
}

function setAnchorPositionY(anchor: XMLElement, yEmu: number): void {
  const posOffset = selectOne(anchor, './wp:positionV/wp:posOffset', { wp: NS.WP });
  if (posOffset) {
    posOffset.textContent = String(yEmu);
  }
}
