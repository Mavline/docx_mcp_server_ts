/**
 * Table operations for DOCX
 */

import { selectAll, selectOne, createElement, setAttributes, getChildren, cloneElement, removeElement } from './dom';
import { NS } from './namespaces';
import { setElementTextPreserveRuns } from './text';
import { DocxException, ErrorCode } from '../errors';
import type { XMLElement, XMLDocument } from './dom';

export interface TableCell {
  row: number;
  col: number;
  text: string;
  vMerge?: 'restart' | 'continue';
  gridSpan?: number;
}

export interface TableInfo {
  tableXPath: string;
  rows: number;
  cols: number;
  cells: TableCell[];
}

/**
 * Get all tables in element
 */
export function getTables(element: XMLElement): XMLElement[] {
  const tables: XMLElement[] = [];

  function walk(el: XMLElement): void {
    if (el.localName === 'tbl' && el.namespaceURI === NS.W) {
      tables.push(el);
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
  return tables;
}

/**
 * Get table info
 */
export function getTableInfo(table: XMLElement): TableInfo {
  const rows = getTableRows(table);
  let maxCols = 0;
  const cells: TableCell[] = [];

  rows.forEach((row, rowIdx) => {
    const cellsInRow = getTableCells(row);
    let colIdx = 0;

    cellsInRow.forEach((cell) => {
      const text = getCellText(cell);
      const vMerge = getVMergeStatus(cell);
      const gridSpan = parseInt(cell.getAttribute('w:gridSpan') || '1', 10);

      cells.push({
        row: rowIdx,
        col: colIdx,
        text,
        ...(vMerge ? { vMerge } : {}),
        ...(gridSpan > 1 ? { gridSpan } : {}),
      });

      colIdx += gridSpan;
    });

    maxCols = Math.max(maxCols, colIdx);
  });

  return {
    tableXPath: getTableXPath(table),
    rows: rows.length,
    cols: maxCols,
    cells,
  };
}

/**
 * Set cell text
 */
export function setCellText(table: XMLElement, row: number, col: number, text: string): void {
  const rows = getTableRows(table);
  if (row >= rows.length) {
    throw new DocxException(
      ErrorCode.TABLE_NOT_FOUND,
      `Row ${row} out of bounds`
    );
  }

  const cells = getTableCells(rows[row]);
  if (col >= cells.length) {
    throw new DocxException(
      ErrorCode.TABLE_NOT_FOUND,
      `Column ${col} out of bounds`
    );
  }

  const cell = cells[col];
  const paragraphs = getParagraphsInCell(cell);

  if (paragraphs.length === 0) {
    // Create paragraph
    const para = createElement(table.ownerDocument!, 'p', NS.W);
    const run = createElement(table.ownerDocument!, 'r', NS.W);
    const textElem = createElement(table.ownerDocument!, 't', NS.W);
    textElem.setAttribute('xml:space', 'preserve');
    textElem.textContent = text;
    run.appendChild(textElem);
    para.appendChild(run);
    cell.appendChild(para);
  } else {
    // Replace text in first paragraph
    setElementTextPreserveRuns(paragraphs[0], text);
  }
}

/**
 * Insert row at position
 */
export function insertTableRow(table: XMLElement, position: number): void {
  const rows = getTableRows(table);
  if (position > rows.length) {
    throw new DocxException(ErrorCode.TABLE_NOT_FOUND, `Invalid row position: ${position}`);
  }

  // Get template row (clone from first row)
  if (rows.length === 0) {
    throw new DocxException(ErrorCode.TABLE_NOT_FOUND, 'Cannot insert row into empty table');
  }

  const templateRow = rows[0];
  const newRow = cloneElement(templateRow, true);

  // Clear cell content in new row
  const cells = getTableCells(newRow);
  cells.forEach((cell) => {
    while (cell.firstChild) {
      cell.removeChild(cell.firstChild);
    }
    // Add empty paragraph
    const para = createElement(table.ownerDocument!, 'p', NS.W);
    cell.appendChild(para);
  });

  // Insert new row
  if (position >= rows.length) {
    table.appendChild(newRow);
  } else {
    rows[position].parentNode?.insertBefore(newRow, rows[position]);
  }
}

/**
 * Delete row
 */
export function deleteTableRow(table: XMLElement, position: number): void {
  const rows = getTableRows(table);
  if (position >= rows.length) {
    throw new DocxException(ErrorCode.TABLE_NOT_FOUND, `Row ${position} out of bounds`);
  }

  removeElement(rows[position]);
}

/**
 * Insert column at position
 */
export function insertTableColumn(table: XMLElement, position: number): void {
  const rows = getTableRows(table);

  rows.forEach((row) => {
    const cells = getTableCells(row);
    if (position > cells.length) {
      throw new DocxException(ErrorCode.TABLE_NOT_FOUND, 'Invalid column position');
    }

    const templateCell = cells.length > 0 ? cells[0] : null;
    const newCell = templateCell ? cloneElement(templateCell, true) : createEmptyCell(table.ownerDocument!);

    // Clear content
    while (newCell.firstChild) {
      newCell.removeChild(newCell.firstChild);
    }
    const para = createElement(table.ownerDocument!, 'p', NS.W);
    newCell.appendChild(para);

    // Insert cell
    if (position >= cells.length) {
      row.appendChild(newCell);
    } else {
      cells[position].parentNode?.insertBefore(newCell, cells[position]);
    }
  });
}

/**
 * Delete column
 */
export function deleteTableColumn(table: XMLElement, position: number): void {
  const rows = getTableRows(table);

  rows.forEach((row) => {
    const cells = getTableCells(row);
    if (position < cells.length) {
      removeElement(cells[position]);
    }
  });
}

/**
 * Merge cells
 */
export function mergeCells(table: XMLElement, cells: Array<{ row: number; col: number }>): void {
  if (cells.length < 2) return;

  const rows = getTableRows(table);
  const sortedCells = [...cells].sort((a, b) => a.row - b.row || a.col - b.col);

  // First cell keeps content, others are marked for merge
  const firstCell = rows[sortedCells[0].row];
  const firstCellElem = getTableCells(firstCell)[sortedCells[0].col];

  let colSpan = 1;
  let rowSpan = 1;

  // Calculate spans
  const minRow = sortedCells[0].row;
  const maxRow = Math.max(...sortedCells.map((c) => c.row));
  const minCol = sortedCells[0].col;
  const maxCol = Math.max(...sortedCells.map((c) => c.col));

  rowSpan = maxRow - minRow + 1;
  colSpan = maxCol - minCol + 1;

  // Set gridSpan on first cell
  if (colSpan > 1) {
    firstCellElem.setAttribute('w:gridSpan', String(colSpan));
  }

  // Set vMerge on first cell
  if (rowSpan > 1) {
    const vMergeElem = createElement(table.ownerDocument!, 'vMerge', NS.W);
    vMergeElem.setAttribute('w:val', 'restart');
    const tcPr = getOrCreateTcPr(firstCellElem);
    tcPr.appendChild(vMergeElem);
  }

  // Mark other cells
  for (let r = minRow; r <= maxRow; r++) {
    for (let c = minCol; c <= maxCol; c++) {
      if (r === minRow && c === minCol) continue;

      const cell = getTableCells(rows[r])[c];
      if (!cell) continue;

      // Remove content
      while (cell.firstChild) {
        cell.removeChild(cell.firstChild);
      }

      // Add empty paragraph
      const para = createElement(table.ownerDocument!, 'p', NS.W);
      cell.appendChild(para);

      if (r > minRow) {
        // Add vMerge continue
        const vMergeElem = createElement(table.ownerDocument!, 'vMerge', NS.W);
        const tcPr = getOrCreateTcPr(cell);
        tcPr.appendChild(vMergeElem);
      }
    }
  }
}

/**
 * Split cell
 */
export function splitCell(table: XMLElement, row: number, col: number): void {
  const rows = getTableRows(table);
  if (row >= rows.length) {
    throw new DocxException(ErrorCode.TABLE_NOT_FOUND, `Row ${row} out of bounds`);
  }

  const cells = getTableCells(rows[row]);
  if (col >= cells.length) {
    throw new DocxException(ErrorCode.TABLE_NOT_FOUND, `Column ${col} out of bounds`);
  }

  const cell = cells[col];
  const gridSpan = parseInt(cell.getAttribute('w:gridSpan') || '1', 10);

  if (gridSpan <= 1) {
    return; // Can't split
  }

  // Reduce gridSpan
  cell.setAttribute('w:gridSpan', String(gridSpan - 1));

  // Create new cell
  const newCell = createEmptyCell(table.ownerDocument!);
  cell.parentNode?.insertBefore(newCell, cell.nextSibling);
}

/**
 * Helper functions
 */

function getTableRows(table: XMLElement): XMLElement[] {
  const rows: XMLElement[] = [];
  let child = table.firstChild;
  while (child) {
    if (child.nodeType === 1 && (child as XMLElement).localName === 'tr' && (child as XMLElement).namespaceURI === NS.W) {
      rows.push(child as XMLElement);
    }
    child = child.nextSibling;
  }
  return rows;
}

function getTableCells(row: XMLElement): XMLElement[] {
  const cells: XMLElement[] = [];
  let child = row.firstChild;
  while (child) {
    if (child.nodeType === 1 && (child as XMLElement).localName === 'tc' && (child as XMLElement).namespaceURI === NS.W) {
      cells.push(child as XMLElement);
    }
    child = child.nextSibling;
  }
  return cells;
}

function getParagraphsInCell(cell: XMLElement): XMLElement[] {
  const paras: XMLElement[] = [];
  let child = cell.firstChild;
  while (child) {
    if (child.nodeType === 1 && (child as XMLElement).localName === 'p' && (child as XMLElement).namespaceURI === NS.W) {
      paras.push(child as XMLElement);
    }
    child = child.nextSibling;
  }
  return paras;
}

function getCellText(cell: XMLElement): string {
  const paras = getParagraphsInCell(cell);
  const texts: string[] = [];
  paras.forEach((para) => {
    texts.push(getElementText(para));
  });
  return texts.join('\n');
}

function getVMergeStatus(cell: XMLElement): 'restart' | 'continue' | undefined {
  const tcPr = selectOne(cell as XMLElement, './w:tcPr', { w: NS.W });
  if (!tcPr) return undefined;

  const vMerge = selectOne(tcPr as XMLElement, './w:vMerge', { w: NS.W });
  if (!vMerge) return undefined;

  const val = vMerge.getAttribute('w:val');
  return val === 'continue' ? 'continue' : 'restart';
}

function getTableXPath(table: XMLElement): string {
  let index = 0;
  let current = table.previousSibling;
  while (current) {
    if (current.nodeType === 1 && (current as XMLElement).localName === 'tbl') {
      index++;
    }
    current = current.previousSibling;
  }
  return `//w:tbl[${index + 1}]`;
}

function createEmptyCell(doc: XMLDocument): XMLElement {
  const cell = createElement(doc, 'tc', NS.W);
  const para = createElement(doc, 'p', NS.W);
  cell.appendChild(para);
  return cell;
}

function getOrCreateTcPr(cell: XMLElement): XMLElement {
  let tcPr = selectOne(cell, './w:tcPr', { w: NS.W });
  if (!tcPr) {
    tcPr = createElement(cell.ownerDocument!, 'tcPr', NS.W);
    if (cell.firstChild) {
      cell.insertBefore(tcPr, cell.firstChild);
    } else {
      cell.appendChild(tcPr);
    }
  }
  return tcPr as XMLElement;
}

function getElementText(element: XMLElement): string {
  const texts: string[] = [];

  function walk(el: XMLElement): void {
    if (el.localName === 't' && el.namespaceURI === NS.W) {
      texts.push(el.textContent || '');
    } else {
      let child = el.firstChild;
      while (child) {
        if (child.nodeType === 1) {
          walk(child as XMLElement);
        }
        child = child.nextSibling;
      }
    }
  }

  walk(element);
  return texts.join('');
}
