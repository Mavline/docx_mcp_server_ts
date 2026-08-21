/**
 * EMU (English Metric Unit) conversion utilities
 * 914400 EMU = 1 inch
 * 914400 / 25.4 ≈ 36000 EMU = 1 mm
 */

const EMU_PER_INCH = 914400;
const EMU_PER_MM = 36000;
const MM_PER_INCH = 25.4;
const POINTS_PER_INCH = 72;
const EMU_PER_POINT = EMU_PER_INCH / POINTS_PER_INCH; // ~12700

export interface Size {
  width: number;
  height: number;
}

export interface SizeWithUnit extends Size {
  unit: 'mm' | 'inch' | 'point' | 'emu';
}

/**
 * Convert EMU to millimeters
 */
export function emuToMm(emu: number): number {
  return Math.round((emu / EMU_PER_MM) * 100) / 100;
}

/**
 * Convert millimeters to EMU
 */
export function mmToEmu(mm: number): number {
  return Math.round(mm * EMU_PER_MM);
}

/**
 * Convert EMU to inches
 */
export function emuToInch(emu: number): number {
  return Math.round((emu / EMU_PER_INCH) * 10000) / 10000;
}

/**
 * Convert inches to EMU
 */
export function inchToEmu(inch: number): number {
  return Math.round(inch * EMU_PER_INCH);
}

/**
 * Convert EMU to points
 */
export function emuToPoints(emu: number): number {
  return Math.round((emu / EMU_PER_POINT) * 100) / 100;
}

/**
 * Convert points to EMU
 */
export function pointsToEmu(points: number): number {
  return Math.round(points * EMU_PER_POINT);
}

/**
 * Convert centimeters to EMU
 */
export function cmToEmu(cm: number): number {
  return mmToEmu(cm * 10);
}

/**
 * Convert EMU to centimeters
 */
export function emuToCm(emu: number): number {
  return emuToMm(emu) / 10;
}

/**
 * Convert twips (1/20 of a point) to EMU
 */
export function twipsToEmu(twips: number): number {
  return Math.round((twips * EMU_PER_INCH) / (POINTS_PER_INCH * 20));
}

/**
 * Convert EMU to twips
 */
export function emuToTwips(emu: number): number {
  return Math.round((emu * POINTS_PER_INCH * 20) / EMU_PER_INCH);
}

/**
 * Scale EMU size by a factor
 */
export function scaleEmu(emu: number, factor: number): number {
  return Math.round(emu * factor);
}

/**
 * Aspect-ratio preserving resize
 */
export function resizePreserveAspectRatio(
  originalWidth: number,
  originalHeight: number,
  newWidth: number | undefined,
  newHeight: number | undefined
): { width: number; height: number } {
  if (!newWidth && !newHeight) {
    return { width: originalWidth, height: originalHeight };
  }

  const aspectRatio = originalWidth / originalHeight;

  if (newWidth && !newHeight) {
    return { width: newWidth, height: Math.round(newWidth / aspectRatio) };
  }

  if (newHeight && !newWidth) {
    return { width: Math.round(newHeight * aspectRatio), height: newHeight };
  }

  // Both provided - use width and recalculate height
  return { width: newWidth!, height: Math.round(newWidth! / aspectRatio) };
}

/**
 * Parse size specification with unit
 */
export function parseSize(value: string | number, defaultUnit: 'mm' | 'inch' | 'emu' = 'emu'): number {
  if (typeof value === 'number') {
    return value; // Assume EMU
  }

  const trimmed = String(value).toLowerCase().trim();

  if (trimmed.endsWith('mm')) {
    return mmToEmu(parseFloat(trimmed));
  }
  if (trimmed.endsWith('in')) {
    return inchToEmu(parseFloat(trimmed));
  }
  if (trimmed.endsWith('cm')) {
    return cmToEmu(parseFloat(trimmed));
  }
  if (trimmed.endsWith('pt')) {
    return pointsToEmu(parseFloat(trimmed));
  }
  if (trimmed.endsWith('twip')) {
    return twipsToEmu(parseFloat(trimmed));
  }

  const num = parseFloat(trimmed);
  if (isNaN(num)) {
    return 0;
  }

  // Apply default unit
  switch (defaultUnit) {
    case 'mm':
      return mmToEmu(num);
    case 'inch':
      return inchToEmu(num);
    case 'emu':
    default:
      return num;
  }
}

/**
 * Format EMU to readable string
 */
export function formatEmu(emu: number, precision: 'short' | 'long' = 'short'): string {
  const mm = emuToMm(emu);
  if (precision === 'short') {
    return `${mm.toFixed(1)}mm`;
  }
  const inch = emuToInch(emu);
  const points = emuToPoints(emu);
  return `${mm.toFixed(2)}mm (${inch.toFixed(3)}") (${points.toFixed(0)}pt)`;
}
