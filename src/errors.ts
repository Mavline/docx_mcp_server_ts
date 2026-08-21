/**
 * DOCX MCP Server - Error types and codes
 */

export enum ErrorCode {
  // File/IO errors
  FILE_NOT_FOUND = 'FILE_NOT_FOUND',
  INVALID_DOCX = 'INVALID_DOCX',
  FILE_TOO_LARGE = 'FILE_TOO_LARGE',
  SAVE_FAILED = 'SAVE_FAILED',

  // Document management
  DOCUMENT_NOT_FOUND = 'DOCUMENT_NOT_FOUND',
  DOCUMENT_ALREADY_OPEN = 'DOCUMENT_ALREADY_OPEN',

  // XML/OOXML errors
  PART_NOT_FOUND = 'PART_NOT_FOUND',
  INVALID_XML = 'INVALID_XML',
  XPATH_ERROR = 'XPATH_ERROR',
  NAMESPACE_ERROR = 'NAMESPACE_ERROR',

  // Operations
  OPERATION_FAILED = 'OPERATION_FAILED',
  INVALID_PARAMETERS = 'INVALID_PARAMETERS',
  NOT_IMPLEMENTED = 'NOT_IMPLEMENTED',

  // Relations
  REL_NOT_FOUND = 'REL_NOT_FOUND',
  REL_CONFLICT = 'REL_CONFLICT',

  // Content
  TABLE_NOT_FOUND = 'TABLE_NOT_FOUND',
  SDT_NOT_FOUND = 'SDT_NOT_FOUND',
  IMAGE_NOT_FOUND = 'IMAGE_NOT_FOUND',
  COMMENT_NOT_FOUND = 'COMMENT_NOT_FOUND',

  // Internal
  INTERNAL_ERROR = 'INTERNAL_ERROR',
}

export interface DocxError {
  code: ErrorCode;
  message: string;
  context?: Record<string, unknown>;
  originalError?: Error;
}

export class DocxException extends Error {
  public readonly code: ErrorCode;
  public readonly context: Record<string, unknown>;
  public readonly originalError?: Error;

  constructor(code: ErrorCode, message: string, context?: Record<string, unknown>, originalError?: Error) {
    super(message);
    this.code = code;
    this.context = context || {};
    this.originalError = originalError;
    Object.setPrototypeOf(this, DocxException.prototype);
  }

  toJSON(): DocxError {
    return {
      code: this.code,
      message: this.message,
      context: this.context,
      originalError: this.originalError ? new Error(this.originalError.message) : undefined,
    };
  }
}

export function assertNever(value: never, message: string = 'Unexpected value'): never {
  throw new DocxException(ErrorCode.INTERNAL_ERROR, `${message}: ${String(value)}`);
}
