/**
 * DOCX MCP Server - Logger
 */

export enum LogLevel {
  DEBUG = 0,
  INFO = 1,
  WARN = 2,
  ERROR = 3,
}

export interface LogEntry {
  timestamp: string;
  level: string;
  message: string;
  context?: Record<string, unknown>;
}

class Logger {
  private minLevel: LogLevel = LogLevel.INFO;
  private enabled: boolean = true;

  constructor() {
    const env = process.env.LOG_LEVEL?.toUpperCase();
    if (env === 'DEBUG') this.minLevel = LogLevel.DEBUG;
    if (env === 'WARN') this.minLevel = LogLevel.WARN;
    if (env === 'ERROR') this.minLevel = LogLevel.ERROR;
  }

  private format(level: string, message: string, context?: Record<string, unknown>): string {
    const timestamp = new Date().toISOString();
    const ctx = context ? ` ${JSON.stringify(context)}` : '';
    return `[${timestamp}] ${level}: ${message}${ctx}`;
  }

  private log(level: LogLevel, levelName: string, message: string, context?: Record<string, unknown>): void {
    if (!this.enabled || level < this.minLevel) return;
    const formatted = this.format(levelName, message, context);
    console.error(formatted); // Use stderr for logs
  }

  debug(message: string, context?: Record<string, unknown>): void {
    this.log(LogLevel.DEBUG, 'DEBUG', message, context);
  }

  info(message: string, context?: Record<string, unknown>): void {
    this.log(LogLevel.INFO, 'INFO', message, context);
  }

  warn(message: string, context?: Record<string, unknown>): void {
    this.log(LogLevel.WARN, 'WARN', message, context);
  }

  error(message: string, context?: Record<string, unknown>): void {
    this.log(LogLevel.ERROR, 'ERROR', message, context);
  }

  disable(): void {
    this.enabled = false;
  }

  enable(): void {
    this.enabled = true;
  }

  setLevel(level: LogLevel): void {
    this.minLevel = level;
  }
}

export const logger = new Logger();
