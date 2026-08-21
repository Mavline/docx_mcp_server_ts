#!/usr/bin/env node

/**
 * DOCX MCP Server - Main entry point
 * Handles stdin/stdout communication with MCP clients
 */

import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';

import { docStore } from './store/docStore';
import { setupTools } from './mcp/tools';
import { logger } from './logger';

/**
 * Create and initialize the MCP server
 */
async function main(): Promise<void> {
  logger.info('Starting DOCX MCP Server');

  try {
    // Setup stdio transport first
    const transport = new StdioServerTransport();
    logger.info('Created stdio transport');

    // Create server with proper configuration
    const server = new Server(
      {
        name: 'docx-mcp-server',
        version: '1.0.0',
      },
      {
        capabilities: {
          tools: {},
        },
      } as any
    );

    logger.info('Created MCP server');

    // Setup tool handlers
    setupTools(server);
    logger.info('Registered MCP tools');

    logger.info('Connecting to client via stdio...');
    await server.connect(transport);
    logger.info('DOCX MCP Server connected and running');
  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error);
    logger.error('Server initialization failed', { error: msg });
    if (error instanceof Error) {
      logger.error('Stack:', { stack: error.stack });
    }
    process.exit(1);
  }
}

// Handle graceful shutdown
process.on('SIGINT', () => {
  logger.info('Shutting down gracefully...');
  docStore.closeAll();
  process.exit(0);
});

process.on('SIGTERM', () => {
  logger.info('Shutting down gracefully...');
  docStore.closeAll();
  process.exit(0);
});

// Run the server
main().catch((error) => {
  const msg = error instanceof Error ? error.message : String(error);
  logger.error('Fatal error', { error: msg });
  process.exit(1);
});
