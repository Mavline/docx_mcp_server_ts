/**
 * MCP Tool implementations for DOCX operations
 */

import {
  ListToolsRequestSchema,
  CallToolRequestSchema,
  ListToolsResultSchema,
  CallToolResultSchema,
} from '@modelcontextprotocol/sdk/types.js';
import { docStore } from '../store/docStore';
import { logger } from '../logger';

export function setupTools(server: any): void {
  // List of available tools
  const toolsList = [
    {
      name: 'docx.open',
      description: 'Open a DOCX document from file or buffer',
      inputSchema: {
        type: 'object' as const,
        properties: {
          path: { type: 'string', description: 'File path to DOCX document' },
          bufferBase64: { type: 'string', description: 'Base64-encoded DOCX file content' },
        },
      },
    },
    {
      name: 'docx.close',
      description: 'Close a DOCX document and free resources',
      inputSchema: {
        type: 'object' as const,
        properties: {
          docId: { type: 'string', description: 'Document ID returned from docx.open' },
        },
      },
    },
    {
      name: 'docx.save',
      description: 'Save a DOCX document to file or get as base64',
      inputSchema: {
        type: 'object' as const,
        properties: {
          docId: { type: 'string', description: 'Document ID' },
          path: { type: 'string', description: 'Optional file path to save to' },
          returnBase64: { type: 'boolean', description: 'Return document as base64' },
        },
      },
    },
    {
      name: 'docx.list_parts',
      description: 'List all parts (XML files) in a DOCX document',
      inputSchema: {
        type: 'object' as const,
        properties: {
          docId: { type: 'string', description: 'Document ID' },
        },
      },
    },
    {
      name: 'docx.part_read',
      description: 'Read a specific XML part from the document',
      inputSchema: {
        type: 'object' as const,
        properties: {
          docId: { type: 'string' },
          partPath: { type: 'string', description: 'Path like "word/document.xml"' },
        },
      },
    },
    {
      name: 'docx.part_write',
      description: 'Write/update a specific XML part in the document',
      inputSchema: {
        type: 'object' as const,
        properties: {
          docId: { type: 'string' },
          partPath: { type: 'string' },
          xml: { type: 'string', description: 'XML content' },
        },
      },
    },
    // Stub tools
    { name: 'docx.get_text', description: 'Get all text from document', inputSchema: { type: 'object' as const, properties: { docId: { type: 'string' } } } },
    { name: 'docx.replace_text', description: 'Replace text in document', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.find', description: 'Find text in document', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.tables_list', description: 'List all tables', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.table_edit', description: 'Edit table', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.sdt_get', description: 'Get SDT content', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.sdt_put', description: 'Set SDT content', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.images_list', description: 'List all images', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.image_add', description: 'Add image', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.image_update_position', description: 'Update image position', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.styles_get', description: 'Get styles', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.styles_set', description: 'Set styles', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.numbering_get', description: 'Get numbering', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.numbering_set', description: 'Set numbering', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.headers_footers_list', description: 'List headers/footers', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.headers_footers_get', description: 'Get header/footer', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.headers_footers_set', description: 'Set header/footer', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.comments_list', description: 'List comments', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.comments_add', description: 'Add comment', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.comments_delete', description: 'Delete comment', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.changes_accept_all', description: 'Accept all changes', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.metadata_get', description: 'Get metadata', inputSchema: { type: 'object' as const, properties: {} } },
    { name: 'docx.metadata_set', description: 'Set metadata', inputSchema: { type: 'object' as const, properties: {} } },
  ];

  // Handle tools/list requests
  server.setRequestHandler(ListToolsRequestSchema, async (request: any) => {
    logger.info('Handling tools/list request');
    return {
      tools: toolsList,
    };
  });

  // Handle tools/call requests
  server.setRequestHandler(CallToolRequestSchema, async (request: any) => {
    const toolName = request.params.name;
    const toolArgs = request.params.arguments;

    logger.info('Handling tool call', { tool: toolName });

    try {
      let result: any;

      if (toolName === 'docx.open') {
        let buffer: Buffer;
        if (toolArgs.bufferBase64) {
          buffer = Buffer.from(toolArgs.bufferBase64, 'base64');
        } else if (toolArgs.path) {
          const fs = await import('fs').then((m) => m.promises);
          buffer = await fs.readFile(toolArgs.path);
        } else {
          return {
            content: [{ type: 'text', text: 'Error: Either path or bufferBase64 must be provided' }],
            isError: true,
          };
        }

        const docId = await docStore.openDocument(buffer);
        const parts = await docStore.listDocumentParts(docId);

        result = {
          content: [{ type: 'text', text: JSON.stringify({ docId, parts, partCount: parts.length }) }],
        };
      } else if (toolName === 'docx.close') {
        docStore.closeDocument(toolArgs.docId);
        result = { content: [{ type: 'text', text: JSON.stringify({ ok: true }) }] };
      } else if (toolName === 'docx.save') {
        const buffer = await docStore.saveDocument(toolArgs.docId);

        if (toolArgs.path) {
          const fs = await import('fs').then((m) => m.promises);
          await fs.writeFile(toolArgs.path, buffer);
        }

        result = {
          content: [
            {
              type: 'text',
              text: JSON.stringify({
                size: buffer.length,
                bufferBase64: toolArgs.returnBase64 ? buffer.toString('base64') : undefined,
              }),
            },
          ],
        };
      } else if (toolName === 'docx.list_parts') {
        const parts = await docStore.listDocumentParts(toolArgs.docId);
        result = { content: [{ type: 'text', text: JSON.stringify({ parts }) }] };
      } else if (toolName === 'docx.part_read') {
        const xml = await docStore.getPart(toolArgs.docId, toolArgs.partPath);
        result = { content: [{ type: 'text', text: xml }] };
      } else if (toolName === 'docx.part_write') {
        await docStore.setPart(toolArgs.docId, toolArgs.partPath, toolArgs.xml);
        result = { content: [{ type: 'text', text: JSON.stringify({ ok: true }) }] };
      } else if (toolName === 'docx.get_text') {
        const xml = await docStore.getPart(toolArgs.docId, 'word/document.xml');
        const textNodes = xml.match(/<w:t[^>]*>([^<]*)<\/w:t>/g) || [];
        const text = textNodes.map((node: string) => {
          const match = node.match(/>([^<]*)<\/w:t>/);
          return match ? match[1] : '';
        }).join('');
        result = { content: [{ type: 'text', text: JSON.stringify({ text, charCount: text.length }) }] };
      } else if (toolName === 'docx.find') {
        const xml = await docStore.getPart(toolArgs.docId, 'word/document.xml');
        const searchText = toolArgs.match || '';
        const textNodes = xml.match(/<w:t[^>]*>([^<]*)<\/w:t>/g) || [];
        const fullText = textNodes.map((node: string) => {
          const match = node.match(/>([^<]*)<\/w:t>/);
          return match ? match[1] : '';
        }).join('');

        const hits = [];
        let index = 0;
        while ((index = fullText.indexOf(searchText, index)) !== -1) {
          const start = Math.max(0, index - 50);
          const end = Math.min(fullText.length, index + searchText.length + 50);
          hits.push({
            text: searchText,
            context: fullText.substring(start, end),
            offset: index
          });
          index += searchText.length;
        }
        result = { content: [{ type: 'text', text: JSON.stringify({ hits, totalMatches: hits.length }) }] };
      } else if (toolName === 'docx.replace_text') {
        const xml = await docStore.getPart(toolArgs.docId, 'word/document.xml');
        const match = toolArgs.match || '';
        const replace = toolArgs.replace || '';
        const mode = toolArgs.mode || 'literal';

        let newXml = xml;
        if (mode === 'literal') {
          const regex = new RegExp(match.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g');
          newXml = xml.replace(regex, replace);
        } else if (mode === 'regex') {
          newXml = xml.replace(new RegExp(match, 'g'), replace);
        }

        const replaced = (xml.match(new RegExp(match, 'g')) || []).length;
        await docStore.setPart(toolArgs.docId, 'word/document.xml', newXml);
        result = { content: [{ type: 'text', text: JSON.stringify({ replaced }) }] };
      } else {
        // Stub tools
        result = {
          content: [
            {
              type: 'text',
              text: JSON.stringify({ status: 'stub', message: 'Not yet implemented', tool: toolName }),
            },
          ],
        };
      }

      return result;
    } catch (error) {
      const msg = error instanceof Error ? error.message : String(error);
      logger.error(`Tool ${toolName} failed`, { error: msg });
      return {
        content: [{ type: 'text', text: `Error in ${toolName}: ${msg}` }],
        isError: true,
      };
    }
  });

  logger.info('MCP tools registered', { toolCount: toolsList.length });
}
