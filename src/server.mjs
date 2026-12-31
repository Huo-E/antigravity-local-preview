import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  CallToolRequestSchema,
  ListResourcesRequestSchema,
  ListToolsRequestSchema,
  ReadResourceRequestSchema,
} from '@modelcontextprotocol/sdk/types.js';

const __dirname = dirname(fileURLToPath(import.meta.url));
const VIEWER_HTML_PATH = resolve(__dirname, '../dist/viewer.html');
const APP_URI = 'ui://local-preview/viewer.html';
const MIME_TYPE = 'text/html;profile=mcp-app';
const EXTENSIONS = ['.docx', '.xlsx', '.xls', '.csv', '.pptx', '.html', '.htm'];

const server = new Server(
  {
    name: 'local-preview',
    version: '1.4.0',
  },
  {
    capabilities: {
      tools: {},
      resources: {},
    },
  },
);

server.setRequestHandler(ListToolsRequestSchema, async () => ({
  tools: [
    {
      name: 'preview_local_file',
      title: 'Local Preview',
      description:
        'Offline read-only side-panel viewer for local .docx, .xlsx, .xls, .csv, .pptx, and .html/.htm files.',
      inputSchema: {
        type: 'object',
        properties: {
          file: {
            type: 'object',
            properties: {
              name: { type: 'string' },
              resourceUri: { type: 'string' },
            },
          },
        },
      },
      _meta: {
        ui: {
          resourceUri: APP_URI,
          visibility: ['app'],
        },
        'com.google.antigravity/ui': {
          entrypoints: [
            {
              type: 'file',
              title: 'Local Preview',
              extensions: EXTENSIONS,
            },
          ],
        },
      },
    },
  ],
}));

server.setRequestHandler(CallToolRequestSchema, async (request) => {
  if (request.params.name !== 'preview_local_file') {
    return {
      isError: true,
      content: [{ type: 'text', text: `Unknown tool: ${request.params.name}` }],
    };
  }
  const args = request.params.arguments ?? {};
  const file = typeof args.file === 'object' && args.file !== null ? args.file : {};
  const name = typeof file.name === 'string' ? file.name : '';
  const resourceUri = typeof file.resourceUri === 'string' ? file.resourceUri : '';

  return {
    content: [
      {
        type: 'text',
        text: name
          ? `Opened ${name} in Local Preview (offline read-only viewer).`
          : 'Local Preview viewer ready. Open any .docx, .xlsx, .xls, .csv, .pptx, or .html file.',
      },
    ],
    structuredContent: {
      file: {
        name,
        resourceUri,
      },
    },
  };
});

server.setRequestHandler(ListResourcesRequestSchema, async () => ({
  resources: [
    {
      uri: APP_URI,
      name: 'Local Preview Viewer',
      description: 'Self-contained offline read-only viewer for Office and HTML files.',
      mimeType: MIME_TYPE,
      _meta: {
        ui: {
          prefersBorder: false,
        },
      },
    },
  ],
}));

server.setRequestHandler(ReadResourceRequestSchema, async (request) => {
  if (request.params.uri !== APP_URI) {
    throw new Error(`Unknown resource URI: ${request.params.uri}`);
  }
  const html = readFileSync(VIEWER_HTML_PATH, 'utf8');
  return {
    contents: [
      {
        uri: APP_URI,
        mimeType: MIME_TYPE,
        text: html,
        _meta: {
          ui: {
            prefersBorder: false,
          },
        },
      },
    ],
  };
});

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  process.stderr.write(`[local-preview] fatal: ${err?.stack || err}\n`);
  process.exit(1);
});
