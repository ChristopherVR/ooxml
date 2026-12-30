#!/usr/bin/env node
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { parseAutomationArgs } from 'ooxml-core/automation/node';
import { createServer } from './index.js';

const options = parseAutomationArgs(process.argv.slice(2));
if (!options.rootDir)
	process.stderr.write('visio-viewer-mcp: no --root given; using the current working directory\n');
const server = createServer(options);
await server.connect(new StdioServerTransport());
