#!/usr/bin/env node
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { parseAutomationArgs } from 'ooxml-core/automation/node';
import { createServer } from './index.js';

const options = parseAutomationArgs(process.argv.slice(2), true);
if (!options.rootDir)
	process.stderr.write('ooxml-mcp: no --root given; using the current working directory\n');
const server = await createServer({ ...options, rootDir: options.rootDir ?? process.cwd() });
await server.connect(new StdioServerTransport());
