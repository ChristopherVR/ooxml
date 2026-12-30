#!/usr/bin/env node
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { parseAutomationArgs } from 'ooxml-core/automation/node';

import { createServer } from './server';

const { rootDir, readOnly } = parseAutomationArgs(process.argv.slice(2));
void createServer({ ...(rootDir && { rootDir }), readOnly }).connect(new StdioServerTransport());
