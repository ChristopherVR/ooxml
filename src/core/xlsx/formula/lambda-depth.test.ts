// The LAMBDA recursion limit recorded from Excel (scripts/office/xlsx/record-xlsx-lambda-recursion.ps1).
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { MAX_LAMBDA_DEPTH } from './evaluator';
import { book, engine, get } from './test-helpers';

const recorded = JSON.parse(
	readFileSync(
		fileURLToPath(new URL('./__fixtures__/excel-lambda-recursion.json', import.meta.url)),
		'utf8',
	),
) as Record<string, { maxDepth: number }>;

describe('LAMBDA recursion depth', () => {
	it('stops where the deepest Excel recursion stops', () => {
		// f(f,n) makes n + 1 nested calls; the engine uses the lowest of Excel's measured limits.
		const lowest = Math.min(...Object.values(recorded).map((r) => r.maxDepth + 1));
		expect(MAX_LAMBDA_DEPTH).toBe(lowest);
	});

	it('evaluates a recursion within the stack and ends a runaway one with #NUM!', () => {
		const wb = book({
			A1: '=LET(f,LAMBDA(f,n,IF(n=0,0,1+f(f,n-1))),f(f,200))',
			A2: '=LET(f,LAMBDA(f,n,IF(n=0,0,1+f(f,n-1))),f(f,100000))',
			A3: '=1+1',
		});
		engine(wb).recalculateAll();
		expect(get(wb, 'A1')).toBe(200);
		expect(get(wb, 'A2')).toEqual({ error: '#NUM!' });
		expect(get(wb, 'A3')).toBe(2);
	});
});
