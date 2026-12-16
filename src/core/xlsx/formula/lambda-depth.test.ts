// The LAMBDA recursion limit recorded from Excel (scripts/office/xlsx/record-xlsx-lambda-recursion.ps1).
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import type { Workbook } from '../model';
import { MAX_LAMBDA_DEPTH } from './evaluator';
import { book, engine, get } from './test-helpers';

const recorded = JSON.parse(
	readFileSync(
		fileURLToPath(new URL('./__fixtures__/excel-lambda-recursion.json', import.meta.url)),
		'utf8',
	),
) as Record<string, { maxDepth: number; firstError: number; okValue: string }>;

/** The recording's formulas, with `{0}` the depth. */
const SHAPES: Record<string, string> = {
	plain: 'LET(f,LAMBDA(f,n,IF(n=0,0,1+f(f,n-1))),f(f,{0}))',
	tail: 'LET(f,LAMBDA(f,n,IF(n=0,0,f(f,n-1))),f(f,{0}))',
	accumulator: 'LET(f,LAMBDA(f,n,a,IF(n=0,a,f(f,n-1,a+1))),f(f,{0},0))',
	named: 'LET(g,LAMBDA(g,n,IF(n<=1,1,n*0+g(g,n-1))),g(g,{0}))',
};

function calculated(cells: Record<string, `=${string}`>): Workbook {
	const wb = book(cells);
	engine(wb).recalculateAll();
	return wb;
}

describe('LAMBDA recursion depth', () => {
	it('stops where the deepest Excel recursion stops', () => {
		// f(f,n) makes n + 1 nested calls; the engine uses the lowest of Excel's measured limits.
		const lowest = Math.min(...Object.values(recorded).map((r) => r.maxDepth + 1));
		expect(MAX_LAMBDA_DEPTH).toBe(lowest);
	});

	it.each(['plain', 'accumulator', 'named'])(
		'reaches the depth Excel reaches for the %s recursion, then returns #NUM!',
		(name) => {
			const shape = SHAPES[name] as string;
			const { maxDepth, firstError, okValue } = recorded[name] as (typeof recorded)[string];
			const wb = calculated({
				A1: `=${shape.replace('{0}', String(maxDepth))}`,
				A2: `=${shape.replace('{0}', String(firstError))}`,
			});
			expect(String(get(wb, 'A1'))).toBe(okValue);
			expect(get(wb, 'A2')).toEqual({ error: '#NUM!' });
		},
	);

	it('ends a tail recursion at the same depth, below the deeper limit Excel has for it', () => {
		const wb = calculated({
			A1: `=${(SHAPES.tail as string).replace('{0}', String(MAX_LAMBDA_DEPTH - 1))}`,
			A2: `=${(SHAPES.tail as string).replace('{0}', String(MAX_LAMBDA_DEPTH))}`,
		});
		expect(get(wb, 'A1')).toBe(0);
		expect(get(wb, 'A2')).toEqual({ error: '#NUM!' });
	});

	it('evaluates deep recursion through LET, IFS, SWITCH, IFERROR and eager functions', () => {
		const wb = calculated({
			A1: '=LET(f,LAMBDA(f,n,LET(m,n-1,IFS(n=0,0,TRUE,SUM(1,f(f,m))))),f(f,3000))',
			A2: '=LET(f,LAMBDA(f,n,SWITCH(n,0,0,IFERROR(1/0,1)+f(f,n-1))),f(f,3000))',
			A3: '=LET(f,LAMBDA(f,n,IF(n=0,{1,2},f(f,n-1)*2)),SUM(f(f,10)))',
			A4: '=LET(f,LAMBDA(f,n,IF(n=0,1/0,f(f,n-1))),ISERROR(f(f,3000)))',
			A5: '=LET(f,LAMBDA(f,n,IF(AND(n>0,TRUE),-f(f,n-1)%,1)),f(f,3000)=1)',
		});
		expect(get(wb, 'A1')).toBe(3000);
		expect(get(wb, 'A2')).toBe(3000);
		expect(get(wb, 'A3')).toBe(3 * 1024);
		expect(get(wb, 'A4')).toBe(true);
		expect(get(wb, 'A5')).toBe(false);
	});

	it('evaluates a deep recursion through a LAMBDA defined name', () => {
		const wb = book({ A1: '=COUNTDOWN(3000)' });
		wb.definedNames.push({ name: 'COUNTDOWN', formula: 'LAMBDA(n,IF(n=0,0,1+COUNTDOWN(n-1)))' });
		engine(wb).recalculateAll();
		expect(get(wb, 'A1')).toBe(3000);
	});

	it('ends a runaway recursion with #NUM! and leaves the next formula unaffected', () => {
		const wb = calculated({
			A1: '=LET(f,LAMBDA(f,n,IF(n=0,0,1+f(f,n-1))),f(f,100000))',
			A2: '=LET(f,LAMBDA(f,n,IF(n=0,0,1+f(f,n-1))),f(f,200))',
			A3: '=1+1',
		});
		expect(get(wb, 'A1')).toEqual({ error: '#NUM!' });
		expect(get(wb, 'A2')).toBe(200);
		expect(get(wb, 'A3')).toBe(2);
	});
});
