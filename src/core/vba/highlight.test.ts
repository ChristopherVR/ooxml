import { describe, expect, it } from 'vitest';
import { highlightVbaCode } from './highlight';

describe('highlightVbaCode', () => {
	it('classifies keywords, strings and comments with source offsets', () => {
		const source = 'Sub A() \' note\r\n    MsgBox "Hi"\r\nEnd Sub';
		const ranges = highlightVbaCode(source);
		const text = (kind: string) =>
			ranges.filter((r) => r.kind === kind).map((r) => source.slice(r.start, r.end));
		expect(text('keyword')).toContain('Sub');
		expect(text('string')).toEqual(['"Hi"']);
		expect(text('comment')[0]).toContain('note');
	});

	it('never throws on bad code', () => {
		expect(() => highlightVbaCode('Sub ¤¤¤ (((')).not.toThrow();
	});
});
