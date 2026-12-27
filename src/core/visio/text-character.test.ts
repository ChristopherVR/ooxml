import { expect, it } from 'vitest';
import type { Cells } from './sheet';
import { characterExtras } from './text-character';

const language = (value: string) =>
	characterExtras(new Map([['LangID', { value }]]) as unknown as Cells, () => {}).language;

it('reads Char.LangID as the tag Visio 16 saves and as the number of older files', () => {
	expect(['ja-JP', 'zh-cn', 'zh-HK', 'th-TH', 'en-US', '1041'].map(language)).toEqual([
		1041, 2052, 3076, 1054, 1033, 1041,
	]);
	expect(['xx-YY', '0', ''].map(language)).toEqual([undefined, undefined, undefined]);
});
