import type { Mark } from 'prosemirror-model';
import { runPropertiesMark } from '../../../docx/ui/run-extra-mark';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		// A character border's spacing was written into the span's style as it came from the page,
		// so text in its place added a declaration that loaded an address (js/xss-through-dom).
		name: 'run properties pasted from a page cannot add a declaration to the text',
		limits: { ms: 1500, heapMb: 128 },
		run() {
			const runProps = JSON.stringify({
				textBorder: { style: 'single', spacePoints: '0;background:url(https://tracker.test/p);' },
				fontSize: '1pt;background:url(https://tracker.test/p);',
				caps: true,
			});
			const attrs = runPropertiesMark.parseDOM?.[0]?.getAttrs?.({
				dataset: { runProps },
			} as unknown as HTMLElement & string);
			return runPropertiesMark.toDOM?.({ attrs } as unknown as Mark, true);
		},
		expected: [
			'span',
			{
				'data-run-props': '{"caps":true,"textBorder":{"style":"single"}}',
				style: 'text-transform:uppercase;border:0.5pt solid currentColor',
			},
			0,
		],
	},
];
