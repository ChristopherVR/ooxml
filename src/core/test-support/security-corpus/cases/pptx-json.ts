import { deserializePptxFromJson } from '../../../pptx/converter/json/json-deserializer';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'a key such as __proto__ in a JSON deck stays an ordinary entry of the model',
		limits: { ms: 1500, heapMb: 96 },
		run() {
			const element =
				'{"type":"text","id":"1","textStyle":{"__proto__":{"hyperlink":"x"},"bold":true}}';
			const deck = deserializePptxFromJson(
				'{"format":"pptx-viewer-json","version":1,"presentation":{"width":1,"height":1},' +
					`"slides":[{"elements":[${element}]}]}`,
			);
			const [shape] = deck.slides[0]?.elements ?? [];
			const style = (shape as { textStyle?: object } | undefined)?.textStyle ?? {};
			const plain = Object.getPrototypeOf(style) === Object.prototype;
			return `${plain} ${'hyperlink' in style} ${Object.hasOwn(style, '__proto__')}`;
		},
		expected: 'true false true',
	},
];
