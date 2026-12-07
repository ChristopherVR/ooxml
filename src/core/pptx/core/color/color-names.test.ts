import { describe, expect, it } from 'vitest';
import { PptxColorTransformCodec } from '../core/builders/PptxColorTransformCodec';
import { PptxHandlerRuntime } from '../core/runtime/PptxHandlerRuntimeImplementation';
import { parseDrawingColor } from './color-utils';

// A preset, system or scheme colour name read from the file is looked up
// in a table of real colours; a name that is only a member of Object.prototype is an unknown name.
// The readers lowercase preset and scheme names, so only the all-lowercase members get through
// there (`constructor`, `__proto__`); the system colour name is not lowercased.
const NAMES = [
	'constructor',
	'__proto__',
	'Constructor',
	'__PROTO__',
	' constructor',
	'toString',
	'hasOwnProperty',
	'valueOf',
];

class Runtime extends PptxHandlerRuntime {
	public resolve(key: string) {
		return this.resolveThemeColor(key);
	}
	public parse(node: unknown) {
		return this.parseColor(node as never);
	}
	public setClrMap(map: Record<string, string>) {
		this.currentMasterClrMap = map;
	}
}

const runtime = (): Runtime => {
	const rt = new Runtime();
	(rt as unknown as { themeColorMap: Record<string, string> }).themeColorMap = {
		accent1: '#0070C0',
	};
	return rt;
};

describe('pptx colour names that are members of Object.prototype', () => {
	it('still resolves real names', () => {
		expect(parseDrawingColor({ 'a:prstClr': { '@_val': 'red' } } as never)).toBe('#FF0000');
		expect(parseDrawingColor({ 'a:schemeClr': { '@_val': 'accent1' } } as never)).toMatch(/^#/);
		expect(runtime().resolve('accent1')).toBe('#0070C0');
	});

	for (const name of NAMES) {
		it(`reads ${JSON.stringify(name)} like an unknown name`, () => {
			const rt = runtime();
			const codec = new PptxColorTransformCodec({ resolveThemeColor: () => undefined });
			for (const choice of ['a:prstClr', 'a:schemeClr', 'a:sysClr']) {
				const node = { [choice]: { '@_val': name } } as never;
				expect(parseDrawingColor(node), `parseDrawingColor ${choice}`).toBeUndefined();
				expect(codec.parseColor(node), `codec ${choice}`).toBeUndefined();
				expect(rt.parse(node), `runtime ${choice}`).toBeUndefined();
			}
			expect(rt.resolve(name)).toBeUndefined();
		});
	}

	it('does not follow a colour map entry that names a prototype member', () => {
		const rt = runtime();
		rt.setClrMap({ bg1: 'constructor' });
		expect(rt.resolve('bg1')).toBeUndefined();
	});
});
