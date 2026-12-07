import { describe, expect, it } from 'vitest';
import { PptxHandlerRuntime } from './PptxHandlerRuntimeImplementation';

// A name read from the file (scheme colour, dash, alignment, typeface token,
// chart element, slide part) is only ever a key of the runtime's lookup tables, never a member of
// Object.prototype, which would come back as a function or object where a string was expected.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];
// The readers that lowercase the name only reach the all-lowercase members.
const LOWER_NAMES = ['constructor', '__proto__'];

class Runtime extends PptxHandlerRuntime {
	public dash(value: unknown) {
		return this.normalizeStrokeDashType(value);
	}
	public chartScheme(node: unknown): string | undefined {
		return (
			this as unknown as { resolveChartSchemeColor: (n: unknown) => string | undefined }
		).resolveChartSchemeColor(node);
	}
	public chartType(plotArea: Record<string, unknown>) {
		return this.detectChartType(plotArea as never);
	}
	public smartArtScheme(node: unknown) {
		return this.resolveSmartArtSchemeColor(node as never);
	}
	public typeface(value: string) {
		return this.resolveThemeTypeface(value);
	}
	public connectorAlign(algn: string) {
		const txBody = {
			'a:p': {
				'a:pPr': { '@_algn': algn, 'a:defRPr': { '@_sz': '1800' } },
				'a:r': { 'a:t': 'x', 'a:rPr': { '@_sz': '1800' } },
			},
		};
		return JSON.stringify(this.parseConnectorTextBody(txBody as never));
	}
	public rewriteAlign(algn: string) {
		const txBody = {
			'a:p': { 'a:pPr': { '@_algn': algn }, 'a:r': { 'a:t': 'x', 'a:rPr': { '@_sz': '1800' } } },
		};
		return this.extractTextSegmentsFromTxBodyForRewrite(txBody as never, undefined)[0]?.style.align;
	}
}

const runtime = (): Runtime => {
	const rt = new Runtime();
	(rt as unknown as { themeColorMap: Record<string, string> }).themeColorMap = {
		accent1: '0070C0',
	};
	(rt as unknown as { themeFontMap: Record<string, string> }).themeFontMap = {
		minor: 'Calibri',
	};
	return rt;
};

describe('pptx runtime names that are members of Object.prototype', () => {
	it('still resolves real names', () => {
		const rt = runtime();
		expect(rt.dash('lgDash')).toBe('lgDash');
		expect(rt.chartScheme('accent1')).toBe('#0070C0');
		expect(rt.smartArtScheme({ '@_val': 'accent1' })).toBe('#0070C0');
		expect(rt.typeface('+minor')).toBe('Calibri');
		expect(rt.rewriteAlign('r')).toBe('right');
		expect(rt.chartType({ 'c:barChart': {} })).toBe('bar');
	});

	for (const name of NAMES) {
		describe(JSON.stringify(name), () => {
			it('is an unknown stroke dash', () => {
				expect(runtime().dash(name)).toBeUndefined();
			});

			it('is an unknown chart scheme colour', () => {
				const rt = runtime();
				expect(rt.chartScheme(name)).toBeUndefined();
				expect(rt.chartScheme({ '@_val': name })).toBeUndefined();
			});

			it('is an unknown SmartArt scheme colour', () => {
				expect(runtime().smartArtScheme({ '@_val': name })).toBeUndefined();
			});

			it('is not a chart element', () => {
				const rt = runtime();
				const unknown = rt.chartType({ 'c:notAChart': {} });
				expect(rt.chartType({ [`c:${name}`]: {} })).toBe(unknown);
				expect(rt.chartType({ [`c:${name}`]: {}, 'c:barChart': {} })).toBe('bar');
			});

			it('is a paragraph alignment that falls back like an unknown one', () => {
				const rt = runtime();
				expect(rt.connectorAlign(name)).toBe(rt.connectorAlign('notAnAlign'));
				expect(rt.rewriteAlign(name)).toBe(rt.rewriteAlign('notAnAlign'));
			});
		});
	}

	for (const name of LOWER_NAMES) {
		it(`is an unknown theme typeface token (+${name})`, () => {
			expect(runtime().typeface(`+${name}`)).toBe(`+${name}`);
		});
	}
});
