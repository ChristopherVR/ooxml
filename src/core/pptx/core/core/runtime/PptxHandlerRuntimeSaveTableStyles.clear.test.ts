import { XMLParser } from 'fast-xml-parser';
import { describe, expect, it } from 'vitest';

import type { PptxTableCellStyle, XmlObject } from '../../types';
import { PptxHandlerRuntime } from './PptxHandlerRuntimeImplementation';

class TableStyleRuntime extends PptxHandlerRuntime {
	public writeStyle(cell: XmlObject, style: PptxTableCellStyle): void {
		this.writeTableCellStyle(cell, style);
	}
}

const runtime = new TableStyleRuntime();
const parser = new XMLParser({ ignoreAttributes: false, parseTagValue: false });

function parseCell(tcPr: string): XmlObject {
	return parser.parse(
		`<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>A</a:t></a:r></a:p></a:txBody>${tcPr}</a:tc>`,
	)['a:tc'] as XmlObject;
}

const tcPrOf = (cell: XmlObject) => cell['a:tcPr'] as XmlObject;

describe('cleared table cell properties on save', () => {
	it('drops the margins a cell no longer carries, so it falls back to the defaults', () => {
		const cell = parseCell(
			'<a:tcPr marL="45720" marR="45720" marT="0" marB="91440" anchor="ctr"/>',
		);
		runtime.writeStyle(cell, { vAlign: 'middle' });
		expect(tcPrOf(cell)).toStrictEqual({ '@_anchor': 'ctr' });
	});

	it('writes the margins the cell keeps, zero included', () => {
		const cell = parseCell('<a:tcPr marL="91440" marT="45720"/>');
		runtime.writeStyle(cell, { marginLeft: 0, marginRight: 0, marginTop: 0, marginBottom: 0 });
		expect(tcPrOf(cell)).toMatchObject({
			'@_marL': '0',
			'@_marR': '0',
			'@_marT': '0',
			'@_marB': '0',
		});
	});

	it('keeps a margin attribute the reader could not use', () => {
		const cell = parseCell('<a:tcPr marL="-9144" marR="45720"/>');
		runtime.writeStyle(cell, {});
		expect(tcPrOf(cell)).toStrictEqual({ '@_marL': '-9144' });
	});

	it('drops a vertical text direction the cell no longer carries, and keeps horz', () => {
		const vertical = parseCell('<a:tcPr vert="vert270" anchor="b"/>');
		runtime.writeStyle(vertical, { vAlign: 'bottom' });
		expect(tcPrOf(vertical)).toStrictEqual({ '@_anchor': 'b' });
		const horizontal = parseCell('<a:tcPr vert="horz"/>');
		runtime.writeStyle(horizontal, {});
		expect(tcPrOf(horizontal)['@_vert']).toBe('horz');
	});
});
