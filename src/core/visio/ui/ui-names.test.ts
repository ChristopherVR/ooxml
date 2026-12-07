import { describe, expect, it } from 'vitest';
import type { VisioDocument, VisioPage } from '../model';
import { visioNativeGraphicItems } from './data-graphic-native';
import { visioParseVisualizerTable, VISIO_VISUALIZER_COLUMNS } from './data-visualizer';
import {
	visioShapeReport,
	visioShapeReportCsv,
	visioShapeReportTable,
	visioShapeReportText,
} from './shape-report';

// Names read from a Visio file or table must not match Object.prototype members.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('callout type names (data-graphic-native.ts)', () => {
	const items = (calloutType: string) => {
		const callout = {
			children: [],
			shapeData: [],
			userCells: [
				{ name: 'visDGField0', value: '{Load}' },
				{ name: 'msvCalloutType', value: calloutType },
			],
		};
		const owner = {
			id: '1',
			children: [callout],
			userCells: [{ name: 'visDGDisplayFormat', value: 'x' }],
		};
		return visioNativeGraphicItems({ shapes: [owner] } as unknown as VisioPage, '1');
	};
	it('reads a known callout type', () => {
		expect(items('Data Bar').map((item) => item.kind)).toEqual(['bar']);
	});
	it.each(NAMES)('skips a callout typed %s like an unknown type', (name) => {
		expect(items('notAName')).toEqual([]);
		expect(items(name)).toEqual([]);
	});
});

describe('Data Visualizer shape types (data-visualizer.ts)', () => {
	const columns = VISIO_VISUALIZER_COLUMNS.map((name) => ({ name, label: name }));
	const parse = (type: string) =>
		visioParseVisualizerTable({ columns, rows: [['1', 'Step', '', '', type, '']] });
	it.each(NAMES)(
		'draws shape type %s as a Process with a warning, like an unknown type',
		(name) => {
			const unknown = parse('notAName');
			expect(unknown.steps[0]!.master).toBe('flowchart-process');
			expect(unknown.warnings).toHaveLength(1);
			const result = parse(name);
			expect(result.steps[0]!.master).toBe('flowchart-process');
			expect(result.warnings).toHaveLength(1);
		},
	);
});

describe('Shape Data labels in the shape report (shape-report.ts)', () => {
	const shapeOf = (id: string, shapeData: object[]) => ({
		id,
		name: `S${id}`,
		kind: 'shape',
		width: 1,
		height: 1,
		transform: [1, 0, 0, 1, 0, 0],
		text: { plainText: '' },
		masterId: undefined,
		children: [],
		shapeData,
	});
	const document = (label: string) =>
		({
			pages: [
				{
					id: '0',
					name: 'Page-1',
					isBackground: false,
					shapes: [
						shapeOf('1', [{ label, name: label, rawValue: 'x', value: 'x' }]),
						shapeOf('2', []),
					],
				},
			],
		}) as unknown as VisioDocument;
	it.each(NAMES)('a shape without a data row labelled %s gets an empty cell', (name) => {
		const report = visioShapeReport(document(name));
		const column = report.columns.indexOf(name);
		const rows = visioShapeReportTable(report);
		expect(rows[1]![column]).toBe('');
		expect(() => visioShapeReportText(report)).not.toThrow();
		expect(visioShapeReportCsv(report)).not.toContain('native code');
		expect(visioShapeReportText(report)).not.toContain('[object');
	});
	it('keeps the value of a shape that has the row', () => {
		const report = visioShapeReport(document('constructor'));
		expect(visioShapeReportTable(report)[0]![report.columns.indexOf('constructor')]).toBe('x');
	});
});
