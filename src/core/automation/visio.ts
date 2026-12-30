import { parseVsdx } from '../visio/parser';
import type { VisioShape } from '../visio/model';
import { createVsdx } from '../visio/create-document';
import { editVsdx, type VisioEdit } from '../visio/edit';
import { processSteps } from './outline-input';

/** One vertical process with native shapes and dynamic glue at both ends of each connector. */
export async function createVisioFromSteps(steps: readonly string[]) {
	const labels = processSteps.parse(steps);
	// Inches from the lower left. Allow three lines per label and space for the arrow.
	const x = 2.5;
	const pitch = 1.4;
	const height = labels.length * pitch + 0.4;
	const y = (i: number) => height - 0.9 - i * pitch;
	const bytes = await createVsdx({ width: x * 2, height });
	const edits: VisioEdit[] = [];
	for (const [i, text] of labels.entries()) {
		const target = { pageId: '0', shapeId: String(i + 1) };
		edits.push(
			{ ...target, type: 'create-rectangle', width: 4, height: 0.84, x, y: y(i), text },
			{
				...target,
				type: 'format-shape',
				fillPattern: 1,
				fillColor: '#EAF2F5',
				lineColor: '#126E82',
			},
		);
	}
	for (let i = 1; i < labels.length; i++) {
		edits.push({
			type: 'create-line',
			pageId: '0',
			shapeId: String(labels.length + i),
			beginX: x,
			beginY: y(i - 1),
			endX: x,
			endY: y(i),
			connect: { begin: String(i), end: String(i + 1) },
		});
	}
	return (await editVsdx(bytes, edits)).bytes;
}

/** JSON-safe scene inspection without embedding binary images in tool responses. */
export interface VisioShapeSummary {
	id: string;
	name: string;
	kind: VisioShape['kind'];
	width: number;
	height: number;
	transform: VisioShape['transform'];
	text: string;
	hidden: boolean;
	shapeData: VisioShape['shapeData'];
	hyperlinks: VisioShape['hyperlinks'];
	children: VisioShapeSummary[];
}

function inspectShape(shape: VisioShape): VisioShapeSummary {
	return {
		id: shape.id,
		name: shape.name,
		kind: shape.kind,
		width: shape.width,
		height: shape.height,
		transform: shape.transform,
		text: shape.text.plainText,
		hidden: shape.hidden,
		shapeData: shape.shapeData,
		hyperlinks: shape.hyperlinks,
		children: shape.children.map(inspectShape),
	};
}

export async function inspectVisio(bytes: Uint8Array) {
	const document = await parseVsdx(bytes);
	return {
		pages: document.pages.map((page) => ({
			id: page.id,
			name: page.name,
			width: page.width,
			height: page.height,
			isBackground: page.isBackground,
			backgroundPageId: page.backgroundPageId,
			shapes: page.shapes.map(inspectShape),
			connectors: page.connectors,
			layers: page.layers,
		})),
		diagnostics: document.diagnostics,
	};
}
