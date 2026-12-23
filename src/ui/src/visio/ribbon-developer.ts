import type { VisioShapeSheetKind } from './ribbon-action';
import { command, commandRow, group, menu, stack } from './ribbon-parts';

const sheet = (target: VisioShapeSheetKind) => ({ type: 'shape-sheet' as const, target });

/** Visio's Developer tab, off until Options > Customize Ribbon shows it: the ShapeSheet window and the shape dialogs. */
export function buildDeveloperPanel(doc: Document, panel: HTMLElement): void {
	panel.append(
		commandRow(doc, 'Developer commands', [
			group(doc, 'Shape Design', [
				menu(doc, {
					id: 'shape-sheet',
					label: 'Show ShapeSheet',
					icon: 'visioShapeData',
					split: true,
					action: sheet('shape'),
					items: [
						{ id: 'shape-sheet-shape', label: 'ShapeSheet of Shape', action: sheet('shape') },
						{ id: 'shape-sheet-page', label: 'ShapeSheet of Page', action: sheet('page') },
						{
							id: 'shape-sheet-document',
							label: 'ShapeSheet of Document',
							action: sheet('document'),
						},
					],
				}),
				stack(doc, [
					command(doc, {
						id: 'shape-name',
						label: 'Shape Name',
						icon: 'pencil',
						size: 'small',
						action: { type: 'shape-design', dialog: 'name' },
					}),
					command(doc, {
						id: 'shape-protection',
						label: 'Protection',
						icon: 'lock',
						size: 'small',
						action: { type: 'shape-design', dialog: 'protection' },
					}),
					command(doc, {
						id: 'document-protection',
						label: 'Protect Document',
						icon: 'shield',
						size: 'small',
						action: { type: 'shape-design', dialog: 'document' },
					}),
				]),
			]),
		]),
	);
}
