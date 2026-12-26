import type { VisioPackage } from './package';
import type { VisioTextRangesEdit } from './edit-text-range-commands';
import { children, attribute } from './sheet';
import { fail } from './package-common';
import { localTextTarget, textTarget } from './edit-text-target';
import { instanceTextNode } from './edit-text-instance';
import { masterTemplate } from './edit-text-scope';
import { effectiveFormattingRows } from './edit-style-admission';
import { assertFormattingText } from './edit-formatting-rows';
import { assertFormattingDependencies } from './edit-formatting-scope';
import { textRangeNodes } from './edit-text-range-plan';
import { recalculateVisioCells } from './edit-recalculate';

export async function replaceScopedTextRanges(
	pkg: VisioPackage,
	pagePaths: ReadonlySet<string>,
	roots: ReadonlyMap<string, Element>,
	document: Element,
	edit: VisioTextRangesEdit,
	check: () => void,
	diagnostics: { code: string; message: string }[] = [],
): Promise<boolean> {
	// A stencil instance edits its own Text, or a local copy of the master's with its markers.
	const found = textTarget(roots.get(edit.pageId)!, edit.shapeId, check);
	const instance =
		found.masterId === undefined
			? undefined
			: instanceTextNode(
					found.node,
					await masterTemplate(pkg)(found.masterId, found.masterShapeId),
				);
	const shape = instance
		? found.node
		: localTextTarget(roots.get(edit.pageId)!, document, edit.shapeId, check);
	const texts = children(shape, 'Text');
	if (texts.length !== 1)
		fail('UNSUPPORTED_TEXT_RANGE', 'Range editing requires one existing local Text element.');
	const text = texts[0]!;
	// Plain source keeps the existing writer's admission: unrelated stored formatting rows
	// need no rich-marker provenance proof when there are no markers to interpret. An instance's
	// markers point at rows inherited from its master and are carried over unchanged.
	if (!instance && Array.from(text.childNodes).some((node) => ![3, 4].includes(node.nodeType))) {
		const characters = effectiveFormattingRows(shape, document, 'Character'),
			paragraphs = effectiveFormattingRows(shape, document, 'Paragraph');
		assertFormattingText(shape, characters, paragraphs);
	}
	let tabs: ReadonlyMap<string, unknown> | undefined;
	const missingTabs = (row: string) =>
		!instance && !(tabs ??= effectiveFormattingRows(shape, document, 'Tabs')).has(row);
	let preceding = '';
	for (const node of Array.from(text.childNodes)) {
		if (node.nodeType === 3 || node.nodeType === 4) preceding += node.nodeValue ?? '';
		else {
			const marker = node as Element;
			const inside = !!preceding && !preceding.endsWith('\n');
			const row = attribute(marker, 'IX') ?? '';
			if (
				(marker.localName === 'pp' && inside) ||
				(marker.localName === 'tp' && row !== '0' && (inside || missingTabs(row)))
			)
				fail(
					'UNSUPPORTED_TEXT_RANGE',
					'Noncanonical paragraph or tab marker placement cannot be edited.',
				);
		}
	}
	const plan = textRangeNodes(text, edit);
	if (!plan.changed) {
		instance?.discard();
		return false;
	}
	// Visio recalculates an instance's text-sized master formulas when it opens the file.
	if (!instance)
		await assertFormattingDependencies(
			pkg,
			pagePaths,
			roots,
			edit.pageId,
			shape,
			new Map([['TheText', text]]),
			check,
		);
	check();
	while (text.firstChild) text.removeChild(text.firstChild);
	for (const node of plan.nodes) text.appendChild(node);
	// Formulas that read an instance's text follow it, as they do when all of it is replaced.
	if (instance)
		recalculateVisioCells(
			roots,
			[{ pageId: edit.pageId, shapeId: edit.shapeId, cell: 'TheText' }],
			{ check, cycles: 'keep', diagnostics },
		);
	return true;
}
