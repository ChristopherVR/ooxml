import { Fragment, Schema, Slice } from 'prosemirror-model';
import { fieldMarkerNodeSpec } from '../../../docx/ui/break-note-schema';
import { pastedFieldSlice } from '../../../docx/ui/field-clipboard';
import { inlineNodeRun } from '../../../docx/ui/run-adapter';
import { markSpecs } from '../../../docx/ui/schema-marks';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		// A page's own markup for a whole field became a field of the document, whatever it named.
		name: 'a pasted field whose result comes from outside the document stays text',
		limits: { ms: 1500, heapMb: 128 },
		run() {
			const schema = new Schema({
				nodes: {
					doc: { content: 'paragraph+' },
					paragraph: { content: 'inline*' },
					text: { group: 'inline' },
					fieldMarker: fieldMarkerNodeSpec,
				},
				marks: markSpecs,
			});
			const parse = fieldMarkerNodeSpec.parseDOM![0]!.getAttrs!;
			const marker = (fieldMarker: string, fieldCode?: string) =>
				schema.node(
					'fieldMarker',
					parse({ dataset: { fieldMarker, fieldCode } } as unknown as HTMLElement &
						string) as object,
				);
			const pasted = (instr: string) => {
				const paragraph = schema.node('paragraph', null, [
					marker('begin'),
					marker('code', instr),
					marker('separate'),
					schema.text('Shown', [schema.mark('field', { instr })]),
					marker('end'),
				]);
				const slice = pastedFieldSlice(new Slice(Fragment.from(paragraph), 1, 1));
				return slice.content.firstChild!.children.map((node) => {
					const run = inlineNodeRun(node);
					return run?.fieldChar ?? run?.fieldCode ?? [run?.text, run?.field?.instr ?? null];
				});
			};
			return { outside: pasted('INCLUDETEXT "notes"'), ordinary: pasted('PAGE') };
		},
		expected: {
			outside: [['Shown', null]],
			ordinary: ['begin', 'PAGE', 'separate', ['Shown', 'PAGE'], 'end'],
		},
	},
];
