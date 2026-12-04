/** Compares the editor's decoration plugins, updated edit by edit, with a full pass. */
import { expect } from 'vitest';
import type { Node } from 'prosemirror-model';
import type { EditorState, Plugin } from 'prosemirror-state';
import type { DecorationSet } from 'prosemirror-view';
import type { DocumentModel } from 'ooxml-core/docx';
import { paragraphStylesPlugin } from '../paragraph-styles';
import { runStylesPlugin } from '../run-styles';
import { reviewDisplayPlugin, type ReviewDisplayMode } from '../review-display';

/** Word layout fixtures, from the `src/ui` folder the tests run in. */
export const layoutFixtures = '../core/docx/layout/fixtures/word-layout-reports';

/** Each plugin's decorations as plain values: position, kind and the attributes they draw. */
export function described(set: DecorationSet | null | undefined) {
	return (set?.find() ?? [])
		.map((decoration) => {
			const type = (decoration as unknown as { type: { attrs?: object; constructor: object } })
				.type;
			return `${decoration.from}-${decoration.to} ${type.constructor === Object ? '' : (type.constructor as { name: string }).name} ${JSON.stringify(type.attrs ?? decoration.spec?.key ?? null)}`;
		})
		.sort();
}

export function decorationPlugins(model: DocumentModel, mode: () => ReviewDisplayMode): Plugin[] {
	return [
		paragraphStylesPlugin(() => model, mode),
		runStylesPlugin(() => model, mode),
		reviewDisplayPlugin(mode),
	];
}

/** Every plugin's decorations on `state`, from the live plugins and from new ones (a full pass). */
export function expectFullPassResult(
	state: EditorState,
	model: DocumentModel,
	mode: () => ReviewDisplayMode,
	what = '',
) {
	const fresh = decorationPlugins(model, mode);
	const live = state.plugins.slice(0, fresh.length);
	live.forEach((plugin, index) => {
		const freshPlugin = fresh[index]!;
		const incremental = plugin.props.decorations!.call(plugin, state) as DecorationSet | null;
		const full = freshPlugin.props.decorations!.call(freshPlugin, state) as DecorationSet | null;
		expect(described(incremental), `plugin ${index} ${what}`).toEqual(described(full));
	});
}

/** The start of every textblock's content, in document order. */
export function textblockStarts(doc: Node): number[] {
	const starts: number[] = [];
	doc.descendants((node, pos) => {
		if (node.isTextblock) starts.push(pos + 1);
		return !node.isTextblock;
	});
	return starts;
}
