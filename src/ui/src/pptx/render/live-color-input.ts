/**
 * PowerPoint's live colour inputs: the shared colour transaction controller, kept off the text of
 * an open list editor, and told of a pick that gives several elements one colour.
 *
 * @module render/live-color-input
 */
import type { PptxElement } from 'ooxml-core/pptx';

import type {
	LiveColorInput,
	LiveColorInputOptions,
} from '../../form/color-input/live-color-input';
import { createLiveColorInput as createSharedInput } from '../../form/color-input/live-color-input';
import { INLINE_EDITOR_SELECTOR } from './context-menu-target';
import { hasHeldCharacters } from './held-paragraphs';
import { isInlineListOpenFor } from './inline-list-controller';
import { liveTextFormatPatch } from './live-text-format';
import { isMixedColorPick } from './mixed-color-pick';

export * from '../../form/color-input/live-color-input';

/**
 * The shared {@link createSharedInput}, without text shades for an element whose list editor is
 * open. A shade carries the runs of the model, and the editor takes a model change that does not
 * match its draft as a replacement and closes without the typed text. The settled pick goes through
 * the draft, as any other format does.
 *
 * Text shades for characters held for the Format pane reach those characters alone, as the
 * settled pick does.
 */
export function createLiveColorInput<T, P extends object>(
	options: LiveColorInputOptions<T, P>,
): LiveColorInput {
	const isText = (patch: P): boolean => 'textStyle' in patch || 'textSegments' in patch;
	const isElement = (value: unknown): value is PptxElement =>
		typeof value === 'object' && value !== null && 'id' in value && 'type' in value;
	const isEditing = (): boolean =>
		typeof document !== 'undefined' && document.querySelector(INLINE_EDITOR_SELECTOR) !== null;
	return createSharedInput<T, P>({
		read: () => options.read(),
		patch: (value, hex) => {
			const patch = options.patch(value, hex);
			// With an editor still open the format is drawn there, which only a settled pick may do.
			if (
				!patch ||
				!isElement(value) ||
				!isText(patch) ||
				!hasHeldCharacters(value.id) ||
				isEditing()
			) {
				return patch;
			}
			const held = liveTextFormatPatch(value, patch as Partial<PptxElement>);
			return Object.keys(held).length > 0 ? (held as P) : undefined;
		},
		lookup: (key) => options.lookup(key),
		preview: (patch, key) => {
			// A shade not cut to the held characters would colour the whole box.
			if (
				!isText(patch) ||
				!(isInlineListOpenFor(key) || (hasHeldCharacters(key) && isEditing()))
			) {
				options.preview(patch, key);
			}
		},
		commit: (patch, key, hex) => options.commit(patch, key, hex),
		remember: (hex) => options.remember(hex),
		mixed: isMixedColorPick,
	});
}
