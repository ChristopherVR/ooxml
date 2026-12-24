/**
 * PowerPoint's live colour inputs: the shared colour transaction controller, kept off the text of
 * an open list editor, and told of a pick that gives several elements one colour.
 *
 * @module render/live-color-input
 */
import type {
	LiveColorInput,
	LiveColorInputOptions,
} from '../../form/color-input/live-color-input';
import { createLiveColorInput as createSharedInput } from '../../form/color-input/live-color-input';
import { hasHeldCharacters } from './held-paragraphs';
import { isInlineListOpenFor } from './inline-list-controller';
import { isMixedColorPick } from './mixed-color-pick';

export * from '../../form/color-input/live-color-input';

/**
 * The shared {@link createSharedInput}, without text shades for an element whose list editor is
 * open. A shade carries the runs of the model, and the editor takes a model change that does not
 * match its draft as a replacement and closes without the typed text. The settled pick goes through
 * the draft, as any other format does.
 *
 * Nor are there shades for characters held for the Format pane: colouring those splits their run,
 * which a drag cannot take back run by run. The settled pick colours them.
 */
export function createLiveColorInput<T, P extends object>(
	options: LiveColorInputOptions<T, P>,
): LiveColorInput {
	const isText = (patch: P): boolean => 'textStyle' in patch || 'textSegments' in patch;
	const control = createSharedInput<T, P>({
		read: () => options.read(),
		patch: (value, hex) => options.patch(value, hex),
		lookup: (key) => options.lookup(key),
		preview: (patch, key) => {
			if (!isText(patch) || !isInlineListOpenFor(key)) {
				options.preview(patch, key);
			}
		},
		commit: (patch, key, hex) => options.commit(patch, key, hex),
		remember: (hex) => options.remember(hex),
		mixed: isMixedColorPick,
	});
	return {
		input: (hex) => {
			const source = options.read();
			const patch = source && hasHeldCharacters(source.key) && options.patch(source.value, hex);
			if (!patch || !isText(patch)) {
				control.input(hex);
			}
		},
		change: (hex) => control.change(hex),
		blur: (hex) => control.blur(hex),
	};
}
