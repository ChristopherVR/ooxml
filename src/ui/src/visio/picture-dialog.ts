import type { VisioEdit, VisioImage } from 'ooxml-core/visio';
import { pictureText } from './locales/picture';
import { ribbonLocale } from './ribbon-localize';
import { InsertDialog } from './viewer-insert-dialog';

type AdjustEdit = Extract<VisioEdit, { type: 'set-picture-adjust' }>;
type Values = Omit<AdjustEdit, 'type' | 'pageId' | 'shapeId'>;
type Target = { pageId: string; shapeId: string };
interface Field {
	readonly key: keyof Values;
	readonly label: string;
	readonly neutral: number;
	/** What 1 is in the field: 100 for a percentage. */
	readonly scale: number;
	readonly min: number;
	readonly max: number;
}
const percent = (key: keyof Values, label: string, neutral = 0): Field => ({
	key,
	label: `${label} (%)`,
	neutral,
	scale: 100,
	min: 0,
	max: 100,
});
/** The Image Properties cells, in the order and with the neutral values of Visio's Format Picture. */
const FIELDS: readonly Field[] = [
	percent('brightness', 'Brightness', 0.5),
	percent('contrast', 'Contrast', 0.5),
	{ key: 'gamma', label: 'Gamma', neutral: 1, scale: 1, min: 0.04, max: 1000 },
	percent('transparency', 'Transparency'),
	percent('blur', 'Blur'),
	percent('sharpen', 'Sharpen'),
	percent('denoise', 'Denoise'),
];
/** Hides what a stored fraction such as 0.29 leaves after the multiplication. */
const shown = (field: Field, value: number): string =>
	String(Number((value * field.scale).toFixed(6)));

/** Picture Format > Format Picture: every adjustment of one picture, saved as one edit. */
export class PictureDialog {
	#dialog: InsertDialog | undefined;
	#target: Target | undefined;
	constructor(
		private readonly root: ShadowRoot,
		private readonly apply: (edit: VisioEdit) => void,
	) {}
	open(target: Target, image: VisioImage): void {
		this.close();
		const ribbon = this.root.querySelector('office-ui-ribbon');
		const t = pictureText(ribbon ? ribbonLocale(ribbon) : 'en');
		const buttons = ['OK', 'Reset', 'Cancel'].map((name) => t(name));
		const dialog = new InsertDialog(
			this.root,
			'picture-dialog',
			t('Format Picture'),
			FIELDS.map(({ key, label }) => ({ name: key, label: t(label), input: 'number' as const })),
			buttons,
			(button) => {
				if (button === buttons[0]) accept();
				else if (button === buttons[2]) this.close();
				else for (const field of FIELDS) input(field).value = shown(field, field.neutral);
			},
		);
		const input = (field: Field) => dialog.fields.get(field.key) as HTMLInputElement;
		const saved = (field: Field): number =>
			field.key === 'transparency' ? 1 - (image.opacity ?? 1) : (image[field.key] ?? field.neutral);
		for (const field of FIELDS) {
			input(field).min = String(field.min);
			input(field).max = String(field.max);
			input(field).value = shown(field, saved(field));
		}
		const accept = () => {
			const changes: Values = {};
			for (const field of FIELDS) {
				const { value } = input(field);
				if (value === shown(field, saved(field))) continue;
				if (!value.trim() || !(Number(value) >= field.min && Number(value) <= field.max)) {
					dialog.error.textContent = t('{field}: enter a number from {min} to {max}.', {
						field: t(field.label),
						min: String(field.min),
						max: String(field.max),
					});
					input(field).focus();
					return;
				}
				changes[field.key] = Number(value) / field.scale;
			}
			this.close();
			if (Object.keys(changes).length)
				this.apply({ type: 'set-picture-adjust', ...target, ...changes });
		};
		this.#dialog = dialog;
		this.#target = target;
		dialog.dialog.show();
		input(FIELDS[0]!).focus();
	}
	close(): void {
		this.#dialog?.dialog.close();
		this.#dialog?.dialog.remove();
		this.#dialog = undefined;
		this.#target = undefined;
	}
	/** Closes when the picture it was opened for is no longer the selection. */
	render(selected: Target | undefined): void {
		const target = this.#target;
		if (target && (selected?.shapeId !== target.shapeId || selected.pageId !== target.pageId))
			this.close();
	}
}
