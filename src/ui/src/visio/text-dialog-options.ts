import { visioTextLanguages } from 'ooxml-core/visio/ui';

/** Replaces the choices of a list. */
export function fillOptions(
	select: HTMLSelectElement,
	options: readonly (readonly [value: string | number, label: string])[],
): void {
	select.replaceChildren(
		...options.map(([value, label]) => {
			const option = select.ownerDocument.createElement('option');
			option.value = String(value);
			option.textContent = label;
			return option;
		}),
	);
}
export const languageOptions = (current: number) =>
	visioTextLanguages(current).map(({ id, label }) => [id, label] as const);
