import { VbaHostError, type VbaHostObjects } from './host-objects';
import { officeIndex, officeLong, officeReadClass } from './office';
import type { VbaWireObject, VbaWireValue } from './wire';
import { fontSlant, fontWeight } from './word-font';

// com.sun.star.text.ControlCharacter numeric values, in SDK order.
const controls = [
	['PARAGRAPH_BREAK', '\r'],
	['LINE_BREAK', '\v'],
	['HARD_HYPHEN', '\u2011'],
	['SOFT_HYPHEN', '\u00ad'],
	['HARD_SPACE', '\u00a0'],
] as const;

export function writerControl(value?: VbaWireValue): string {
	const pair = controls[officeIndex(value)];
	if (!pair) throw new VbaHostError(5);
	return pair[1];
}

/** Expose just the supported constants, never a service lookup. */
export function writerConstants(objects: VbaHostObjects): VbaWireObject {
	const names = controls.map(([name]) => name);
	officeReadClass(objects, 'WriterControls', names);
	const control = objects.add('WriterControls', {
		get(member) {
			return officeLong(controls.findIndex(([name]) => name === member));
		},
	});
	const group = (name: string, fields: Record<string, VbaWireObject | number>) => {
		const kind = 'WriterNamespace' + name;
		officeReadClass(objects, kind, Object.keys(fields));
		return objects.add(kind, {
			get(member) {
				const value = fields[member]!;
				return typeof value === 'number' ? officeLong(value) : value;
			},
		});
	};
	const awt = group('awt', {
		FontWeight: group('FontWeight', fontWeight),
		FontSlant: group('FontSlant', fontSlant),
	});
	const text = group('text', { ControlCharacter: control });
	return group('com', { sun: group('sun', { star: group('star', { text, awt }) }) });
}
