import { VbaHostError, type VbaHostObjects } from './host-objects';
import { officeIndex, officeLong, officeReadClass } from './office';
import type { VbaWireObject, VbaWireValue } from './wire';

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
	let child = objects.add('WriterControls', {
		get(member) {
			return officeLong(controls.findIndex(([name]) => name === member));
		},
	});
	for (const name of ['ControlCharacter', 'text', 'star', 'sun']) {
		const value = child;
		const kind = 'WriterNamespace' + name;
		officeReadClass(objects, kind, [name]);
		child = objects.add(kind, { get: () => value });
	}
	return child;
}
