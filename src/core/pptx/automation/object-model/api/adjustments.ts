import type { PptxElement } from '../../../index';
import { adjustmentValues, setAdjustment } from '../model/adjustments';
import { ClientObject } from '../runtime/client-object';
import { queueCall, queueResult } from '../runtime/calls';
import type { ClientResult } from '../runtime/client-result';
import type { ObjectMembers } from '../runtime/object-types';
import { indexValue, numberValue } from '../runtime/values';

/** Adjust handles, by their zero-based position. */
export class Adjustments extends ClientObject {
	declare readonly count: number;

	static readonly members: ObjectMembers<PptxElement> = {
		properties: { count: { get: (element) => adjustmentValues(element).length } },
	};

	/** A length as a fraction of the shape, an angle in degrees. */
	get(index: number): ClientResult<number> {
		return queueResult<PptxElement, number>(this, 'get', [index], (element, args) => {
			const values = adjustmentValues(element);
			return values[indexValue(args[0], values.length)] ?? 0;
		});
	}

	override set(index: number | Record<string, unknown>, value?: number): void {
		queueCall<PptxElement>(this, 'set', [index, value], (element, args) =>
			setAdjustment(
				element,
				indexValue(args[0], adjustmentValues(element).length),
				numberValue(args[1], -21_000, 21_000),
			),
		);
	}
}
