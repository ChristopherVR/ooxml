// The mount options both Angular components build: the props, the `events` map, and an emitter
// per event and for `ready`. `EventEmitter` and `OutputEmitterRef` share `emit`, so the decorator
// component and the signals component pass their outputs here alike.
import { resolveDefaults, type OfficeDefaults } from 'ooxml-ui/bindings/defaults';
import {
	VISIO_DEFAULT_RULES,
	withEventEmitter,
	type FrameworkViewerOptions,
	type ViewerEvents,
	type ViewerHandle,
	type ViewerProps,
} from './common';

/** Anything with `emit`: an `EventEmitter` or an `output()`. */
export interface Emitter<T> {
	emit(value: T): void;
}
/** One emitter per viewer event, keyed by the event name. */
export type ViewerOutputs = { [K in keyof ViewerEvents]: Emitter<ViewerEvents[K]> };

export function angularViewerOptions(
	props: ViewerProps,
	outputs: ViewerOutputs,
	ready: Emitter<ViewerHandle>,
	defaults: OfficeDefaults,
): FrameworkViewerOptions {
	// The outputs are the lifecycle slots here (`dirtyChange`...), so none is passed twice.
	const options = {
		...withEventEmitter(props, (name, value) => {
			(outputs[name] as Emitter<unknown>).emit(value);
		}),
		onReady: (handle: ViewerHandle) => ready.emit(handle),
	};
	return resolveDefaults(options, defaults, VISIO_DEFAULT_RULES);
}
