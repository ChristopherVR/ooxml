// Angular helpers for components written with signal `input()` / `output()` (Angular 17.1+),
// beside `installHandle` and `angularOutputs` for `@Input` / `EventEmitter` components. No Angular
// import: an input signal is read by calling it, and an `OutputEmitterRef` has the same `emit` as
// an `EventEmitter`, so `angularOutputs` already drives `output()` fields.
import { angularOutputs, propKeys, type AnyContract } from './contract';

/**
 * Reads the contract's props from a component whose props are all signal inputs (`label =
 * input<string>()`): each field is called. A field that is not a function is read as a plain
 * value, so a component may keep a few `@Input()`s, but never one whose value is a function.
 */
export function signalInputs<P extends object>(
	contract: Pick<AnyContract, 'props'>,
	component: object,
): P {
	const from = component as Record<string, unknown>;
	const picked: Record<string, unknown> = {};
	for (const key of propKeys(contract)) {
		const field = from[key];
		picked[key] = typeof field === 'function' ? (field as () => unknown)() : field;
	}
	return picked as P;
}

/**
 * Makes the decorator a signal `input()` or `model()` field needs when the component is not
 * compiled by ngtsc (a Vite or esbuild build): without it a JIT-compiled host does not see the
 * field as an input, and `setInput` would replace the signal instead of setting it. Pass Angular's
 * own `Input`, so this module stays free of Angular imports:
 * `const SignalInput = signalInputDecorator(Input);` then `@SignalInput() readonly zoom = input(1);`.
 * `isSignal` is the flag the compiler records; it is not in `Input`'s public type.
 */
export function signalInputDecorator(input: (options: never) => unknown): () => PropertyDecorator {
	return () => input({ isSignal: true } as never) as PropertyDecorator;
}

/** A `model()` signal: callable, with `set`. */
interface ModelSignal {
	(): unknown;
	set(value: unknown): void;
}
const isModel = (value: unknown): value is ModelSignal =>
	typeof value === 'function' && typeof (value as Partial<ModelSignal>).set === 'function';

/**
 * The mount options of a signal-based component: its signal inputs plus handler options that emit
 * its outputs (`documentChange = output<...>()`, and `dirtyChange`, `load`... for the lifecycle
 * slots the contract maps). A modelled event (`readOnly`) sets a `model()` signal, or emits a
 * `readOnlyChange` output, only when the value differs. Call it inside an `effect()` so the
 * signal reads are tracked.
 */
export function angularSignalOptions<O extends object>(
	contract: Pick<AnyContract, 'props' | 'events' | 'lifecycle'>,
	component: object,
	extra: readonly string[] = [],
	overrides: Partial<O> = {},
): O {
	const self = component as Record<string, unknown>;
	const props = signalInputs<Record<string, unknown>>(contract, component);
	// What `angularOutputs` sees: a model's comparison reads the current value of the signal, and
	// `<prop>Change` falls back to setting the `model()` signal itself.
	const view = new Proxy(self, {
		get(target, key) {
			if (typeof key !== 'string') return Reflect.get(target, key);
			if (key in target && key in props) {
				const field = target[key];
				return typeof field === 'function' ? (field as () => unknown)() : field;
			}
			if (!(key in target) && key.endsWith('Change')) {
				const model = target[key.slice(0, -'Change'.length)];
				if (isModel(model)) return { emit: (value: unknown) => model.set(value) };
			}
			return target[key];
		},
	});
	return { ...props, ...angularOutputs<O>(contract, view, extra, overrides) } as O;
}
