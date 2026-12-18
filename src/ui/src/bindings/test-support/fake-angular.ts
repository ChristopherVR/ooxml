// Just enough of `@angular/core` for the helpers that take its functions: signals that re-run their
// effects at once, and an injector chain. This package does not depend on Angular; the products
// test the same helpers with the real one.
interface Reaction {
	run(): void;
}
let active: Reaction | undefined;
function within<T>(reaction: Reaction | undefined, read: () => T): T {
	const outer = active;
	active = reaction;
	try {
		return read();
	} finally {
		active = outer;
	}
}

export function signal<T>(initial: T) {
	let value = initial;
	const readers = new Set<Reaction>();
	const read = (): T => {
		if (active) readers.add(active);
		return value;
	};
	return Object.assign(read, {
		set(next: T) {
			if (Object.is(next, value)) return;
			value = next;
			for (const reader of [...readers]) reader.run();
		},
		asReadonly: () => read as () => T,
	});
}
export const untracked = <T>(read: () => T): T => within(undefined, read);
export function effect(run: () => void): void {
	const reaction: Reaction = { run: () => within(reaction, run) };
	reaction.run();
}
/** Recomputed on every read, which is all these tests need. */
export const computed = <T>(read: () => T) => read;

export class InjectionToken {
	constructor(readonly description: string) {}
}
export class DestroyRef {
	readonly #callbacks: (() => void)[] = [];
	onDestroy(callback: () => void): void {
		this.#callbacks.push(callback);
	}
	destroy(): void {
		for (const callback of this.#callbacks.splice(0)) callback();
	}
}

interface Provider {
	provide: unknown;
	useFactory: () => unknown;
}
export class FakeInjector {
	readonly #values = new Map<unknown, unknown>();
	constructor(
		private readonly providers: readonly Provider[] = [],
		private readonly parent?: FakeInjector,
	) {}
	get(token: unknown): unknown {
		const provider = this.providers.find((candidate) => candidate.provide === token);
		if (!provider) return this.parent?.get(token) ?? null;
		if (!this.#values.has(token)) this.#values.set(token, this.run(provider.useFactory));
		return this.#values.get(token);
	}
	run<T>(body: () => T): T {
		const outer = current;
		current = this;
		try {
			return body();
		} finally {
			current = outer;
		}
	}
	skipSelf(token: unknown): unknown {
		return this.parent?.get(token) ?? null;
	}
}
let current: FakeInjector | undefined;
export function inject(token: unknown, options: { skipSelf?: boolean } = {}): unknown {
	if (!current) throw new Error('inject() must be called from an injection context.');
	return options.skipSelf ? current.skipSelf(token) : current.get(token);
}

export const fakeAngular = {
	signal,
	effect,
	untracked,
	computed,
	inject,
	InjectionToken,
	DestroyRef,
};
