import { VbaHostError, type VbaHostObjects } from './host-objects';
import type { VbaRunner } from './runner';

interface FormLifetime {
	readonly module: string;
	/** Unload: returns the form to its design. Returns whether it was visible. */
	readonly close: (runner: VbaRunner) => boolean;
	/** The program dropped its instance (End, Reset, a failed Initialize, a stopped Worker). */
	readonly release: (hide: boolean) => void;
}

// Only the host-created binding can receive a lifecycle operation. No public
// UserForm member or arbitrary host dispatch is involved. objectKey expires
// with the session and never crosses the Worker boundary.
const bindings = new WeakMap<object, FormLifetime>();

export function registerForm(
	objects: VbaHostObjects,
	id: string,
	lifetime: FormLifetime,
): () => void {
	const key = objects.objectKey(id);
	if (!key) throw new VbaHostError(424);
	bindings.set(key, lifetime);
	return () => bindings.delete(key);
}

function bindingOf(objects: VbaHostObjects, module: string, id: string): FormLifetime | undefined {
	const key = objects.objectKey(id);
	const binding = key && bindings.get(key);
	return binding && binding.module === module ? binding : undefined;
}

export function unloadForm(
	objects: VbaHostObjects,
	runner: VbaRunner,
	module: string,
	id: string,
): boolean {
	const binding = bindingOf(objects, module, id);
	if (!binding) throw new VbaHostError(424);
	return binding.close(runner);
}

/** Forgets what a dropped form instance held, so its next Initialize starts from the design. */
export function releaseForm(
	objects: VbaHostObjects,
	module: string,
	id: string,
	hide: boolean,
): void {
	try {
		bindingOf(objects, module, id)?.release(hide);
	} catch {
		// The run has already ended; a view that fails to close must not change its result.
	}
}
