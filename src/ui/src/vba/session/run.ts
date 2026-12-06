/**
 * The runtime side of a macro session: a `VbaRunner` on a sandboxed Worker, the document objects
 * (empty for now: the products' object models come later, so any member a macro asks of them
 * fails with error 438), MsgBox and InputBox through the shared dialogs, and Debug.Print to the
 * session's Immediate sink.
 */
import type { VbaHostProduct, VbaProjectModel } from 'ooxml-core/vba';
import {
	VbaHostObjects,
	VbaRunner,
	type VbaLoadResult,
	type VbaRunLimits,
	type VbaRunResult,
	type VbaWorkerChannel,
	type VbaWireObject,
} from 'ooxml-core/vba/run';
import { createVbaSandboxChannel } from '../host/index';
import { askVbaInputBox, showVbaMsgBox } from '../index';
import { documentClassOf } from './policy';

export interface VbaRunBridgeOptions {
	readonly product: VbaHostProduct;
	/** Where MsgBox and InputBox mount. */
	readonly dialogHost: () => Node | null;
	readonly locale: () => string;
	/** The default title of MsgBox and InputBox (`Microsoft Excel`). */
	readonly appName: string;
	readonly debug: (text: string) => void;
	readonly start?: () => VbaWorkerChannel | Promise<VbaWorkerChannel>;
	readonly limits?: Partial<VbaRunLimits>;
}

/** One runner for one document's session, loading the project again whenever it changed. */
export class VbaRunBridge {
	readonly #options: VbaRunBridgeOptions;
	#runner: VbaRunner | null = null;
	#objects: VbaHostObjects | null = null;
	#loadedRevision = -1;

	constructor(options: VbaRunBridgeOptions) {
		this.#options = options;
	}

	get busy(): boolean {
		return !!this.#runner?.busy;
	}

	#ensure(): VbaRunner {
		if (this.#runner) return this.#runner;
		const options = this.#options;
		this.#objects = new VbaHostObjects();
		this.#runner = new VbaRunner({
			start: options.start ?? (() => createVbaSandboxChannel()),
			objects: this.#objects,
			...(options.limits ? { limits: options.limits } : {}),
			debug: options.debug,
			ui: {
				msgBox: (prompt, buttons, title, signal) => {
					return showVbaMsgBox(options.dialogHost(), {
						prompt,
						buttons,
						title: title || options.appName,
						locale: options.locale(),
						signal,
					});
				},
				inputBox: async (prompt, title, defaultValue, signal) => {
					const answer = await askVbaInputBox(options.dialogHost(), {
						prompt,
						title: title || options.appName,
						defaultValue,
						locale: options.locale(),
						signal,
					});
					return answer.cancelled ? null : answer.value;
				},
			},
		});
		return this.#runner;
	}

	/** Loads the project when it changed since the last load; returns the load's diagnostics. */
	async load(project: VbaProjectModel, revision: number): Promise<VbaLoadResult | null> {
		if (revision === this.#loadedRevision) return null;
		this.dispose();
		const runner = this.#ensure();
		const objects = this.#objects!;
		const documentObjects: { module: string; object: VbaWireObject }[] = [];
		const modules = project.runnableModules();
		for (const module of modules) {
			const cls = documentClassOf(this.#options.product, module);
			if (!cls) continue;
			if (!objects.classes().some((item) => item.name === cls))
				objects.defineClass({ name: cls, members: [] });
			documentObjects.push({ module: module.name, object: objects.add(cls, {}) });
		}
		const loaded = await runner.load({
			modules: modules.map((module) => ({
				name: module.name,
				kind: module.kind,
				source: module.source,
			})),
			documentObjects,
			projectName: project.name,
		});
		this.#loadedRevision = revision;
		return loaded;
	}

	run(name: string): Promise<VbaRunResult> {
		return this.#ensure().run(name);
	}

	fireEvent(module: string, event: string): Promise<VbaRunResult> {
		return this.#ensure().fireEvent(module, event);
	}

	immediate(code: string): Promise<VbaRunResult> {
		return this.#ensure().immediate(code);
	}

	async reset(): Promise<void> {
		await this.#runner?.reset();
	}

	cancel(): void {
		this.#runner?.cancel();
	}

	dispose(): void {
		this.#runner?.dispose();
		this.#runner = null;
		this.#objects = null;
		this.#loadedRevision = -1;
	}
}
