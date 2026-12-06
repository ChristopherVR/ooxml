/**
 * `VbaProjectModel`: one VBA project read from a package (or created for one), its modules,
 * references, protection and signatures, the procedures and macros of its code, and the edits the
 * VBA editor makes (add, rename, remove a module; replace a module's code), checked against VBA's
 * naming rules and the model's limits. `toBytes` writes the project back as `vbaProject.bin`:
 * unchanged, the bytes as read; changed, with a version-independent `_VBA_PROJECT` so Office
 * compiles the source again.
 *
 * A locked project (locked for viewing or password protected) shows no module and takes no edit;
 * its macros are still listed and its source still runs, as in Office.
 */
import {
	createVbaModule,
	removeVbaModule,
	renameVbaModule,
	writeVbaProject,
	type VbaModule as CodecModule,
	type VbaProject as CodecProject,
} from '@christophervr/ole2/vba';
import { VbaModelError } from './errors';
import type { VbaModelLimits } from './limits';
import { listVbaProcedures, macrosOf, type VbaMacroInfo, type VbaProcedureInfo } from './macros';
import {
	checkVbaModuleName,
	nextVbaModuleName,
	vbaNameProblemMessage,
	type VbaNameProblem,
} from './names';
import {
	MODULE_KIND,
	checkModuleSource,
	codecError,
	moduleNameScope,
	provideProjectModel,
	referenceInfo,
	type VbaProjectState,
} from './project-state';
import { namesVbaModule, normalizeVbaCode, splitVbaModuleSource } from './source';
import type {
	VbaHostProduct,
	VbaModuleInfo,
	VbaProtectionInfo,
	VbaReadDiagnostic,
	VbaReferenceInfo,
	VbaRunnableModule,
	VbaSignatureInfo,
} from './types';

/** What the model remembers of a module's source between edits. */
interface Parsed {
	readonly source: string;
	readonly info: VbaModuleInfo;
	procedures?: VbaProcedureInfo[];
}

export class VbaProjectModel {
	static {
		provideProjectModel((state) => new VbaProjectModel(state));
	}

	/** The application the project belongs to. */
	readonly host: VbaHostProduct;
	/** The signatures the package relates; a changed project is saved without them. */
	readonly signature: VbaSignatureInfo;
	readonly #project: CodecProject;
	readonly #limits: VbaModelLimits;
	readonly #parsed = new Map<CodecModule, Parsed>();
	#changed: boolean;

	private constructor(state: VbaProjectState) {
		this.#project = state.project;
		this.host = state.host;
		this.signature = state.signature;
		this.#limits = state.limits;
		this.#changed = state.created;
	}

	/** The project's name (`VBAProject`, `Project` in Word). */
	get name(): string {
		return this.#project.info.name;
	}

	/** The code page module source is stored in (1252 for Western European). */
	get codePage(): number {
		return this.#project.info.codePage;
	}

	/** Locked for viewing or password protected: no module is shown and no edit is taken. */
	get locked(): boolean {
		return this.#project.protection.locked;
	}

	get protection(): VbaProtectionInfo {
		const { locked, passwordProtected, visible } = this.#project.protection;
		return {
			locked,
			...(passwordProtected === undefined ? {} : { passwordProtected }),
			...(visible === undefined ? {} : { visible }),
		};
	}

	/** True once an edit changed the project (or it was created): a save must write it. */
	get changed(): boolean {
		return this.#changed;
	}

	/** A save of the change drops the project's signatures (Office cannot re-sign it here). */
	get signaturesWillBeRemoved(): boolean {
		return this.#changed && this.signature.signed;
	}

	references(): readonly VbaReferenceInfo[] {
		return this.#project.references.map(referenceInfo);
	}

	/** Irregularities the codec met while reading (empty for a created project). */
	diagnostics(): readonly VbaReadDiagnostic[] {
		return (this.#project.report?.diagnostics ?? []).map((message) => ({ message }));
	}

	/** The modules in project order; none for a locked project. */
	modules(): readonly VbaModuleInfo[] {
		return this.locked ? [] : this.#project.modules.map((module) => this.#parse(module).info);
	}

	/** The module named `name` (any case); undefined when there is none or the project is locked. */
	module(name: string): VbaModuleInfo | undefined {
		if (this.locked) return undefined;
		const module = this.#find(name);
		return module && this.#parse(module).info;
	}

	/** The procedures of one module's code, for the code pane's procedure box. */
	procedures(name: string): readonly VbaProcedureInfo[] {
		if (this.locked) return [];
		const module = this.#find(name);
		return module ? this.#procedures(module) : [];
	}

	/** What the host's Macros dialog lists, locked projects included (as in Office). */
	macros(): readonly VbaMacroInfo[] {
		return this.#project.modules.flatMap((module) =>
			macrosOf(module.name, this.#procedures(module)),
		);
	}

	/** The procedures that would run without a click once macros are enabled (the trust bar). */
	autoExecProcedures(): readonly { module: string; procedure: VbaProcedureInfo }[] {
		return this.#project.modules.flatMap((module) =>
			this.#procedures(module)
				.filter((procedure) => procedure.autoExec)
				.map((procedure) => ({ module: module.name, procedure })),
		);
	}

	/** The modules a run compiles: whole sources, locked projects included. */
	runnableModules(): readonly VbaRunnableModule[] {
		return this.#project.modules.map((module) => ({
			name: module.name,
			kind: MODULE_KIND[module.kind],
			source: module.source,
		}));
	}

	/** The first problem with `name` as a new name of a module (`except` being renamed). */
	checkModuleName(name: string, except?: string): VbaNameProblem | undefined {
		return checkVbaModuleName(name, this.#nameScope(except));
	}

	/** Adds a standard or class module (named `Module1`, `Class1`, ... unless `name` is given). */
	addModule(
		kind: 'standard' | 'class',
		options: { name?: string; code?: string } = {},
	): VbaModuleInfo {
		this.#editable();
		if (kind !== 'standard' && kind !== 'class')
			throw new VbaModelError(
				'unsupported-module',
				'Only standard and class modules can be added here; forms and document modules cannot.',
			);
		if (this.#project.modules.length >= this.#limits.maxModules)
			throw new VbaModelError(
				'limit-exceeded',
				`A project holds at most ${this.#limits.maxModules} modules.`,
			);
		const scope = this.#nameScope();
		const name = options.name ?? nextVbaModuleName(kind === 'standard' ? 'Module' : 'Class', scope);
		this.#checkName(name);
		const code = options.code ?? '';
		this.#checkCode(code);
		const module = createVbaModule({
			kind: kind === 'standard' ? 'procedural' : 'class',
			name,
			code,
		});
		this.#checkSource(module.source, undefined);
		this.#project.modules.push(module);
		this.#changed = true;
		return this.#parse(module).info;
	}

	/** Renames a standard, class or form module. */
	renameModule(name: string, newName: string): VbaModuleInfo {
		this.#editable();
		const module = this.#require(name);
		if (module.kind === 'document')
			throw new VbaModelError(
				'unsupported-module',
				'A document module takes its name from its sheet or document, so it is not renamed here.',
			);
		if (module.name === newName) return this.#parse(module).info;
		this.#checkName(newName, module.name);
		try {
			renameVbaModule(this.#project, module.name, newName);
		} catch (error) {
			throw codecError(error);
		}
		this.#checkSource(module.source, module);
		this.#parsed.delete(module);
		this.#changed = true;
		return this.#parse(module).info;
	}

	/** Removes a standard, class or form module (a form with its designer storage). */
	removeModule(name: string): void {
		this.#editable();
		const module = this.#require(name);
		if (module.kind === 'document')
			throw new VbaModelError('unsupported-module', 'A document module cannot be removed.');
		try {
			removeVbaModule(this.#project, module.name);
		} catch (error) {
			throw codecError(error);
		}
		this.#parsed.delete(module);
		this.#changed = true;
	}

	/** Replaces the code of a module (the header attributes are kept). */
	setModuleCode(name: string, code: string): VbaModuleInfo {
		this.#editable();
		const module = this.#require(name);
		if (module.readOnly)
			throw new VbaModelError('read-only-module', `The module ${module.name} is read-only.`);
		this.#checkCode(code);
		const source = splitVbaModuleSource(module.source).header + normalizeVbaCode(code);
		if (source === module.source) return this.#parse(module).info;
		this.#checkSource(source, module);
		module.source = source;
		this.#parsed.delete(module);
		this.#changed = true;
		return this.#parse(module).info;
	}

	/** The project as `vbaProject.bin` bytes. */
	toBytes(): Uint8Array {
		try {
			return writeVbaProject(this.#project);
		} catch (error) {
			throw codecError(error);
		}
	}

	#find(name: string): CodecModule | undefined {
		const key = name.toLowerCase();
		return this.#project.modules.find((module) => module.name.toLowerCase() === key);
	}

	#require(name: string): CodecModule {
		const module = this.#find(name);
		if (!module) throw new VbaModelError('unknown-module', `There is no module named ${name}.`);
		return module;
	}

	#parse(module: CodecModule): Parsed {
		const cached = this.#parsed.get(module);
		if (cached && cached.source === module.source) return cached;
		const { attributes, code } = splitVbaModuleSource(module.source);
		const parsed: Parsed = {
			source: module.source,
			info: {
				name: module.name,
				kind: MODULE_KIND[module.kind],
				code,
				attributes,
				readOnly: module.readOnly,
			},
		};
		this.#parsed.set(module, parsed);
		return parsed;
	}

	#procedures(module: CodecModule): VbaProcedureInfo[] {
		const parsed = this.#parse(module);
		parsed.procedures ??= listVbaProcedures(parsed.info.code, parsed.info, this.host);
		return parsed.procedures;
	}

	#editable(): void {
		if (this.locked)
			throw new VbaModelError('locked', 'The VBA project is locked, so it cannot be changed.');
	}

	#nameScope(except?: string) {
		return moduleNameScope(this.#project, this.host, except);
	}

	#checkName(name: string, except?: string): void {
		const problem = this.checkModuleName(name, except);
		if (problem) throw new VbaModelError('invalid-name', vbaNameProblemMessage(problem));
	}

	#checkCode(code: unknown): asserts code is string {
		if (typeof code !== 'string')
			throw new VbaModelError('invalid-argument', 'Module code must be text.');
		if (code.length > this.#limits.maxModuleChars)
			throw new VbaModelError(
				'limit-exceeded',
				`A module holds at most ${this.#limits.maxModuleChars} characters.`,
			);
		if (namesVbaModule(code))
			throw new VbaModelError(
				'invalid-code',
				'Code cannot set the module name (Attribute VB_Name); rename the module instead.',
			);
	}

	#checkSource(source: string, replacing: CodecModule | undefined): void {
		checkModuleSource(this.#project, this.#limits, source, replacing);
	}
}
