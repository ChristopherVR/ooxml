/**
 * Saves a project model into its package and creates a project for a package that has none. The
 * package change is `setVbaProjectInPackage` of `ooxml-core/opc/vba`, which keeps the trust rule:
 * the file type becomes macro-enabled when a project is added, and a changed project's signatures
 * are dropped with a `signatures-removed` notice (Office cannot re-sign it here).
 */
import { createVbaProject, type VbaHost } from '@christophervr/ole2/vba';
import {
	inspectVbaPackage,
	setVbaProjectInPackage,
	zipPackageReader,
	type VbaEditNotice,
} from '../opc/vba';
import { openZip, type ZipLimits } from '../opc/zip-limits';
import { VbaModelError } from './errors';
import { resolveVbaModelLimits, type VbaModelLimits } from './limits';
import { checkVbaModuleName, vbaNameProblemMessage } from './names';
import { VbaProjectModel } from './project';
import { projectModel } from './project-state';
import type { VbaHostProduct } from './types';

export interface CreateVbaProjectOptions {
	/** The project name; `VBAProject` (`Project` in Word) by default. */
	readonly name?: string;
	/**
	 * The document modules: Excel's workbook module first, then one per sheet, by code name
	 * (`ThisWorkbook`, `Sheet1`, ...); Word's `ThisDocument`. The host's defaults otherwise.
	 */
	readonly documentModules?: readonly string[];
	readonly limits?: Partial<VbaModelLimits>;
}

/** A new, empty project for a document of `host` that has none yet (the Macros dialog's Create). */
export function createVbaProjectModel(
	host: VbaHostProduct,
	options: CreateVbaProjectOptions = {},
): VbaProjectModel {
	const limits = resolveVbaModelLimits(options.limits);
	const names = options.documentModules ?? [];
	const seen: string[] = [];
	for (const name of names) {
		const problem = checkVbaModuleName(name, { modules: seen });
		if (problem) throw new VbaModelError('invalid-name', vbaNameProblemMessage(problem));
		seen.push(name);
	}
	if (names.length > limits.maxModules)
		throw new VbaModelError(
			'limit-exceeded',
			`A project holds at most ${limits.maxModules} modules.`,
		);
	const project = createVbaProject({
		host: host satisfies VbaHost,
		...(options.name === undefined ? {} : { name: options.name }),
		...(options.documentModules ? { documentModules: options.documentModules } : {}),
	});
	return projectModel({
		project,
		host,
		limits,
		signature: { signed: false, parts: [] },
		created: true,
	});
}

export interface SaveVbaProjectOptions {
	/** The main part the product loaded (see `VbaEditOptions.mainPart`). */
	readonly mainPart?: string;
	/**
	 * Word only: keep the document's VBA supplemental data (`vbaData.xml`, its macro key and
	 * toolbar bindings) with the changed project, as Word does. Default true; false resets it.
	 */
	readonly keepWordVbaData?: boolean;
	/** Limits on the package archive; the shared ZIP defaults otherwise. */
	readonly zip?: ZipLimits;
}

export interface SaveVbaProjectResult {
	/** The package; the input itself when the project did not change. */
	readonly bytes: Uint8Array;
	readonly changed: boolean;
	/** What the save did that the user should be told (`signatures-removed` above all). */
	readonly notices: readonly VbaEditNotice[];
	/** The file extension (no dot) the saved package should carry, when it changed. */
	readonly extension?: string;
}

/** The text of Word's `vbaData.xml`, when the package has one. */
async function wordVbaData(
	bytes: Uint8Array,
	options: SaveVbaProjectOptions,
): Promise<string | undefined> {
	const zip = await openZip(bytes, options.zip ?? {});
	const info = await inspectVbaPackage(zipPackageReader(zip), options.mainPart);
	const part = info.product === 'word' ? info.dataParts[0] : undefined;
	return part === undefined ? undefined : zip.file(part)?.async('string');
}

/**
 * Writes `project` into the package it was read from (or adds it to one without a project). An
 * unchanged project leaves the package as it is.
 */
export async function saveVbaProject(
	input: Uint8Array | ArrayBuffer,
	project: VbaProjectModel,
	options: SaveVbaProjectOptions = {},
): Promise<SaveVbaProjectResult> {
	if (!(project instanceof VbaProjectModel))
		throw new VbaModelError(
			'invalid-argument',
			'Save a project read or created by ooxml-core/vba.',
		);
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	if (!project.changed) return { bytes, changed: false, notices: [] };
	const data =
		project.host === 'word' && options.keepWordVbaData !== false
			? await wordVbaData(bytes, options)
			: undefined;
	const { bytes: saved, edit } = await setVbaProjectInPackage(bytes, project.toBytes(), {
		...(options.zip ? { zip: options.zip } : {}),
		...(options.mainPart ? { mainPart: options.mainPart } : {}),
		...(data === undefined ? {} : { wordVbaData: data }),
	});
	return {
		bytes: saved,
		changed: true,
		notices: edit.notices,
		...(edit.extension ? { extension: edit.extension } : {}),
	};
}
