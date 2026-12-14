import type { ZipLimits } from '../../opc/zip-limits';
import type { BasicModuleSelection } from '../basic-library';
import type { BasicDocumentKind } from '../basic-source';
import { basicVbaModule, plainBasicModule } from './basic-module';
import type { VbaRunProgram } from './runner';
import { VbaProtocolError } from './wire';

/**
 * Prepare selected VBA-compatible or explicitly marked plain Basic modules from an unsigned OpenDocument.
 * Libraries share one project namespace. Calls may use Library.Module.Procedure.
 * Does not grant trust, load a Worker, follow event bindings or execute code.
 */
export async function readBasicVbaProject(
	input: Uint8Array | ArrayBuffer,
	kind: BasicDocumentKind,
	selection: readonly (BasicModuleSelection & { readonly dialect?: 'basic' })[],
	limits: ZipLimits = {},
): Promise<Pick<VbaRunProgram, 'modules' | 'projectName'>> {
	const { groupBasicModules, readBasicLibraries } = await import('../basic-library');
	const { openBasicPackage } = await import('../basic-source');
	const groups = groupBasicModules(selection);
	const plain = new Set<string>();
	for (const entry of selection) {
		if (entry.dialect === 'basic') plain.add(entry.name);
		else if (entry.dialect !== undefined) throw new VbaProtocolError('Unknown Basic dialect.');
	}
	const names = new Set<string>();
	for (const modules of groups.values()) {
		for (const name of modules) {
			if (name.length > 255 || names.has(name.toLowerCase()))
				throw new VbaProtocolError('Expected unique Basic module names of at most 255 characters.');
			names.add(name.toLowerCase());
		}
	}
	const { zip, type } = await openBasicPackage(input, kind, limits);
	const libraries = await readBasicLibraries(zip, type, groups);
	const modules = [];
	for (const [basicLibrary, sources] of libraries)
		for (const [name, source] of sources) {
			const module = plain.has(name)
				? plainBasicModule(name, source)
				: basicVbaModule(name, source);
			modules.push({ ...module, basicLibrary });
		}
	const library = libraries.keys().next().value;
	return library && library.length <= 255 && libraries.size === 1
		? { projectName: library, modules }
		: { modules };
}
