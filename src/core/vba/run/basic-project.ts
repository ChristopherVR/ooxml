import type { ZipLimits } from '../../opc/zip-limits';
import type { BasicModuleSelection } from '../basic-library';
import type { BasicDocumentKind } from '../basic-source';
import { basicVbaModule } from './basic-module';
import type { VbaRunProgram } from './runner';
import { VbaProtocolError } from './wire';

/**
 * Prepare just the named VBA-compatible modules from an unsigned OpenDocument.
 * Libraries share one project namespace. Calls may use Module.Procedure.
 * Does not grant trust, load a Worker, follow event bindings or execute code.
 */
export async function readBasicVbaProject(
	input: Uint8Array | ArrayBuffer,
	kind: BasicDocumentKind,
	selection: readonly BasicModuleSelection[],
	limits: ZipLimits = {},
): Promise<Pick<VbaRunProgram, 'modules' | 'projectName'>> {
	const { groupBasicModules, readBasicLibraries } = await import('../basic-library');
	const { openBasicPackage } = await import('../basic-source');
	const groups = groupBasicModules(selection);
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
	for (const sources of libraries.values())
		for (const [name, source] of sources) modules.push(basicVbaModule(name, source));
	const library = libraries.keys().next().value;
	return library && library.length <= 255 && libraries.size === 1
		? { projectName: library, modules }
		: { modules };
}
