/**
 * The VBA project of a Visio package, read through the shared `opc/vba` inspection with the
 * package's own limits. The project is described and kept, never parsed or run.
 */
import { isMacroEnabledMainType, isVbaProjectPartName } from '../opc/vba-content-types';
import {
	inspectVbaPackage,
	vbaDescriptor,
	type VbaDescriptor,
	type VbaPackageReader,
} from '../opc/vba-part';
import { VisioPackage, type VisioPackageLimits } from './package';

const utf8 = new TextDecoder();

/** A reader over an open, bounded Visio package. */
export function visioPackageReader(pkg: VisioPackage): VbaPackageReader {
	return {
		names: pkg.paths(),
		text: async (name) => (pkg.has(name) ? utf8.decode(await pkg.readBytes(name)) : undefined),
	};
}

/** The macros of a package whose main part has `mainType`, or undefined when it has none. */
export async function readVisioVba(
	pkg: VisioPackage,
	mainType: string | undefined,
): Promise<VbaDescriptor | undefined> {
	if (!isMacroEnabledMainType(mainType) && !pkg.paths().some(isVbaProjectPartName))
		return undefined;
	return vbaDescriptor(await inspectVbaPackage(visioPackageReader(pkg)));
}

/** The bytes of a drawing's VBA project, if it has one, read under the package limits. */
export async function readVisioVbaProject(
	input: Uint8Array | ArrayBuffer,
	limits: Partial<VisioPackageLimits> = {},
): Promise<Uint8Array | undefined> {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const pkg = await VisioPackage.open(bytes, limits, 1);
	const info = await inspectVbaPackage(visioPackageReader(pkg));
	return info.partName ? new Uint8Array(await pkg.readBytes(info.partName)) : undefined;
}
