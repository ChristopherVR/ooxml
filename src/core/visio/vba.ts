/**
 * The VBA project of a Visio package, read through the shared `opc/vba` inspection with the
 * package's own limits. The project is described and kept, never parsed or run; the inspection is
 * loaded only for a package that shows a sign of macros.
 */
import { isVbaProjectPartName, mayBeMacroEnabledType } from '../opc/vba-content-types';
import type { VbaDescriptor, VbaPackageInfo, VbaPackageReader } from '../opc/vba-part';
import { VisioPackage, type VisioPackageLimits } from './package';

const utf8 = new TextDecoder();

/** A reader over an open, bounded Visio package. */
function visioPackageReader(pkg: VisioPackage): VbaPackageReader {
	return {
		names: pkg.paths(),
		text: async (name) => (pkg.has(name) ? utf8.decode(await pkg.readBytes(name)) : undefined),
	};
}

async function inspect(pkg: VisioPackage): Promise<VbaPackageInfo> {
	const { inspectVbaPackage } = await import('../opc/vba');
	return inspectVbaPackage(visioPackageReader(pkg));
}

/** The macros of a package whose main part has `mainType`, or undefined when it has none. */
export async function readVisioVba(
	pkg: VisioPackage,
	mainType: string | undefined,
): Promise<VbaDescriptor | undefined> {
	if (!mayBeMacroEnabledType(mainType) && !pkg.paths().some(isVbaProjectPartName)) return undefined;
	const { vbaDescriptor } = await import('../opc/vba');
	return vbaDescriptor(await inspect(pkg));
}

/** The bytes of a drawing's VBA project, if it has one, read under the package limits. */
export async function readVisioVbaProject(
	input: Uint8Array | ArrayBuffer,
	limits: Partial<VisioPackageLimits> = {},
): Promise<Uint8Array | undefined> {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const pkg = await VisioPackage.open(bytes, limits, 1);
	const info = await inspect(pkg);
	return info.partName ? new Uint8Array(await pkg.readBytes(info.partName)) : undefined;
}
