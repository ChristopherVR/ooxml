/**
 * The VBA project of a Visio package, read through the shared `opc/vba` inspection with the
 * package's own limits. The project is described and kept, never parsed or run; the inspection is
 * loaded only for a package that shows a sign of macros.
 */
import { readShownVba } from '../opc/vba-sign';
import type { VbaLoad } from '../opc/vba-product';
import { VisioPackage, type VisioPackageLimits } from './package';

/** The macros of a package whose main part has `mainType`, and the warning a load shows. */
export async function readVisioVba(
	pkg: VisioPackage,
	mainType: string | undefined,
	documentPart: string,
): Promise<VbaLoad> {
	const rels = (await pkg.relationships(documentPart)).values();
	return readShownVba(mainType, rels, pkg.paths(), (vba) => vba.bytesPackageReader(pkg), 'drawing');
}

/** The bytes of a drawing's VBA project, if it has one, read under the package limits. */
export async function readVisioVbaProject(
	input: Uint8Array | ArrayBuffer,
	limits: Partial<VisioPackageLimits> = {},
): Promise<Uint8Array | undefined> {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const pkg = await VisioPackage.open(bytes, limits, 1);
	const vba = await import('../opc/vba');
	const name = await vba.vbaProjectPart(vba.bytesPackageReader(pkg));
	return name ? new Uint8Array(await pkg.readBytes(name)) : undefined;
}
