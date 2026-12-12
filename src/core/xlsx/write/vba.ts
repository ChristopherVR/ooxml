import type { Workbook } from '../model';
import type { SaveXlsxOptions } from './save';

/** The bytes of the workbook's VBA project as loaded, if it has one. Never parsed or run here. */
export function workbookVbaProject(workbook: Workbook): Uint8Array | undefined {
	const name = workbook.vba?.partName;
	return name ? workbook.source?.parts.get(name) : undefined;
}

/** Resolves the target package family separately from whether it can carry macros. */
export function xlsxPackageExtension(
	workbook: Workbook,
	macroEnabled: boolean,
	packageKind?: SaveXlsxOptions['packageKind'],
) {
	// Excel has no macro-free add-in extension, even when the project is removed.
	if (packageKind === undefined && workbook.format === 'xlam') return 'xlam';
	if (
		packageKind === 'template' ||
		(packageKind === undefined && (workbook.format === 'xltx' || workbook.format === 'xltm'))
	)
		return macroEnabled ? 'xltm' : 'xltx';
	return macroEnabled ? 'xlsm' : 'xlsx';
}

/** The extension `saveXlsx` writes for this package family and VBA policy. */
export function xlsxSaveExtension(
	workbook: Workbook,
	options: SaveXlsxOptions = {},
): ReturnType<typeof xlsxPackageExtension> {
	const vba = workbook.vba;
	const project = options.vbaProject === undefined ? vba?.trusted === true : !!options.vbaProject;
	return xlsxPackageExtension(
		workbook,
		project || (vba?.macroEnabled === true && vba.macroSheets),
		options.packageKind,
	);
}
