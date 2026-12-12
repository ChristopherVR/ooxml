import { officeArtPreset } from '../../../../drawingml/office-art-presets';
export { CONNECTOR_TYPES } from '../../../../drawingml/office-art-presets';

/**
 * Map an MSOSPT value to a preset geometry name.
 *
 * @param spt - The OfficeArt shape type from the FSP record instance.
 * @returns Preset name; unknown types fall back to "rect".
 */
export function presetForShapeType(spt: number): string {
	return officeArtPreset(spt) ?? 'rect';
}

/** True when the shape type is a text box. */
export function isTextBoxType(spt: number): boolean {
	return spt === 202;
}
