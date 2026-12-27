import { embeddableOfficePackageFormat, type EmbeddableOfficePackage } from '../opc/index';

/** The objects Insert Object can create: each has a writer and an editor in this repository. */
export type OfficeObjectKind = EmbeddableOfficePackage['extension'];

/** In the order the list shows them, as the names are sorted in Office's own list. */
export const OFFICE_OBJECT_KINDS: readonly OfficeObjectKind[] = ['xlsx', 'pptx', 'docx', 'vsdx'];

/** The ProgID, content type and extension an object of this kind is embedded with. */
export function officeObjectFormat(kind: OfficeObjectKind): EmbeddableOfficePackage {
	const format = embeddableOfficePackageFormat(kind);
	if (!format) throw new Error(`No object can be created for ${String(kind)}.`);
	return format;
}
