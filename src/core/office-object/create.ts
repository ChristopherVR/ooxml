import type { OfficeObjectKind } from './types';

/**
 * A new, empty object of `kind`: the smallest package the format's own writer makes. The writer is
 * loaded when an object of its kind is first created, through a module that names what it needs: an
 * `import()` of the format's entry would keep all of that entry in an application's bundle.
 */
export async function createOfficeObject(kind: OfficeObjectKind): Promise<Uint8Array> {
	switch (kind) {
		case 'docx':
			return (await import('./new-document')).newDocument();
		case 'xlsx':
			return (await import('./new-workbook')).newWorkbook();
		case 'pptx':
			return (await import('./new-presentation')).newPresentation();
		case 'vsdx':
			return (await import('./new-drawing')).newDrawing();
	}
}
