import type { VisioMetafileTreeConverter } from './convert-metafile';
import { loadModule } from './load-module';
import { readVisioImage, type VisioImageOptions } from './media';
import { readEmbeddedChartObject } from './prepare-embedded';
import { readEmbeddedEquationPreview } from './prepare-equation-object';
import { readEmbeddedOleObject } from './ole-object';
import type { VisioPackage } from './package';
import type { RawShape, Report } from './sheet';

/** Resolve assets before master expansion, so all instances share one validated byte array. */
export async function prepareImages(
	shapes: RawShape[],
	pkg: VisioPackage,
	sourcePart: string,
	report: Report,
	options?: VisioImageOptions,
	converter?: VisioMetafileTreeConverter,
): Promise<void> {
	for (const shape of shapes) {
		if (shape.deleted) continue;
		const localReport: Report = (code, message, extra) =>
			report(code, message, { part: sourcePart, shapeId: shape.id, ...extra });
		if (shape.foreignData) {
			const type = shape.foreignData.getAttribute('ForeignType');
			if (type === 'EnhMetaFile' || type === 'MetaFile') {
				// Most drawings have no metafile.
				const metafiles = await loadModule(() => import('./prepare-metafiles'));
				const drawn = await metafiles.inspectEmbeddedVisioMetafile(
					pkg,
					sourcePart,
					shape.foreignData,
					localReport,
					converter,
				);
				if (drawn?.vector) shape.foreignVector = drawn.vector;
				if (drawn?.image) shape.image = drawn.image;
				if (drawn?.leftOut) shape.leftOut = true;
			} else if (type === 'Object') {
				const equation = await readEmbeddedEquationPreview(
					pkg,
					sourcePart,
					shape.foreignData,
					localReport,
				);
				if (equation) shape.image = equation;
				else {
					const embedded = await readEmbeddedChartObject(
						pkg,
						sourcePart,
						shape.foreignData,
						localReport,
					);
					if (embedded) shape.embeddedObject = embedded;
					else {
						const ole = await readEmbeddedOleObject(
							pkg,
							sourcePart,
							shape.foreignData,
							localReport,
							options,
							converter,
						);
						if (ole) {
							shape.oleObject = ole.object;
							if (ole.image) shape.image = ole.image;
							if (ole.vector) shape.foreignVector = ole.vector;
						}
					}
				}
			} else {
				const image = await readVisioImage(
					pkg,
					sourcePart,
					shape.foreignData,
					localReport,
					options,
				);
				if (image) shape.image = image;
			}
		}
		await prepareImages(shape.children, pkg, sourcePart, report, options, converter);
	}
}
