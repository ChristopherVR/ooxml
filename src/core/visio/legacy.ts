/** Legacy VSD import uses the shared binary codec, never an OOXML conversion. */
import { readVsdDrawing, type VsdPageData } from '@christophervr/ole2/vsd-reader';
import { transform } from './geometry';
import { decodeVisioPlainText } from './plain-text';
import { legacyGeometry, legacyTree } from './legacy-geometry';
import { normalizeVisioPageGeometry } from './page-scale';
import { diagnosticCollector } from './diagnostics';
import { VisioPackageError } from './package';
import { VISIO_MAX_GEOMETRY_COMMANDS, VISIO_MAX_SHAPES } from './scene-limits';
import type { ParseVsdxOptions } from './parser';
import type { VisioDocument, VisioShape, VisioText } from './model';

export type ParseLegacyVsdOptions = Pick<
	ParseVsdxOptions,
	'maxShapes' | 'maxShapeDepth' | 'maxGeometryCommands' | 'maxTextCharacters' | 'maxDiagnostics'
> & {
	limits?: Pick<NonNullable<ParseVsdxOptions['limits']>, 'maxInputBytes' | 'maxRuntimeMs'>;
};

function limit(value: number | undefined, fallback: number): number {
	const resolved = value ?? fallback;
	if (!Number.isSafeInteger(resolved) || resolved <= 0)
		throw new VisioPackageError(
			'INVALID_LIMIT',
			'Legacy Visio limits must be positive safe integers.',
		);
	return resolved;
}

/** Normalize explicit v11 values. Unresolved styles are visibly diagnosed.
 * Missing geometry, group ownership and foreign objects are not guessed.
 */
function normalizeLegacyVsd(
	document: { readonly pages: readonly VsdPageData[] },
	check: () => void,
	options: ParseLegacyVsdOptions = {},
): VisioDocument {
	const maxShapes = limit(options.maxShapes, VISIO_MAX_SHAPES);
	const maxDepth = limit(options.maxShapeDepth, 64);
	const maxGeometry = limit(options.maxGeometryCommands, VISIO_MAX_GEOMETRY_COMMANDS);
	const maxText = limit(options.maxTextCharacters, 5_000_000);
	const diagnostics = diagnosticCollector(limit(options.maxDiagnostics, 2_000));
	const report = diagnostics.report;
	let shapeCount = 0,
		geometryCount = 0,
		textCount = 0;
	report(
		'legacy-vsd-stored-values',
		'Legacy VSD v11 preview uses explicit stored values; masters, styles, layers, connections and background assignments are unresolved.',
	);
	const pages = document.pages.map((page) => {
		check();
		const pageId = String(page.id);
		const scale = page.scale;
		if (scale === undefined || !Number.isFinite(scale) || scale <= 0)
			throw new VisioPackageError(
				'LEGACY_PAGE_SCALE',
				`Legacy page ${pageId} has an unresolved or unsupported drawing scale.`,
			);
		if (
			!Number.isFinite(page.width) ||
			!Number.isFinite(page.height) ||
			!(page.width! > 0) ||
			!(page.height! > 0)
		)
			throw new VisioPackageError(
				'LEGACY_PAGE_GEOMETRY',
				`Legacy page ${pageId} has no usable explicit dimensions.`,
			);
		const width = page.width! * scale;
		const height = page.height! * scale;
		if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0)
			throw new VisioPackageError('LEGACY_PAGE_SCALE', 'The scaled page dimensions are invalid.');
		const flat: VisioShape[] = page.shapes.map((shape) => {
			check();
			const shapeId = String(shape.id),
				context = { pageId, shapeId };
			if (++shapeCount > maxShapes)
				throw new VisioPackageError('LIMIT_SHAPES', 'Legacy shape limit exceeded.');
			if (shape.kind === 'foreign')
				throw new VisioPackageError(
					'LEGACY_SHAPE_KIND',
					`Legacy shape ${shapeId} requires unresolved group ownership or foreign content.`,
				);
			if ([shape.masterPageId, shape.masterShapeId].some((id) => id !== 0xffffffff))
				throw new VisioPackageError(
					'LEGACY_SHAPE_DEPENDENCY',
					`Legacy shape ${shapeId} depends on an unresolved parent or master.`,
				);
			const t = shape.transform;
			if (
				!t ||
				shape.coordinateSpace !== 'shape-local' ||
				![t.pinX, t.pinY, t.width, t.height, t.localPinX, t.localPinY, t.angle].every(
					Number.isFinite,
				) ||
				t.width < 0 ||
				t.height < 0
			)
				throw new VisioPackageError(
					'LEGACY_SHAPE_GEOMETRY',
					`Legacy shape ${shapeId} has no usable explicit transform.`,
				);
			// As in a VSDX file: a ruler guide, an endless line, is kept but neither drawn nor printed.
			const guide = shape.kind === 'guide';
			if (guide) report('hidden-guide', 'Guide shapes are retained but hidden.', context);
			const geometry = guide
				? []
				: legacyGeometry(
						shape,
						t.width,
						t.height,
						(code, message) => report(code, message, context),
						() => {
							if (++geometryCount > maxGeometry)
								throw new VisioPackageError('LIMIT_GEOMETRY', 'Legacy geometry limit exceeded.');
						},
					);
			const storedText = shape.text ?? '';
			if (/[\u0000-\u0008\u000b-\u001f\u007f\ufffc]/u.test(storedText))
				throw new VisioPackageError(
					'LEGACY_TEXT_CONTROL',
					`Legacy shape ${shapeId} contains unresolved text fields or controls.`,
				);
			textCount += storedText.length;
			if (textCount > maxText)
				throw new VisioPackageError('LIMIT_TEXT', 'Legacy text limit exceeded.');
			report(
				'legacy-vsd-style-fallback',
				'Shape fill, line style and visibility are unresolved; preview uses an unfilled black outline.',
				context,
			);
			const plainText = decodeVisioPlainText(storedText);
			if (plainText)
				report(
					'legacy-vsd-text-fallback',
					'Text uses plain 12pt Arial in the shape bounds; character styles and the text-block transform are unresolved.',
					context,
				);
			const text: VisioText = {
				plainText,
				runs: plainText
					? [
							{
								text: plainText,
								fontFamily: 'Arial',
								fontSize: 1 / 6,
								color: '#000000',
								bold: false,
								italic: false,
								underline: false,
							},
						]
					: [],
				fontFamily: 'Arial',
				fontSize: 1 / 6,
				color: '#000000',
				horizontalAlign: 'left',
				verticalAlign: 'middle',
				transform: [1, 0, 0, 1, 0, 0],
				width: t.width,
				height: t.height,
				margins: { left: 0, right: 0, top: 0, bottom: 0 },
			};
			const matrix = transform(t.pinX, t.pinY, t.localPinX, t.localPinY, t.angle, t.flipX, t.flipY);
			if (!matrix.every(Number.isFinite))
				throw new VisioPackageError(
					'LEGACY_SHAPE_GEOMETRY',
					`Legacy shape ${shapeId} transform overflows.`,
				);
			return {
				id: shapeId,
				name: `Shape ${shapeId}`,
				kind: shape.kind === 'guide' ? 'shape' : shape.kind,
				rotation: { pinX: t.pinX, pinY: t.pinY, angle: t.angle },
				...(t.flipX && { flipX: true }),
				...(t.flipY && { flipY: true }),
				width: t.width,
				height: t.height,
				transform: matrix,
				geometry,
				style: {
					fill: 'none',
					lineColor: '#000000',
					lineWidth: 0.01,
					linePattern: 1,
					fillOpacity: 1,
					lineOpacity: 1,
					startArrow: 0,
					endArrow: 0,
				},
				text,
				hidden: guide,
				...(guide
					? { visibility: { layerHidden: false, guide, layerPrintSummary: 'unknown' as const } }
					: {}),
				children: [],
			};
		});
		const shapes = legacyTree(page, flat, maxDepth);
		normalizeVisioPageGeometry(shapes, scale, check);
		return {
			id: pageId,
			name: `Page ${pageId}`,
			width,
			height,
			...(scale === 1 ? {} : { drawingToPageScale: scale }),
			isBackground: page.background,
			shapes,
			connectors: [],
		};
	});
	if (!pages.length)
		throw new VisioPackageError('LEGACY_PAGE_GEOMETRY', 'Legacy drawing has no decoded pages.');
	return { format: 'vsd', pages, diagnostics: diagnostics.finish() };
}

/** Use the same deadlines for an explicit binary copy and the preview. Only the reader of ole2 is
 * needed for the preview; its document class also brings every editor. */
export function openLegacyVsd(
	input: Uint8Array | ArrayBuffer,
	options: ParseLegacyVsdOptions = {},
) {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const maxInput = limit(options.limits?.maxInputBytes, 32 * 1024 * 1024);
	const maxRuntime = limit(options.limits?.maxRuntimeMs, 10_000),
		start = Date.now();
	if (bytes.byteLength > maxInput)
		throw new VisioPackageError('LIMIT_INPUT', 'Legacy Visio input exceeds limit.');
	const check = () => {
		if (Date.now() - start >= maxRuntime)
			throw new VisioPackageError('LIMIT_RUNTIME', 'Legacy Visio processing deadline exceeded.');
	};
	try {
		const scene = normalizeLegacyVsd(readVsdDrawing(bytes), check, options);
		check();
		return { scene, check };
	} catch (error) {
		if (error instanceof VisioPackageError) throw error;
		throw new VisioPackageError(
			'INVALID_LEGACY_VSD',
			`Cannot decode legacy VSD: ${error instanceof Error ? error.message : String(error)}`,
		);
	}
}

/** The shared decoder performs bounded binary traversal. Runtime checks
 * surround synchronous decoding and cannot preempt that call. */
export function parseLegacyVsd(
	input: Uint8Array | ArrayBuffer,
	options: ParseLegacyVsdOptions = {},
): VisioDocument {
	return openLegacyVsd(input, options).scene;
}
