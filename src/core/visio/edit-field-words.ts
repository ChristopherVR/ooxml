import { openEditablePackage, writeEditedPackage } from './edit-package';
import { serializeEditedXml } from './edit-text';
import type { TextSizeTarget } from './edit-text-size';
import type { VisioShape } from './model';
import { DEFAULTS, VisioPackageError, type VisioPackageLimits } from './package-common';
import { parseVsdx } from './parser';
import { visioXml } from './parts';
import { attribute, children } from './sheet';

interface Result {
	bytes: Uint8Array;
	changedParts: readonly string[];
	diagnostics: readonly { code: string; message: string }[];
}
interface Budget {
	limits?: Partial<VisioPackageLimits>;
	maxOutputBytes?: number;
}
/** A field in the text of a shape, and what it was saved with. */
interface Shown {
	readonly words: string;
	/** Value, unit and picture of its row, as far as the shape has them itself. */
	readonly source: string;
}
/** Fields by their index, by shape ID. */
type PageFields = ReadonlyMap<string, ReadonlyMap<string, Shown>>;

const fieldsOf = (shape: Element): Element[] =>
	children(shape, 'Text').flatMap((text) => children(text, 'fld'));

function pageFields(root: Element): PageFields {
	const page = new Map<string, Map<string, Shown>>();
	for (const field of Array.from(root.getElementsByTagName('fld'))) {
		const shape = field.parentNode?.parentNode as Element | null;
		const id = shape?.localName === 'Shape' ? attribute(shape, 'ID') : undefined;
		if (!shape || id === undefined || page.has(id)) continue;
		const rows = children(shape, 'Section')
			.filter((section) => attribute(section, 'N') === 'Field')
			.flatMap((section) => children(section, 'Row'));
		page.set(
			id,
			new Map(
				fieldsOf(shape).map((own) => {
					const index = attribute(own, 'IX') ?? '0';
					const row = rows.find((item) => (attribute(item, 'IX') ?? '0') === index);
					const cells = children(row, 'Cell').filter((cell) =>
						['Value', 'Format'].includes(attribute(cell, 'N') ?? ''),
					);
					const source = JSON.stringify(
						cells.map((cell) => ['N', 'V', 'U', 'E'].map((name) => attribute(cell, name) ?? null)),
					);
					return [index, { words: own.textContent ?? '', source }] as const;
				}),
			),
		);
	}
	return page;
}

/**
 * Remembers what the text fields of the pages are written with, before an edit. The result, called
 * after it, gives the shapes with a field whose value changed while its words did not. Undefined
 * when no page has a field in a text of its own.
 */
export function noteFields(
	roots: ReadonlyMap<string, Element>,
): (() => TextSizeTarget[]) | undefined {
	const before = new Map([...roots].map(([pageId, root]) => [pageId, pageFields(root)]));
	if (![...before.values()].some((page) => page.size)) return undefined;
	return () =>
		[...roots].flatMap(([pageId, root]) =>
			[...pageFields(root)].flatMap(([shapeId, fields]) => {
				const was = before.get(pageId)?.get(shapeId);
				return [...fields].some(([index, { words, source }]) => {
					const old = was?.get(index);
					return old && old.source !== source && old.words === words;
				})
					? [{ pageId, shapeId }]
					: [];
			}),
		);
}

/** The shapes of a page and those in its groups, by ID. */
function shapesById(shapes: readonly VisioShape[]): ReadonlyMap<string, VisioShape> {
	const all = [...shapes];
	for (const shape of all) all.push(...shape.children);
	return new Map(all.map((shape) => [shape.id, shape]));
}

/**
 * Writes the words of the fields of `targets` again, as the text shows them now. Visio formats a
 * field anew when it opens the file; a reader that takes the words as they are saved does not. A
 * picture that is not known here leaves the words as they were.
 */
export async function refreshFieldWords<T extends Result>(
	targets: readonly TextSizeTarget[],
	result: T,
	options: Budget,
	deadline: number,
): Promise<T> {
	try {
		return await writeFieldWords(targets, result, options, deadline);
	} catch (error) {
		// The edit itself is sound, and its fields hold their new values.
		if (!(error instanceof VisioPackageError)) throw error;
		return {
			...result,
			diagnostics: [
				...result.diagnostics,
				{
					code: 'edit-field-words-kept',
					message: `Text fields kept the words they were saved with: ${error.message}`,
				},
			],
		};
	}
}

async function writeFieldWords<T extends Result>(
	targets: readonly TextSizeTarget[],
	result: T,
	options: Budget,
	deadline: number,
): Promise<T> {
	const check = () => {
		if (Date.now() >= deadline) throw new VisioPackageError('LIMIT_RUNTIME', 'Deadline exceeded.');
	};
	const limits = {
		...DEFAULTS,
		...options.limits,
		maxInputBytes: Math.max(DEFAULTS.maxInputBytes, result.bytes.length),
		maxRuntimeMs: Math.max(1, deadline - Date.now()),
	};
	const model = await parseVsdx(result.bytes, {
		limits,
		pages: [...new Set(targets.map(({ pageId }) => pageId))],
	});
	const { pkg, parts, pages } = await openEditablePackage(
		result.bytes,
		limits,
		check,
		false,
		undefined,
		1,
	);
	const changed = new Set<string>();
	for (const page of model.pages) {
		const path = pages.get(page.id);
		const wanted = new Set(
			targets.filter(({ pageId }) => pageId === page.id).map(({ shapeId }) => shapeId),
		);
		if (!path || !wanted.size) continue;
		const root = await visioXml(pkg, path, 'PageContents');
		const shown = shapesById(page.shapes);
		for (const shape of Array.from(root.getElementsByTagName('Shape'))) {
			check();
			const id = attribute(shape, 'ID') ?? '';
			if (!wanted.has(id)) continue;
			const text = shown.get(id)?.text;
			const written = fieldsOf(shape);
			if (!text || text.fields?.length !== written.length) continue;
			for (const [at, { start, end, cached }] of text.fields.entries()) {
				const words = text.plainText.slice(start, end);
				const field = written.at(at);
				if (!field || words === cached || field.textContent !== cached) continue;
				field.textContent = words;
				changed.add(path);
			}
		}
		if (changed.has(path)) parts.set(path, serializeEditedXml(root, limits, check).bytes);
	}
	if (!changed.size) return result;
	return {
		...result,
		bytes: await writeEditedPackage(
			parts,
			options.maxOutputBytes ?? limits.maxInputBytes,
			deadline,
			check,
		),
		changedParts: [...new Set([...result.changedParts, ...changed])],
	};
}
