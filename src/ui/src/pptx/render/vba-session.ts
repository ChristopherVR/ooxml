import {
	getElementTextContent,
	type GroupPptxElement,
	type PptxElement,
	type PptxHandler,
	type PptxSlide,
} from 'ooxml-core/pptx';
import { hasUntrustedVbaProject, type ActiveContentCustomization } from 'ooxml-core/embedding';
import type { PresentationShapePort, VbaOfficeHost, VbaOfficeShape } from 'ooxml-core/vba/run';
import { ProductVba } from '../../vba/product';
import { canDrillDown, canInteractWithElement } from './element-locks';
import { walkAndPatchElements } from '../loader/element-patch-walker';
import type { ElementUpdate } from './element-update-batch';
import { buildInlineTextCommitPatch } from './inline-text-commit';
import { presentationProjects } from './vba-save';

type PowerPointVbaOptions = {
	readonly name: () => string | undefined;
	readonly locale: () => string;
	readonly readOnly: () => boolean;
	readonly slides: () => readonly PptxSlide[];
	readonly updateElements?: (
		updates: readonly ElementUpdate[],
		mayCommit: () => boolean,
	) => Promise<void>;
	readonly editingText?: () => boolean;
	/** The resolved `customization.activeContent` of the viewer. */
	readonly activeContent?: () => ActiveContentCustomization | undefined;
	readonly onChange: () => void;
};

export async function presentationOfficeHost(
	options: Pick<PowerPointVbaOptions, 'name' | 'slides'> &
		Partial<Pick<PowerPointVbaOptions, 'readOnly' | 'updateElements' | 'editingText'>>,
	signal?: AbortSignal,
	basic = false,
): Promise<VbaOfficeHost> {
	const { powerPointVbaHost, impressVbaHost, VbaHostError } = await import('ooxml-core/vba/run');
	const {
		presentationShapeProperties,
		presentationShapePatch,
		presentationFontRead,
		presentationFontPatch,
	} = await import('ooxml-core/pptx/editor/render/vba-shape');
	const revisions = new WeakMap<PptxElement, object>();
	const revision = (item: PptxElement) => {
		let token = revisions.get(item);
		if (!token) revisions.set(item, (token = {}));
		return token;
	};
	const currentSlide = (id: string) => {
		if (signal?.aborted) throw new VbaHostError(424);
		const matches = options.slides().filter((slide) => slide.id === id);
		if (matches.length !== 1 || !matches[0]) throw new VbaHostError(424);
		return matches[0];
	};
	function shapes(slideId: string, ancestors: readonly GroupPptxElement[] = []): VbaOfficeShape[] {
		if (ancestors.length > 64) throw new VbaHostError(7);
		const parent = ancestors.at(-1);
		const siblings = parent ? parent.children : currentSlide(slideId).elements;
		return siblings.map<VbaOfficeShape>((shape) => {
			const resolve = () => {
				let list: readonly PptxElement[] = currentSlide(slideId).elements;
				const path: GroupPptxElement[] = [];
				const find = (original: PptxElement) => {
					const matches = list.filter((candidate) => candidate.id === original.id);
					const item = matches[0];
					if (
						matches.length !== 1 ||
						!item ||
						item.type !== original.type ||
						item.shapeId !== original.shapeId
					)
						throw new VbaHostError(424);
					return item;
				};
				for (const ancestor of ancestors) {
					const group = find(ancestor);
					if (group.type !== 'group') throw new VbaHostError(424);
					path.push(group);
					list = group.children;
				}
				return { path, item: find(shape) };
			};
			const commit = async (
				target: PptxElement,
				patch: Partial<PptxElement>,
				path: GroupPptxElement[],
				run?: AbortSignal,
			) => {
				if (!options.updateElements || !options.readOnly) throw new VbaHostError(70);
				const root = path[0];
				const update: ElementUpdate = root
					? {
							slideId,
							elementId: root.id,
							patch: {
								children: walkAndPatchElements(root.children, (element) =>
									element === target ? ({ ...element, ...patch } as PptxElement) : element,
								),
							},
						}
					: { slideId, elementId: target.id, patch };
				const mayCommit = () => {
					if (
						signal?.aborted ||
						run?.aborted ||
						options.readOnly?.() !== false ||
						options.editingText?.()
					)
						return false;
					const latest = resolve();
					return latest.item === target && latest.path[0] === root;
				};
				try {
					if (!mayCommit()) throw new VbaHostError(70);
					await options.updateElements([update], mayCommit);
				} catch {
					throw new VbaHostError(70);
				}
			};
			const presentation: PresentationShapePort = {
				properties: () => presentationShapeProperties(resolve().item),
				async change(edit, run) {
					const { item, path } = resolve();
					if (path.length) throw new VbaHostError(70);
					const patch = presentationShapePatch(item, edit);
					if (!patch) throw new VbaHostError(70);
					const previous = revision(item);
					await commit(item, patch, path, run);
					const accepted = resolve().item;
					if (
						(item.type === 'shape' || item.type === 'text') &&
						(accepted.type === 'shape' || accepted.type === 'text') &&
						getElementTextContent(item) === getElementTextContent(accepted)
					) {
						revisions.set(accepted, previous);
					}
				},
			};
			const identity = {
				presentation,
				name: shape.name ?? shape.id,
				title: ['title', 'ctrtitle'].includes(shape.placeholderType?.toLowerCase() ?? ''),
				...(shape.shapeId !== undefined && { id: Number(shape.shapeId) }),
			};
			if (shape.type === 'group')
				return {
					...identity,
					get children() {
						const { path, item } = resolve();
						if (item.type !== 'group') throw new VbaHostError(424);
						return shapes(slideId, [...path, item]);
					},
				};
			if (shape.type !== 'shape' && shape.type !== 'text') return identity;
			const live = () => {
				const { item } = resolve();
				if (item.type !== 'shape' && item.type !== 'text') throw new VbaHostError(424);
				return item;
			};
			const writable = () => {
				if (
					!options.updateElements ||
					!options.readOnly ||
					options.readOnly() ||
					options.editingText?.()
				)
					throw new VbaHostError(70);
				const target = live();
				const { path } = resolve();
				if (
					path.some(
						(group) => !canDrillDown(group) || !canInteractWithElement(group, 'textEdit'),
					) ||
					!canInteractWithElement(target, 'textEdit') ||
					target.textSegments?.some(
						(run) => run.fieldType !== undefined || run.equationXml !== undefined,
					)
				)
					throw new VbaHostError(70);
				return { target, path };
			};
			return {
				...identity,
				revision: () => revision(live()),
				font: {
					read(span) {
						const state = presentationFontRead(live(), span);
						if (!state) throw new VbaHostError(438);
						return state;
					},
					async apply(span, format, run) {
						const { target, path } = writable();
						const patch = presentationFontPatch(target, span, format);
						if (!patch) throw new VbaHostError(70);
						const previous = revision(target);
						await commit(target, patch, path, run);
						const accepted = live();
						if (getElementTextContent(target) !== getElementTextContent(accepted))
							throw new VbaHostError(424);
						const state = presentationFontRead(accepted, span);
						if (
							!state ||
							Object.entries(format).some(([name, value]) => {
								const key = name as keyof typeof state.first;
								return state.mixed.includes(key) || state.first[key] !== value;
							})
						)
							throw new VbaHostError(70);
						revisions.set(accepted, previous);
					},
				},
				get text() {
					return getElementTextContent(live());
				},
				async replaceText(value: string, run?: AbortSignal) {
					const { target, path } = writable();
					const text = value.replace(/\r\n?|\v/g, '\n');
					if (getElementTextContent(target) === text) return;
					const patch = buildInlineTextCommitPatch(target, text);
					if (!patch) return;
					await commit(target, patch, path, run);
				},
			};
		});
	}
	const bind = basic ? impressVbaHost : powerPointVbaHost;
	return bind({
		name: () => options.name() ?? '',
		writableText: !!options.updateElements && !!options.readOnly,
		writableShapes: !!options.updateElements && !!options.readOnly,
		pages: () =>
			options.slides().map((slide, index) => ({
				name: slide.name || `Slide ${index + 1}`,
				get index() {
					return options.slides().indexOf(currentSlide(slide.id)) + 1;
				},
				...(slide.slideId !== undefined && { id: Number(slide.slideId) }),
				get shapes() {
					return shapes(slide.id);
				},
			})),
	});
}

/** A binding supplies its root and loaded handler; the document session owns consent and edits. */
export function mountPowerPointVba(host: HTMLElement, options: PowerPointVbaOptions) {
	// The suite can provide its own session for the nested vanilla viewer.
	if (host.closest('[data-office-vba]'))
		return { document(_handler: PptxHandler | null | undefined) {}, dispose() {} };
	const notices = host.ownerDocument.createElement('div');
	host.prepend(notices);
	host.setAttribute('data-office-vba', '');
	const message = host.ownerDocument.createElement('div');
	message.setAttribute('role', 'status');
	notices.append(message);
	let current: PptxHandler | null = null;
	let packageRevision: number | undefined;
	let revision: object | undefined;
	const vba = new ProductVba(
		host,
		() =>
			current && {
				product: 'powerpoint',
				appName: 'Microsoft PowerPoint',
				dialogs: host,
				notices,
				fileName: () => options.name() ?? '',
				locale: options.locale,
				readOnly: options.readOnly,
				activeContent: () => options.activeContent?.(),
				onChange: () => {
					revision = {};
					options.onChange();
				},
				onNotice: (notice) => {
					message.textContent = notice;
				},
				officeHost: (signal, basic) =>
					presentationOfficeHost(
						{
							...options,
							slides: () =>
								current?.getPresentationRevision?.() === packageRevision ? options.slides() : [],
						},
						signal,
						basic,
					),
			},
	);
	const document = (handler: PptxHandler | null | undefined) => {
		const opened = handler?.getPresentationRevision?.();
		if (current === (handler ?? null) && opened === packageRevision) return;
		packageRevision = opened;
		const previous = current && presentationProjects.get(current);
		if (current) presentationProjects.delete(current);
		current = handler ?? null;
		// Import Slides refreshes the package backing the same open deck. Its
		// existing editor still owns the project, including unsaved module edits.
		if (previous && handler && presentationProjects.get(handler) === previous) return;
		revision = undefined;
		message.textContent = '';
		const descriptor = handler?.getVbaDescriptor();
		const bytes = handler?.getVbaProject();
		const suspicious =
			!!descriptor && (descriptor.suspicious || (descriptor.hasProject && !descriptor.trusted));
		const showTrust = Boolean(bytes || suspicious);
		const basic = !showTrust && handler?.getBasicSource?.();
		vba.document(
			showTrust && descriptor
				? {
						suspicious,
						read: async () => {
							const { readVbaProjectBin } = await import('ooxml-core/vba');
							return bytes && descriptor.trusted
								? readVbaProjectBin(bytes, {
										host: 'powerpoint',
										signature: { signed: descriptor.signed, parts: descriptor.relatedParts },
									})
								: { status: 'none' };
						},
					}
				: basic
					? { basic: 'presentation', bytes: () => basic }
					: undefined,
			showTrust,
		);
		if (handler)
			presentationProjects.set(handler, {
				macroEnabled: descriptor?.macroEnabled ?? false,
				get format() {
					return current?.getPresentationFormat?.();
				},
				untrusted: hasUntrustedVbaProject(descriptor ?? undefined),
				get copyOnly() {
					return (
						vba.removesSignature ||
						!!descriptor?.suspicious ||
						!!current?.requiresPresentationCopy?.()
					);
				},
				get revision() {
					return revision ?? handler;
				},
				get hasProject() {
					return !!descriptor?.hasProject || vba.hasProjectChanges;
				},
				whenIdle: () => vba.whenIdle(),
				get runs() {
					return vba.runs;
				},
				prepareSave: (macroEnabled, recovery, extension) =>
					vba.preparePresentationEdit(macroEnabled, recovery, extension),
			});
	};
	return {
		document,
		dispose() {
			document(null);
			vba.destroy();
			notices.remove();
			host.removeAttribute('data-office-vba');
		},
	};
}
