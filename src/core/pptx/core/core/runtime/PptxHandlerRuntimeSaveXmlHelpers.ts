import { XmlObject, PptxSlide, PptxElement } from '../../types';
import { buildGuideListExtension, P14_GUIDE_URI, P15_GUIDE_URI } from '../../utils/guide-utils';
import { safeResolveZipPath } from '../../utils/safe-path';
import { xmlPath } from '../../utils/xml-access';
import { shapeTreeTagOf } from './added-template-shapes';
import { noteRemovedTemplateShape, replaceTemplateShapePosition } from './template-sp-tree-order';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveMediaTimingWrite';
import { shownLayoutPath } from '../../utils/room-layout-name';

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/**
	 * Tracks the latest attached node per `(spTree, element.id)` so an undone
	 * inherited template edit (whose `rawXml` still points to the pre-edit node,
	 * even across a rename) replaces the right slot in the template tree.
	 */
	private readonly attachedTemplateNodes = new WeakMap<XmlObject, Map<string, XmlObject>>();
	/**
	 * Recursively walk an XML object tree and deduplicate extension list entries
	 * by `@_uri`. When multiple `a:ext` or `p:ext` entries share the same URI,
	 * only the last one is kept (which reflects the most recently written state).
	 * This prevents extension entries from being duplicated across save cycles.
	 */
	protected deduplicateExtensionLists(node: unknown): void {
		if (node === null || node === undefined || typeof node !== 'object') {
			return;
		}
		if (Array.isArray(node)) {
			for (const item of node) {
				this.deduplicateExtensionLists(item);
			}
			return;
		}

		const obj = node as XmlObject;
		for (const [key, value] of Object.entries(obj)) {
			// Check for extLst nodes (a:extLst, p:extLst, etc.)
			const localName = this.compatibilityService.getXmlLocalName(key);
			if (localName === 'extLst' && value && typeof value === 'object') {
				const extLst = value as XmlObject;
				// Find the ext array key (a:ext, p:ext, etc.)
				for (const extKey of Object.keys(extLst)) {
					const extLocalName = this.compatibilityService.getXmlLocalName(extKey);
					if (extLocalName !== 'ext') {
						continue;
					}

					const rawExts = extLst[extKey];
					if (!rawExts) {
						continue;
					}

					const extsArray = (Array.isArray(rawExts) ? rawExts : [rawExts]).filter(
						(ext): ext is XmlObject => typeof ext === 'object' && ext !== null,
					);
					if (extsArray.length <= 1) {
						continue;
					}

					// Deduplicate by URI, keeping last occurrence
					const seenUris = new Map<string, number>();
					for (let i = 0; i < extsArray.length; i++) {
						const ext = extsArray[i] as XmlObject | undefined;
						const uri = String(ext?.['@_uri'] || '').trim();
						if (uri.length > 0) {
							seenUris.set(uri, i);
						}
					}

					// Only deduplicate if we found duplicates
					if (seenUris.size < extsArray.length) {
						const keepIndexes = new Set(seenUris.values());
						// Also keep entries without a URI (they cannot be deduped)
						for (let i = 0; i < extsArray.length; i++) {
							const ext = extsArray[i] as XmlObject | undefined;
							const uri = String(ext?.['@_uri'] || '').trim();
							if (uri.length === 0) {
								keepIndexes.add(i);
							}
						}
						const dedupedExts = extsArray.filter((_ext: unknown, idx: number) =>
							keepIndexes.has(idx),
						);
						extLst[extKey] = dedupedExts.length === 1 ? dedupedExts[0] : dedupedExts;
					}
				}
			}

			// Recurse into child nodes
			this.deduplicateExtensionLists(value);
		}
	}

	/**
	 * Write drawing guides back to the slide's extension list.
	 *
	 * Removes any existing guide extensions (p14/p15) and, if the slide
	 * has guides, inserts a new `p14:sldGuideLst` extension entry.
	 */
	protected applySlideDrawingGuides(slideNode: XmlObject, slide: PptxSlide): void {
		let extLst = slideNode['p:extLst'] as XmlObject | undefined;

		// Remove existing guide extensions
		if (extLst) {
			const extKey = Object.keys(extLst).find((k) => {
				const ln = this.compatibilityService.getXmlLocalName(k);
				return ln === 'ext';
			});
			if (extKey) {
				const rawExts = extLst[extKey];
				const extsArray = Array.isArray(rawExts)
					? (rawExts as XmlObject[])
					: rawExts
						? [rawExts as XmlObject]
						: [];
				const filtered = extsArray.filter((ext) => {
					const uri = String(ext['@_uri'] ?? '');
					return uri !== P14_GUIDE_URI && uri !== P15_GUIDE_URI;
				});
				if (filtered.length !== extsArray.length) {
					extLst[extKey] =
						filtered.length === 0 ? undefined : filtered.length === 1 ? filtered[0] : filtered;
				}
			}
		}

		// Add guide extension if slide has guides
		if (slide.guides && slide.guides.length > 0) {
			if (!extLst) {
				extLst = {};
				slideNode['p:extLst'] = extLst;
			}
			const guideExt = buildGuideListExtension(slide.guides);
			const extKey =
				Object.keys(extLst).find((k) => {
					const ln = this.compatibilityService.getXmlLocalName(k);
					return ln === 'ext';
				}) ?? 'p:ext';
			const rawExts = extLst[extKey];
			const extsArray = Array.isArray(rawExts)
				? (rawExts as XmlObject[])
				: rawExts
					? [rawExts as XmlObject]
					: [];
			extsArray.push(guideExt);
			extLst[extKey] = extsArray.length === 1 ? extsArray[0] : extsArray;
		}
	}

	protected resolveLayoutPathForSlide(slidePath: string): string | undefined {
		const slideRels = this.slideRelsMap.get(slidePath);
		if (!slideRels) {
			return undefined;
		}

		for (const [, target] of slideRels.entries()) {
			if (!target.includes('slideLayout')) {
				continue;
			}
			const slideDir = slidePath.substring(0, slidePath.lastIndexOf('/') + 1);
			const resolved = safeResolveZipPath(slideDir, target);
			if (resolved !== null) {
				return resolved;
			}
		}
		return undefined;
	}

	protected resolveMasterPathForLayout(layoutPath: string): string | undefined {
		const layoutRels = this.slideRelsMap.get(layoutPath);
		if (!layoutRels) {
			return undefined;
		}

		for (const [, target] of layoutRels.entries()) {
			if (!target.includes('slideMaster')) {
				continue;
			}
			const layoutDir = layoutPath.substring(0, layoutPath.lastIndexOf('/') + 1);
			const resolved = safeResolveZipPath(layoutDir, target);
			if (resolved !== null) {
				return resolved;
			}
		}
		return undefined;
	}

	/** The layout or master that an inherited shape shown on `slide` is written into. */
	protected inheritedPartOf(
		slide: Pick<PptxSlide, 'id' | 'layoutPath'>,
		elementId: string,
	): string | undefined {
		// A layout picked this session is on the slide before its relationship is written.
		const layout = shownLayoutPath(slide.layoutPath) || this.resolveLayoutPathForSlide(slide.id);
		return layout && elementId.startsWith('master-')
			? this.resolveMasterPathForLayout(layout)
			: layout;
	}

	protected getTemplateSpTree(slidePath: string, elementId: string): XmlObject | undefined {
		const layoutPath = this.resolveLayoutPathForSlide(slidePath);
		if (!layoutPath) {
			return undefined;
		}

		if (elementId.startsWith('master-')) {
			const masterPath = this.resolveMasterPathForLayout(layoutPath);
			if (!masterPath) {
				return undefined;
			}
			const masterXml = this.masterXmlMap.get(masterPath);
			return (
				(masterXml?.['p:sldMaster'] as XmlObject | undefined)?.['p:cSld'] as XmlObject | undefined
			)?.['p:spTree'] as XmlObject | undefined;
		}

		const layoutXml = this.layoutXmlMap.get(layoutPath);
		return (
			(layoutXml?.['p:sldLayout'] as XmlObject | undefined)?.['p:cSld'] as XmlObject | undefined
		)?.['p:spTree'] as XmlObject | undefined;
	}

	/**
	 * Put the written shape of an inherited element in its template's tree. One added this session
	 * is found by its element: a pasted or undone one can have the id and name of another shape.
	 */
	protected attachInheritedShape(
		el: PptxElement,
		shape: XmlObject,
		tree: XmlObject,
		{ slide, hostSlideId }: { slide: Pick<PptxSlide, 'id'>; hostSlideId?: string },
	): XmlObject {
		// Without a host slide the part was not found, and these are the slide's own relationships.
		const part = hostSlideId && slide.id;
		const added = this.addedTemplateShapes;
		if (!part || !(this.templateElementBaselines.isAdded(el) || added.has(part, el.id)))
			return this.ensureTemplateShapeAttached(tree, el, shape, part);
		const tag = this.getTreeBucketKeyForElementType(el.type);
		added.attach(shape, { part, id: el.id, slide: hostSlideId, tree, tag });
		this.layoutCache.delete(part);
		return shape;
	}

	/** Take the shapes whose addition was undone since the last save out of their parts. */
	protected removeUndoneTemplateShapes(slides: readonly PptxSlide[]): void {
		const undone = this.addedTemplateShapes.takeUndone(slides, (slide, id) =>
			this.inheritedPartOf(slide, id),
		);
		for (const { part, id, tag, node } of undone) {
			const tree =
				xmlPath(this.layoutXmlMap.get(part), 'p:sldLayout', 'p:cSld', 'p:spTree') ??
				xmlPath(this.masterXmlMap.get(part), 'p:sldMaster', 'p:cSld', 'p:spTree');
			this.templateElementBaselines.forget(id);
			if (!tree) continue;
			const siblings = this.ensureArray(tree[tag]) as XmlObject[];
			const at = siblings.indexOf(node);
			if (at < 0) continue;
			noteRemovedTemplateShape(this, part, tag, at);
			tree[tag] = siblings.filter((sibling) => sibling !== node);
			this.layoutCache.delete(part);
			this.dirtyTemplatePaths.add(part);
		}
	}

	protected isSameShapeIdentity(key: string, left: XmlObject, right: XmlObject): boolean {
		if (left === right) {
			return true;
		}

		const leftNv = this.getCnvPrNode(left, key);
		const rightNv = this.getCnvPrNode(right, key);
		const leftId = String(leftNv?.['@_id'] || '');
		const rightId = String(rightNv?.['@_id'] || '');
		const leftName = String(leftNv?.['@_name'] || '');
		const rightName = String(rightNv?.['@_name'] || '');

		if (!leftId || !rightId) {
			return false;
		}
		if (leftId !== rightId) {
			return false;
		}
		if (!leftName || !rightName) {
			return true;
		}
		return leftName === rightName;
	}

	/**
	 * Put `shape` where the layout or master has the shape of `el`. A picture that was given another
	 * image is written as a new node, which takes the old one's place.
	 */
	protected ensureTemplateShapeAttached(
		spTree: XmlObject,
		el: PptxElement,
		shape: XmlObject,
		part?: string,
	): XmlObject {
		const key = shapeTreeTagOf(shape) ?? this.getTreeBucketKeyForElementType(el.type);
		const siblings = this.ensureArray(spTree[key]) as XmlObject[];
		if (siblings.includes(shape)) return shape;
		let at = siblings.indexOf(el.rawXml as XmlObject);
		if (at < 0) {
			const previous = this.attachedTemplateNodes.get(spTree)?.get(el.id);
			if (previous) at = siblings.indexOf(previous);
		}
		if (at < 0) {
			const same = siblings.filter((node) => this.isSameShapeIdentity(key, node, shape));
			if (same.length > 1 || this.templateElementBaselines.isRefused(el.id)) {
				// Which of several shapes with one id and name is meant is not known: leave them all, and
				// do not take one of them for the element's, or its next edit would be written there. The
				// save gives them ids of their own, so the next one could no longer tell.
				this.templateElementBaselines.refuse(el.id);
				this.compatibilityService.reportWarning({
					code: 'TEMPLATE_SHAPE_AMBIGUOUS',
					message: `A change to '${el.id}' was not saved: its layout or master has several shapes with its id and name.`,
					scope: 'save',
					elementId: el.id,
				});
				return shape;
			}
			at = same.length ? siblings.indexOf(same[0]!) : -1;
		}
		const replaced = siblings[at];
		if (replaced) {
			const block = this.alternateContentBlockByRawXml.get(replaced);
			if (block) this.alternateContentBlockByRawXml.set(shape, block);
			if (part) replaceTemplateShapePosition(this, part, replaced, shape);
			siblings[at] = shape;
		} else {
			siblings.push(shape);
		}
		spTree[key] = siblings;
		let byId = this.attachedTemplateNodes.get(spTree);
		if (!byId) {
			byId = new Map();
			this.attachedTemplateNodes.set(spTree, byId);
		}
		byId.set(el.id, shape);
		return shape;
	}
}
