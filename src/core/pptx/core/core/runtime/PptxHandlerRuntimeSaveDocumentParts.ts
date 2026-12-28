import { createOfficeGuid } from '../../../../crypto/uuid';
import type JSZip from 'jszip';
import { exportArchive } from './export-archive';
import { saveEnvironmentOf } from '../../../../opc/reproducible';
import { writeZipBytes, writeZipText } from '../../../../opc/zip-save';
import { hasUntrustedVbaProject, mayBeMacroEnabledType } from '../../../../opc/vba-sign';
import {
	applyPptxVbaProject,
	readPptxVbaState,
	readPresentationVbaSigns,
	updatePresentationCallbacks,
} from './vba-project-state';
import { XmlObject, PptxElement } from '../../types';
import type {
	SmartArtPptxElement,
	PptxEmbeddedFont,
	PptxEmbeddedFontList,
	PptxNotesMaster,
	PptxHandoutMaster,
	PptxTagCollection,
	PptxCustomerData,
	PptxSlide,
} from '../../types';
import {
	applySmartArtLayoutDefinition,
	containsConvertibleStrictNamespaceAttribute,
	convertXmlToStrict,
	regenerateSmartArtDrawingShapes,
} from '../../utils';
import { writeCustomerDataScopes } from '../../utils/customer-data-package';
import type { CustomerDataScope } from '../../utils/customer-data-package';
import { shouldSaveEmbeddedFontVerbatim } from '../../utils/deferred-embedded-font';
import { serializeEmbeddedFontList, setEmbeddedFontList } from '../../utils/embedded-font-list';
import { mayNewlyEmbedFontData } from '../../utils/embedded-font-permission';
import { obfuscateFont, generateFontGuid } from '../../utils/font-deobfuscation';
import { isOwnPartPlace } from '../../utils/own-part';
import { safeResolveZipPath } from '../../utils/safe-path';
import { applySmartArtConnectorLabels } from '../../utils/smartart-connector-labels';
import { parseSmartArtPresLayoutVars } from '../../utils/smartart-pres-layout-vars';
import { writeTagCollections } from '../../utils/tag-package';
import { noteRewrittenNotesPart } from '../builders/PptxSlideNotesPartUpdater';
import type { PptxHandlerSaveOptions, PptxSaveFormat } from '../types';
import {
	masterPartBackgroundEdited,
	writeMasterPartBackground,
} from './master-part-background-cache';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveDataSerialization';
import { buildFabricatedDrawingXml } from './smartart-fabrication-drawing';
import { SmartArtPartLinks } from './smartart-part-links';
import { restoreSmartArtParts } from './smartart-part-sources';
import { MAX_SMARTART_NODES } from '../builders/smart-art-text-helpers';
import { loadSmartArtSave } from './smartart-save-loader';
import { bindSmartArtDrawingShapes } from './smartart-shape-binding';
import { applySmartArtLayoutIdentity, resolveSmartArtSaveLayout } from './smartart-save-geometry';
import { withOrderedTableParagraphs } from './table-paragraph-save-order';
import {
	buildGeneratedDiagramCache,
	withDiagramDrawingRelationship,
} from '../../../../diagram/write/cache';
import { withPlacedPresentation } from '../../../../diagram/write/presentation-place';
import {
	withDiagramPictureSources,
	diagramPictureRelationships,
} from '../../../../diagram/picture-layout';

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/** Pending SmartArt data updates to process during save. */
	protected pendingSmartArtUpdates?:
		| Array<{
				element: SmartArtPptxElement;
				slidePath: string;
		  }>
		| undefined;

	/**
	 * Collect SmartArt data for deferred async processing during save.
	 */
	/** A new SmartArt model id from the save's id source (random unless reproducible). */
	protected readonly saveModelId = (): string => createOfficeGuid(saveEnvironmentOf(this.zip).ids);

	protected serializeSmartArtDataToXml(element: SmartArtPptxElement, slidePath: string): void {
		if (!element.smartArtData?.dataRelId) {
			return;
		}
		if (!this.pendingSmartArtUpdates) {
			this.pendingSmartArtUpdates = [];
		}
		this.pendingSmartArtUpdates.push({ element, slidePath });
	}

	/**
	 * Process all pending SmartArt data updates by writing modified
	 * `dgm:dataModel` back to the diagram data XML parts.
	 */
	protected async processPendingSmartArtUpdates(): Promise<void> {
		// Taken out first: a save that fails must not leave its diagrams to the next one.
		const updates = this.pendingSmartArtUpdates;
		this.pendingSmartArtUpdates = undefined;
		if (!updates || updates.length === 0) {
			return;
		}
		const {
			applySmartArtChrome,
			applySmartArtDefinitionIdentity,
			applySmartArtNodeCoherent3DOff,
			mergeSmartArtConnectionXml,
			mergeSmartArtPointXml,
			restoreSmartArtTransitions,
			synthesizeNewSmartArtStructuralPoints,
			unreadSmartArtNodeIds,
			withoutDeletedDiagramNodes,
			withoutDiagramPresentation,
			writeDiagramDirection,
		} = await loadSmartArtSave();

		for (const { element, slidePath: capturedSlidePath } of updates) {
			const smartArtData = element.smartArtData;
			if (!smartArtData?.dataRelId) {
				continue;
			}

			// Use the slide path captured when the update was queued. The element
			// already knows which slide it lives on; recomputing via
			// findSlidePathForElement (a heuristic that returns the first slide)
			// would corrupt diagrams on any slide but the first. Fall back to the
			// heuristic only when no path was captured.
			const slidePath =
				capturedSlidePath && capturedSlidePath.length > 0
					? capturedSlidePath
					: this.findSlidePathForElement(element);
			if (!slidePath) {
				continue;
			}

			const relationships = this.slideRelsMap.get(slidePath);
			const dataTarget = relationships?.get(smartArtData.dataRelId);
			if (!dataTarget) {
				continue;
			}

			const dataPartPath = this.resolveImagePath(slidePath, dataTarget);
			const relsPathOf = (path: string) => path.replace(/([^/]+)$/, '_rels/$1.rels');
			const drawingPartPath = this.smartArtPartPath(slidePath, smartArtData.drawingRelId);
			const partsWritten = await restoreSmartArtParts(
				this.zip,
				dataPartPath,
				[
					dataPartPath,
					relsPathOf(dataPartPath),
					...(drawingPartPath ? [drawingPartPath, relsPathOf(drawingPartPath)] : []),
					this.smartArtPartPath(slidePath, smartArtData.layoutRelId),
					this.smartArtPartPath(slidePath, smartArtData.colorsRelId),
					this.smartArtPartPath(slidePath, smartArtData.styleRelId),
				].filter((path) => path !== undefined),
			);
			const existingXml = await this.zip.file(dataPartPath)?.async('string');
			if (!existingXml) {
				continue;
			}

			try {
				// A deleted node takes along what the part held for it alone.
				const unread = this.unreadSmartArtNodes(existingXml, unreadSmartArtNodeIds);
				const currentXml = withoutDeletedDiagramNodes(
					existingXml,
					new Set([...smartArtData.nodes.map((node) => node.id), ...unread]),
				);
				const parsed = this.parser.parse(currentXml) as XmlObject;
				const dataModel = this.xmlLookupService.getChildByLocalName(parsed, 'dataModel');
				if (!dataModel) {
					continue;
				}
				// The direction the part holds now, read as the loader reads it, so an unchanged
				// direction leaves the part's markup alone.
				let savedDirection = parseSmartArtPresLayoutVars(dataModel)?.direction;

				// Resolve both lists up front: grafting structural scaffolding for a
				// brand-new node (see below) needs the point AND connection lists
				// together, not one at a time.
				const ptListKey = Object.keys(dataModel).find(
					(k) => this.compatibilityService.getXmlLocalName(k) === 'ptLst',
				);
				const cxnListKey = Object.keys(dataModel).find(
					(k) => this.compatibilityService.getXmlLocalName(k) === 'cxnLst',
				);
				const ptList = ptListKey ? (dataModel[ptListKey] as XmlObject) : undefined;
				const cxnList = cxnListKey ? (dataModel[cxnListKey] as XmlObject) : undefined;
				const ptKey = ptList
					? Object.keys(ptList).find((k) => this.compatibilityService.getXmlLocalName(k) === 'pt')
					: undefined;
				const cxnKey = cxnList
					? Object.keys(cxnList).find((k) => this.compatibilityService.getXmlLocalName(k) === 'cxn')
					: undefined;

				let existingPts = ptKey && ptList ? (this.ensureArray(ptList[ptKey]) as XmlObject[]) : [];
				let existingCxns =
					cxnKey && cxnList ? (this.ensureArray(cxnList[cxnKey]) as XmlObject[]) : [];
				// `smartArtData.connections` only tracks data-graph `parOf` edges; a
				// synthesised node's presOf / presParOf wiring has no counterpart
				// there, so it's grafted on separately (see synthesizeNewSmartArtStructuralPoints).
				let desiredConnections = smartArtData.connections;

				if (ptKey && cxnKey) {
					// Graft the parTrans / sibTrans / presentation-point scaffolding a
					// brand-new content node needs (see smartart-node-synthesis.ts) so
					// the merges below see it as an already-existing point/connection
					// and pass it through untouched instead of leaving it orphaned --
					// an orphaned content point is schema-valid XML that PowerPoint
					// still rejects as a corrupt file on open.
					const synthesized = synthesizeNewSmartArtStructuralPoints(
						existingPts,
						existingCxns,
						smartArtData.nodes,
						smartArtData.connections,
						this.saveModelId,
					);
					existingPts = synthesized.pts;
					existingCxns = synthesized.cxns;
					if (synthesized.extraConnections.length > 0) {
						desiredConnections = [...(desiredConnections ?? []), ...synthesized.extraConnections];
					}
				}

				// Surgically merge the node data into the EXISTING dgm:ptLst so
				// presentation points (type="pres"), the doc point, and every
				// point's prSet / spPr / extLst survive the round-trip.
				if (ptKey && ptList) {
					ptList[ptKey] = mergeSmartArtPointXml(
						existingPts,
						smartArtData.nodes,
						smartArtData.clearDirectNodeFormatting,
						unread,
					);
					const mergedPts = this.ensureArray(ptList[ptKey]) as XmlObject[];
					applySmartArtNodeCoherent3DOff(mergedPts, existingCxns, smartArtData.nodes);
					// Write an edited connector label back onto its linked
					// parTrans/sibTrans point (preserved verbatim otherwise).
					if (desiredConnections && desiredConnections.length > 0) {
						applySmartArtConnectorLabels(mergedPts, desiredConnections, (key) =>
							this.compatibilityService.getXmlLocalName(key),
						);
					}
				}

				// Surgically merge dgm:cxnLst so each unchanged connection keeps its
				// required @_modelId (and parTransId / sibTransId / presId) instead
				// of being rebuilt from scratch and losing them.
				if (cxnKey && cxnList && desiredConnections && desiredConnections.length > 0) {
					cxnList[cxnKey] = mergeSmartArtConnectionXml(
						existingCxns,
						desiredConnections,
						this.saveModelId,
						new Set(
							(this.ensureArray(ptKey && ptList ? ptList[ptKey] : []) as XmlObject[]).map((point) =>
								String(point['@_modelId'] ?? ''),
							),
						),
					);
					if (ptKey && ptList)
						ptList[ptKey] = restoreSmartArtTransitions(
							this.ensureArray(ptList[ptKey]) as XmlObject[],
							this.ensureArray(cxnList[cxnKey]) as XmlObject[],
						);
				}

				const saveLayout = smartArtData.layoutDirty
					? resolveSmartArtSaveLayout(smartArtData)
					: undefined;
				const switched =
					saveLayout !== undefined &&
					applySmartArtLayoutIdentity(dataModel, saveLayout, (key) =>
						this.compatibilityService.getXmlLocalName(key),
					);
				applySmartArtDefinitionIdentity(dataModel, smartArtData, (key) =>
					this.compatibilityService.getXmlLocalName(key),
				);

				// Persist chrome (background / outline) onto dgm:bg and
				// dgm:whole/a:ln when present on the in-memory data.
				applySmartArtChrome(dataModel, smartArtData.chrome, (k) =>
					this.compatibilityService.getXmlLocalName(k),
				);

				let dataXml = this.builder.build(parsed);
				if (switched) {
					// The earlier layout's points go, and with them the direction its root held.
					dataXml = withoutDiagramPresentation(dataXml);
					savedDirection = undefined;
				}
				// SmartArt Design > Right to Left: the root presentation point's dgm:dir.
				const direction = smartArtData.presLayoutVars?.direction;
				if (direction && direction !== savedDirection) {
					const layoutTarget = smartArtData.layoutRelId
						? relationships?.get(smartArtData.layoutRelId)
						: undefined;
					const layoutXml =
						saveLayout?.xml ??
						(layoutTarget
							? await this.zip.file(this.resolveImagePath(slidePath, layoutTarget))?.async('string')
							: undefined);
					dataXml = writeDiagramDirection(dataXml, direction, {
						layoutXml,
						createModelId: this.saveModelId,
					});
				}
				this.writeChangedDiagramPart(
					dataPartPath,
					existingXml,
					withDiagramPictureSources(dataXml, smartArtData.pictureLayoutSource),
				);
				const pictureDataRelsPath = relsPathOf(dataPartPath);
				const pictureDataRels = diagramPictureRelationships(
					dataPartPath,
					smartArtData.pictureLayoutSource,
					await this.zip.file(pictureDataRelsPath)?.async('string'),
				);
				if (pictureDataRels) this.zip.file(pictureDataRelsPath, pictureDataRels);

				if (saveLayout && smartArtData.layoutRelId) {
					const layoutTarget = relationships?.get(smartArtData.layoutRelId);
					if (layoutTarget) {
						const layoutPath = this.resolveImagePath(slidePath, layoutTarget);
						if (await this.isDiagramPart(layoutPath, 'layoutDef'))
							this.zip.file(layoutPath, saveLayout.xml);
					}
				}

				if (smartArtData.drawingDirty && smartArtData.drawingRelId) {
					const drawingTarget = relationships?.get(smartArtData.drawingRelId);
					const drawingShapes = smartArtData.drawingShapes?.length
						? smartArtData.drawingShapes
						: regenerateSmartArtDrawingShapes(
								smartArtData,
								element.width,
								element.height,
								this.themeColorMap.lt1,
							);
					const drawingPath = drawingTarget && this.resolveImagePath(slidePath, drawingTarget);
					const savedData = (await this.zip.file(dataPartPath)?.async('string')) ?? dataXml;
					if (
						drawingPath &&
						drawingShapes.length > 0 &&
						(await this.isDiagramPart(drawingPath, 'drawing'))
					) {
						const pictureSource = smartArtData.pictureLayoutSource;
						const pictureCache = pictureSource
							? buildGeneratedDiagramCache(
									savedData,
									{
										extentEmu: { width: element.width * 9525, height: element.height * 9525 },
										source: {
											...pictureSource,
											...(saveLayout ? { layoutXml: saveLayout.xml } : {}),
										},
										minorFont: smartArtData.themeMinorFont,
										scheme: smartArtData.pictureScheme,
									},
									this.saveModelId,
								)
							: undefined;
						let drawingXml = pictureCache?.drawingXml;
						const relsPath = relsPathOf(drawingPath);
						const drawingRels = await this.zip.file(relsPath)?.async('string');
						const links = new SmartArtPartLinks(
							(style, resolve) => this.createRunPropertiesFromTextStyle(style, resolve),
							undefined,
							drawingRels,
						);
						if (pictureCache)
							this.zip.file(
								dataPartPath,
								withDiagramDrawingRelationship(
									withPlacedPresentation(
										pictureCache.dataXml,
										pictureCache.drawingXml,
										existingXml,
										this.saveModelId,
									),
									smartArtData.drawingRelId,
								),
							);
						else {
							const bound = bindSmartArtDrawingShapes(
								savedData,
								drawingShapes,
								smartArtData.nodes,
								this.saveModelId,
								undefined,
								existingXml,
							);
							drawingXml = buildFabricatedDrawingXml(
								drawingShapes,
								bound.ids,
								(style) => this.createRunPropertiesFromTextStyle(style),
								{ links, keepUnknownLinks: true },
							);
							if (drawingXml) this.zip.file(dataPartPath, bound.dataXml);
						}
						if (drawingXml) this.zip.file(drawingPath, drawingXml);
						const pictureRels = diagramPictureRelationships(
							drawingPath,
							pictureSource,
							drawingRels,
						);
						const rels = links.relationshipsXml(pictureRels ?? drawingRels) ?? pictureRels;
						if (rels) this.zip.file(relsPath, rels);
					}
				}
			} catch (e) {
				console.warn(`Failed to save SmartArt data at ${dataPartPath}:`, e);
			}

			// Regenerate the colours diagram part so a colour-scheme change
			// persists across a round-trip instead of PowerPoint re-deriving
			// the old values on open.
			await this.regenerateSmartArtColorPart(slidePath, smartArtData);
			await this.regenerateSmartArtQuickStylePart(slidePath, smartArtData);
			await this.regenerateSmartArtLayoutDefinition(slidePath, smartArtData);
			await partsWritten();
		}
	}

	/** The nodes of a data part that has more than the model holds; almost none has. */
	private unreadSmartArtNodes(
		dataXml: string,
		idsOf: (points: XmlObject[]) => Set<string>,
	): Set<string> {
		const count = dataXml.match(/<(?:[\w.-]+:)?pt[\s>]/gu)?.length ?? 0;
		if (count <= MAX_SMARTART_NODES) return new Set();
		const lookup = this.xmlLookupService;
		const model = lookup.getChildByLocalName(this.parser.parse(dataXml) as XmlObject, 'dataModel');
		const points = lookup.getChildByLocalName(model, 'ptLst');
		return idsOf(lookup.getChildrenArrayByLocalName(points, 'pt'));
	}

	/** The part a relationship of the slide leads to, when there is one. */
	private smartArtPartPath(slidePath: string, relId: string | undefined): string | undefined {
		const target = relId ? this.slideRelsMap.get(slidePath)?.get(relId) : undefined;
		return target ? this.resolveImagePath(slidePath, target) : undefined;
	}

	/** Merge edited CT_DiagramDefinition metadata into the existing layout part. */
	protected async regenerateSmartArtLayoutDefinition(
		slidePath: string,
		smartArtData: SmartArtPptxElement['smartArtData'],
	): Promise<void> {
		const definition = smartArtData?.layoutDefinition;
		if (!smartArtData?.layoutDefinitionDirty || !smartArtData.layoutRelId || !definition) {
			return;
		}
		await this.mergeSmartArtDiagramPart(
			slidePath,
			smartArtData.layoutRelId,
			'layoutDef',
			'layout definition',
			(layoutDef) =>
				applySmartArtLayoutDefinition(layoutDef, definition, (key) =>
					this.compatibilityService.getXmlLocalName(key),
				),
		);
	}

	/**
	 * Merge the in-memory colour transform back into `ppt/diagrams/colors*.xml`.
	 *
	 * Resolves the part via the SmartArt `colorsRelId` relationship alongside
	 * the data part, merges surgically (preserving unknown content), and skips
	 * gracefully when the rel or part is absent. No-op when the in-memory data
	 * carries no colour transform.
	 */
	protected async regenerateSmartArtColorPart(
		slidePath: string,
		smartArtData: SmartArtPptxElement['smartArtData'],
	): Promise<void> {
		if (smartArtData?.colorsRelId && smartArtData.builtinColorsXml) {
			await this.writeSmartArtDefinitionPart(
				slidePath,
				'colorsDef',
				smartArtData.colorsRelId,
				smartArtData.builtinColorsXml,
			);
			return;
		}
		const transform = smartArtData?.colorTransform;
		if (!smartArtData?.colorsRelId || !transform) {
			return;
		}
		const { applySmartArtColorTransform } = await loadSmartArtSave();
		await this.mergeSmartArtDiagramPart(
			slidePath,
			smartArtData.colorsRelId,
			'colorsDef',
			'colours',
			(colorsDef) =>
				applySmartArtColorTransform(
					colorsDef,
					transform,
					(k) => this.compatibilityService.getXmlLocalName(k),
					(node) => this.parseColor(node),
				),
		);
	}

	/** Merge dirty CT_StyleDefinition metadata into the related quick-style part. */
	protected async regenerateSmartArtQuickStylePart(
		slidePath: string,
		smartArtData: SmartArtPptxElement['smartArtData'],
	): Promise<void> {
		if (smartArtData?.styleRelId && smartArtData.builtinQuickStyleXml) {
			await this.writeSmartArtDefinitionPart(
				slidePath,
				'styleDef',
				smartArtData.styleRelId,
				smartArtData.builtinQuickStyleXml,
			);
			return;
		}
		const quickStyle = smartArtData?.quickStyle;
		if (!smartArtData?.quickStyleDirty || !smartArtData.styleRelId || !quickStyle) {
			return;
		}
		const { applySmartArtQuickStyle } = await loadSmartArtSave();
		await this.mergeSmartArtDiagramPart(
			slidePath,
			smartArtData.styleRelId,
			'styleDef',
			'quick style',
			(styleDef) =>
				applySmartArtQuickStyle(
					styleDef,
					quickStyle,
					(key) => this.compatibilityService.getXmlLocalName(key),
					smartArtData.style,
				),
		);
	}

	/** Replace a colours or quick-style part with a built-in definition picked in a gallery. */
	private async writeSmartArtDefinitionPart(
		slidePath: string,
		root: string,
		relId: string,
		xml: string,
	): Promise<void> {
		const target = this.slideRelsMap.get(slidePath)?.get(relId);
		const path = target && this.resolveImagePath(slidePath, target);
		if (path && (await this.isDiagramPart(path, root))) {
			const { smartArtDefinitionPartXml } = await loadSmartArtSave();
			this.zip.file(path, smartArtDefinitionPartXml(xml));
		}
	}

	/**
	 * Whether a relationship id of the diagram leads to a part of the diagram: the id is a value of
	 * the model, and the slide has relationships to its layout, notes and pictures as well.
	 */
	private async isDiagramPart(path: string, root: string): Promise<boolean> {
		const part = this.zip.file(path);
		if (!part) return isOwnPartPlace('diagram', path);
		try {
			const parsed = this.parser.parse(await part.async('string')) as XmlObject;
			return Object.keys(parsed).some(
				(key) => this.compatibilityService.getXmlLocalName(key) === root,
			);
		} catch {
			return false;
		}
	}

	/**
	 * Write a diagram part unless `xml` says what the part says already. Every diagram of a slide
	 * that is saved passes here, edited or not, and one nobody edited keeps its bytes.
	 */
	private writeChangedDiagramPart(path: string, existingXml: string, xml: string): void {
		if (xml !== this.builder.build(this.parser.parse(existingXml))) this.zip.file(path, xml);
	}

	/**
	 * Read a SmartArt diagram part by slide relationship id, locate its root
	 * definition element by local name, apply a surgical merge callback, and
	 * write the part back only when the callback reports a change. Skips
	 * gracefully when the rel, part, or root element is absent.
	 */
	private async mergeSmartArtDiagramPart(
		slidePath: string,
		relId: string,
		defLocalName: string,
		label: string,
		merge: (def: XmlObject) => boolean,
	): Promise<void> {
		const relationships = this.slideRelsMap.get(slidePath);
		const target = relationships?.get(relId);
		if (!target) {
			return;
		}
		const partPath = this.resolveImagePath(slidePath, target);
		const existingXml = await this.zip.file(partPath)?.async('string');
		if (!existingXml) {
			return;
		}

		try {
			const parsed = this.parser.parse(existingXml) as XmlObject;
			const def = this.xmlLookupService.getChildByLocalName(parsed, defLocalName);
			if (def && merge(def)) {
				this.writeChangedDiagramPart(partPath, existingXml, this.builder.build(parsed));
			}
		} catch (e) {
			console.warn(`Failed to save SmartArt ${label} at ${partPath}:`, e);
		}
	}

	/**
	 * Find the slide path for an element by scanning the slideMap.
	 */
	protected findSlidePathForElement(_element: PptxElement): string | undefined {
		// The element's slide path can be found by looking at the slideRelsMap entries
		for (const [slidePath] of this.slideRelsMap) {
			if (this.slideMap.has(slidePath)) {
				return slidePath;
			}
		}
		return this.orderedSlidePaths[0];
	}

	/**
	 * Apply notes master background colour changes to `notesMaster1.xml`.
	 *
	 * Two hand-rolled copies of the `<p:bg>` writer used to live here and in
	 * {@link applyHandoutMasterChanges}, each unconditionally flattening
	 * whatever `<p:bg>` the part carried into a literal solid fill whenever the
	 * model held a colour, which it always does after a load. Both now go
	 * through {@link writeMasterPartBackground} with the loaded colour, so an
	 * untouched part is not rewritten at all.
	 */
	protected async applyNotesMasterChanges(notesMaster: PptxNotesMaster | undefined): Promise<void> {
		if (!notesMaster) {
			return;
		}
		if (!masterPartBackgroundEdited(this, notesMaster)) {
			return;
		}
		const file = this.zip.file(notesMaster.path);
		if (!file) {
			return;
		}

		try {
			const xml = await file.async('string');
			const data = this.parser.parse(xml) as XmlObject;
			const root = data?.['p:notesMaster'] as XmlObject | undefined;
			if (!root) {
				return;
			}

			const cSld = (root['p:cSld'] || {}) as XmlObject;
			writeMasterPartBackground(this, notesMaster, cSld);

			root['p:cSld'] = cSld;
			data['p:notesMaster'] = root;
			this.zip.file(notesMaster.path, this.builder.build(withOrderedTableParagraphs(data)));
		} catch (e) {
			console.warn('Failed to save notes master changes:', e);
		}
	}

	/**
	 * Apply handout master background colour and slides-per-page changes
	 * to `handoutMaster1.xml`.
	 */
	protected async applyHandoutMasterChanges(
		handoutMaster: PptxHandoutMaster | undefined,
	): Promise<void> {
		if (!handoutMaster) {
			return;
		}
		if (!masterPartBackgroundEdited(this, handoutMaster)) {
			return;
		}
		const file = this.zip.file(handoutMaster.path);
		if (!file) {
			return;
		}

		try {
			const xml = await file.async('string');
			const data = this.parser.parse(xml) as XmlObject;
			const root = data?.['p:handoutMaster'] as XmlObject | undefined;
			if (!root) {
				return;
			}

			const cSld = (root['p:cSld'] || {}) as XmlObject;
			writeMasterPartBackground(this, handoutMaster, cSld);

			root['p:cSld'] = cSld;
			data['p:handoutMaster'] = root;
			this.zip.file(handoutMaster.path, this.builder.build(withOrderedTableParagraphs(data)));
		} catch (e) {
			console.warn('Failed to save handout master changes:', e);
		}
	}

	/**
	 * Persist tag collection changes back to `ppt/tags/tag*.xml`.
	 */
	protected async applyTagCollectionChanges(tags: PptxTagCollection[] | undefined): Promise<void> {
		if (!tags || tags.length === 0) {
			return;
		}
		await writeTagCollections(this.zip, tags, {
			parse: (xml) => this.parser.parse(xml) as XmlObject,
			build: (data) => this.builder.build(data),
		});
	}

	/** Author presentation and slide customer-data lists and their CustomXmlPart relationships. */
	protected async applyCustomerDataChanges(
		presentationEntries: PptxCustomerData[] | undefined,
		slides: PptxSlide[],
	): Promise<void> {
		const scopes: CustomerDataScope[] = slides
			.filter((slide) => slide.customerData !== undefined)
			.map((slide) => ({
				sourcePartPath: slide.id,
				location: 'slide' as const,
				entries: slide.customerData!,
			}));
		if (presentationEntries !== undefined) {
			scopes.unshift({
				sourcePartPath: 'ppt/presentation.xml',
				location: 'presentation',
				entries: presentationEntries,
			});
		}
		await writeCustomerDataScopes(this.zip, scopes, {
			parse: (xml) => this.parser.parse(xml) as XmlObject,
			build: (data) => this.builder.build(data),
		});
	}

	/**
	 * Write custom XML data parts back to the ZIP package for round-trip
	 * preservation. Each part writes `customXml/item{id}.xml` and, when
	 * present, `customXml/itemProps{id}.xml` and
	 * `customXml/_rels/item{id}.xml.rels`.
	 */
	protected async applyCustomXmlPartsPreservation(): Promise<void> {
		if (this.customXmlParts.length === 0) {
			return;
		}

		// Reject part ids containing path-traversal or otherwise unsafe characters
		// (e.g. "1/../../docProps/app") that would let a hostile input file
		// overwrite arbitrary parts in the saved ZIP. Fall back to a safe
		// sequential index for any rejected id.
		const SAFE_ID = /^[A-Za-z0-9_-]+$/u;
		let fallbackIndex = 1;
		for (const part of this.customXmlParts) {
			const rawId = String(part.id);
			const safeId = SAFE_ID.test(rawId) ? rawId : String(fallbackIndex++);
			const dataPath = `customXml/item${safeId}.xml`;
			writeZipText(this.zip, dataPath, part.data, await this.zip.file(dataPath)?.async('string'));
			if (part.properties) {
				const propertiesPath = `customXml/itemProps${safeId}.xml`;
				writeZipText(
					this.zip,
					propertiesPath,
					part.properties,
					await this.zip.file(propertiesPath)?.async('string'),
				);
			}
			if (part.rels) {
				const relsPath = `customXml/_rels/item${safeId}.xml.rels`;
				writeZipText(this.zip, relsPath, part.rels, await this.zip.file(relsPath)?.async('string'));
			}
		}
	}

	/**
	 * Write the preserved thumbnail image back into the ZIP package.
	 *
	 * Looks for an existing thumbnail entry to determine the correct
	 * file path (`.jpeg`, `.jpg`, `.png`, `.emf`). If none exists,
	 * defaults to `docProps/thumbnail.jpeg`.
	 */
	protected async applyThumbnailPreservation(): Promise<void> {
		if (!this.thumbnailData) {
			return;
		}

		const candidates = [
			'docProps/thumbnail.jpeg',
			'docProps/thumbnail.jpg',
			'docProps/thumbnail.png',
			'docProps/thumbnail.emf',
		];
		let targetPath = 'docProps/thumbnail.jpeg';
		for (const path of candidates) {
			if (this.zip.file(path)) {
				targetPath = path;
				break;
			}
		}

		await writeZipBytes(this.zip, targetPath, this.thumbnailData);
	}

	/**
	 * A changed project can affect the main type, relationships, signature parts and the
	 * binary itself. Publish those together only after ZIP generation has succeeded.
	 * A macro-free export from a macro-enabled source is always a separate copy.
	 */
	protected async prepareOutputArchive(
		requested: PptxSaveFormat | undefined,
		project: Uint8Array | null | undefined,
		source = this.zip,
		bindings?: PptxHandlerSaveOptions['vbaBindings'],
	): Promise<{ archive: JSZip; commit?: () => void }> {
		const sanitize = project === undefined && hasUntrustedVbaProject(this.vbaDescriptor);
		const macroFree =
			project === undefined &&
			(requested === 'pptx' || requested === 'ppsx' || requested === 'potx');
		const copy = macroFree && (!!this.vbaProjectBin || (await this.packageIsMacroEnabled()));
		if (
			!sanitize &&
			!copy &&
			project === undefined &&
			(!requested || requested === this.presentationFormat)
		)
			return { archive: source };

		const archive = exportArchive(source);
		// Remove undeclared macros before any change can promote them to runnable code.
		if (sanitize || copy) await this.reportVbaNotices(null, archive);
		if (requested) await this.applyOutputFormatOverrides(requested, archive);
		const callbacks =
			project && bindings
				? bindings(
						this.vbaProjectBin ? new Uint8Array(this.vbaProjectBin) : null,
						new Uint8Array(project),
					)
				: undefined;
		if (callbacks?.renames.size) await updatePresentationCallbacks(archive, callbacks.renames);
		if (project !== undefined) await this.reportVbaNotices(project, archive);
		if (copy) return { archive };

		const state = await readPptxVbaState(archive);
		if ((project || (project === undefined && this.vbaProjectBin)) && !state.bytes)
			throw new Error('The output package lost its VBA project. Keep the original presentation.');
		return {
			archive,
			commit: () => {
				callbacks?.commit();
				this.zip.files = archive.files;
				this.adoptVbaState(state);
			},
		};
	}

	/** Whether this save's package declares macros, from its parsed presentation content type. */
	private async packageIsMacroEnabled(): Promise<boolean> {
		return mayBeMacroEnabledType((await readPresentationVbaSigns(this.zip)).mainType);
	}

	/** Applies the change; its notices become save warnings (signatures removed and so on). */
	private async reportVbaNotices(project: Uint8Array | null, zip = this.zip): Promise<void> {
		for (const { diagnostic, message, severity } of await applyPptxVbaProject(zip, project))
			this.compatibilityService.reportWarning({
				code: diagnostic,
				message,
				severity,
				scope: 'save',
			});
	}

	/**
	 * Preserve VBA macro project binary for .pptm round-trip. The part is written only into a
	 * package that declares macros or a save that makes it a `.pptm`, so a deck once saved as
	 * `.pptx` never carries the project as a stray part.
	 */
	protected async applyVbaProjectPreservation(format: PptxSaveFormat): Promise<void> {
		if (!this.vbaProjectBin) {
			return;
		}
		if (!format.endsWith('m') && !(await this.packageIsMacroEnabled())) {
			return;
		}

		// Write the raw VBA project binary back
		await writeZipBytes(this.zip, this.vbaProjectPart, this.vbaProjectBin);

		// Write any additional VBA-related parts (vbaData.xml, etc.)
		for (const [partPath, partData] of this.vbaRelatedParts) {
			await writeZipBytes(this.zip, partPath, partData);
		}
	}

	/**
	 * Rewrite `[Content_Types].xml` and presentation relationships
	 * to match the chosen output format (PPSX / PPTM).
	 */
	private async applyOutputFormatOverrides(format: PptxSaveFormat, zip: JSZip): Promise<void> {
		const hasVba = this.vbaProjectBin !== null;

		// Update [Content_Types].xml with format-specific overrides
		const ctXml = await zip.file('[Content_Types].xml')?.async('string');
		if (ctXml) {
			const ctData = this.parser.parse(ctXml) as XmlObject;
			this.contentTypesBuilder.applyOutputFormatOverride(
				ctData,
				format,
				hasVba,
				this.vbaProjectPart,
			);
			zip.file('[Content_Types].xml', this.builder.build(ctData));
		}

		if (format.endsWith('m') && hasVba) {
			await this.ensureVbaRelationship(zip);
		}
	}

	// ── Font re-embedding ─────────────────────────────────────────────

	/** Relationship type URI for embedded fonts. */
	private static readonly FONT_REL_TYPE =
		'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font';

	/** Content type for .fntdata font parts. */
	private static readonly FNTDATA_CONTENT_TYPE = 'application/x-fontdata';

	/**
	 * Re-embed fonts into the PPTX package during save.
	 *
	 * For each font that has `rawFontData` populated:
	 *  1. Obfuscate the clear-text font data using the GUID.
	 *  2. Write the `.fntdata` file to `ppt/fonts/{GUID}.fntdata`.
	 *  3. Add a relationship in `ppt/_rels/presentation.xml.rels`.
	 *  4. Add/update the `p:embeddedFontLst` in `presentation.xml`.
	 *  5. Ensure `[Content_Types].xml` has a Default for `fntdata`.
	 *
	 * @param explicitFonts - Fonts from save options, or undefined for auto.
	 */
	protected async applyEmbeddedFontPreservation(
		explicitFonts?: PptxEmbeddedFont[],
		explicitFontList?: PptxEmbeddedFontList | null,
	): Promise<void> {
		if (explicitFontList === null) {
			await this.removeEmbeddedFontPackageData();
			return;
		}

		// Determine which fonts to embed:
		// - explicit list from save options takes priority
		// - fallback: fonts loaded from the original PPTX
		const fonts = explicitFonts ?? this.loadedEmbeddedFonts;
		const fontsWithData = fonts.filter(
			(f) => shouldSaveEmbeddedFontVerbatim(f) || (f.rawFontData && f.rawFontData.length > 0),
		);
		if (fontsWithData.length === 0) {
			const metadata = explicitFontList ?? this.loadedEmbeddedFontList;
			if (metadata && this.presentationData) {
				setEmbeddedFontList(this.presentationData, serializeEmbeddedFontList(metadata));
			}
			return;
		}

		// ── 1. Group fonts by typeface name ───────────────────────────
		const fontsByName = new Map<string, PptxEmbeddedFont[]>();
		for (const font of fontsWithData) {
			const existing = fontsByName.get(font.name) ?? [];
			existing.push(font);
			fontsByName.set(font.name, existing);
		}

		// ── 2. Load presentation rels ─────────────────────────────────
		const relsPath = 'ppt/_rels/presentation.xml.rels';
		const relsXml = await this.zip.file(relsPath)?.async('string');
		if (!relsXml || !this.presentationData) {
			return;
		}

		const relsData = this.parser.parse(relsXml) as XmlObject;
		const relsRoot = (relsData?.Relationships ?? {}) as XmlObject;
		const relationships = this.ensureArray(relsRoot.Relationship) as XmlObject[];

		// Find max rId currently in use
		let maxId = 0;
		for (const rel of relationships) {
			const id = String(rel?.['@_Id'] || '');
			const num = parseInt(id.replace(/^rId/u, ''), 10);
			if (Number.isFinite(num) && num > maxId) {
				maxId = num;
			}
		}

		// Build set of existing font file targets for dedup
		const existingFontTargets = new Set<string>();
		for (const rel of relationships) {
			const relType = String(rel?.['@_Type'] || '');
			if (relType.includes('/font')) {
				existingFontTargets.add(String(rel?.['@_Target'] || ''));
			}
		}

		// ── 3. Process each font family ──────────────────────────────
		const embeddedFontEntries: XmlObject[] = [];

		for (const [typeface, variants] of fontsByName) {
			const entry: XmlObject = {
				'p:font': { '@_typeface': typeface },
			};

			for (const variant of variants) {
				// A deferred variant that was never decoded keeps its part bytes.
				const verbatim = shouldSaveEmbeddedFontVerbatim(variant);
				const fontData = verbatim ? undefined : variant.rawFontData!;

				// Determine what we can reuse from the load side. A variant
				// was loaded from an existing part when it has `originalRId`
				// and `partPath`; when it also has a `fontGuid` we can
				// re-obfuscate and overwrite the original part. When the
				// loader couldn't resolve a GUID (e.g. EOT extraction path),
				// we preserve the original bytes verbatim.
				const hasOriginal = Boolean(variant.originalRId && variant.partPath);
				const reuseObfuscation = hasOriginal && !verbatim && Boolean(variant.fontGuid);
				const reuseVerbatim =
					hasOriginal && (verbatim || !variant.fontGuid) && Boolean(variant.originalPartBytes);

				let guid: string;
				let fontPartPath: string;
				let relativeTarget: string;
				let rId: string;
				let bytesToWrite: Uint8Array;

				if (reuseObfuscation) {
					guid = variant.fontGuid!;
					fontPartPath = variant.partPath!;
					relativeTarget = fontPartPath.startsWith('ppt/')
						? fontPartPath.substring(4)
						: fontPartPath;
					rId = variant.originalRId!;
					bytesToWrite = obfuscateFont(fontData!, guid);
				} else if (reuseVerbatim) {
					// No usable GUID: preserve original bytes + rel unchanged.
					guid = '';
					fontPartPath = variant.partPath!;
					relativeTarget = fontPartPath.startsWith('ppt/')
						? fontPartPath.substring(4)
						: fontPartPath;
					rId = variant.originalRId!;
					bytesToWrite = variant.originalPartBytes!;
					// fontKey attribute intentionally omitted — the source
					// file didn't declare one and emitting a synthetic GUID
					// would not match the opaque bytes on disk.
				} else {
					// New / externally-supplied font. Its licence must allow
					// embedding into an editable file: restricted, preview & print
					// and bitmap-only faces are left out (OS/2 fsType).
					if (!mayNewlyEmbedFontData(variant, fontData!)) {
						this.compatibilityService.reportWarning({
							code: 'EMBEDDED_FONT_NOT_EMBEDDABLE',
							message: `Font "${typeface}" was not embedded: its licence (OS/2 fsType) does not allow embedding it in an editable presentation.`,
							scope: 'save',
							xmlPath: `/p:presentation/p:embeddedFontLst/p:embeddedFont[@typeface="${typeface}"]`,
						});
						continue;
					}
					// Mint a fresh GUID-named part.
					guid = variant.fontGuid ?? generateFontGuid();
					const fileName = `{${guid}}.fntdata`;
					fontPartPath = `ppt/fonts/${fileName}`;
					relativeTarget = `fonts/${fileName}`;
					bytesToWrite = obfuscateFont(fontData!, guid);

					// Reuse an existing rel pointing at the same target,
					// otherwise allocate a new rId.
					const existingRel = relationships.find(
						(r) => String(r?.['@_Target'] || '') === relativeTarget,
					);
					if (existingRel) {
						rId = String(existingRel['@_Id']);
					} else {
						maxId++;
						rId = `rId${maxId}`;
						relationships.push({
							'@_Id': rId,
							'@_Type': PptxHandlerRuntime.FONT_REL_TYPE,
							'@_Target': relativeTarget,
						});
					}
				}

				if (hasOriginal) {
					await writeZipBytes(this.zip, fontPartPath, bytesToWrite);
				} else {
					this.zip.file(fontPartPath, bytesToWrite);
				}

				// Determine variant key
				const variantKey =
					variant.bold && variant.italic
						? 'p:boldItalic'
						: variant.bold
							? 'p:bold'
							: variant.italic
								? 'p:italic'
								: 'p:regular';

				entry[variantKey] = { '@_r:id': rId };
			}

			if (Object.keys(entry).length === 1) {
				// Every variant was left out: no entry for this typeface.
				continue;
			}
			embeddedFontEntries.push(entry);
		}

		// ── 4. Update presentation.xml.rels ──────────────────────────
		relsRoot.Relationship = relationships;
		relsData.Relationships = relsRoot;
		this.zip.file(relsPath, this.builder.build(relsData));

		// ── 5. Update p:embeddedFontLst in presentation.xml ──────────
		if (this.presentationData) {
			const generatedList: XmlObject = {
				'p:embeddedFont':
					embeddedFontEntries.length === 1 ? embeddedFontEntries[0] : embeddedFontEntries,
			};
			const metadata = explicitFontList
				? serializeEmbeddedFontList(explicitFontList)
				: explicitFonts === undefined && this.loadedEmbeddedFontList
					? serializeEmbeddedFontList(this.loadedEmbeddedFontList)
					: generatedList;
			setEmbeddedFontList(
				this.presentationData,
				metadata === generatedList && embeddedFontEntries.length === 0 ? null : metadata,
			);
		}

		// ── 6. Ensure [Content_Types].xml has fntdata extension ──────
		const ctXml = await this.zip.file('[Content_Types].xml')?.async('string');
		if (ctXml) {
			const ctData = this.parser.parse(ctXml) as XmlObject;
			const typesRoot = (ctData['Types'] || {}) as XmlObject;
			const defaults = Array.isArray(typesRoot['Default'])
				? (typesRoot['Default'] as XmlObject[])
				: typesRoot['Default']
					? [typesRoot['Default'] as XmlObject]
					: [];

			const hasFntdata = defaults.some(
				(d) => String(d?.['@_Extension'] || '').toLowerCase() === 'fntdata',
			);
			if (!hasFntdata) {
				defaults.push({
					'@_Extension': 'fntdata',
					'@_ContentType': PptxHandlerRuntime.FNTDATA_CONTENT_TYPE,
				});
			}

			typesRoot['Default'] = defaults;
			ctData['Types'] = typesRoot;
			this.zip.file('[Content_Types].xml', this.builder.build(ctData));
		}
	}

	private async removeEmbeddedFontPackageData(): Promise<void> {
		if (this.presentationData) {
			setEmbeddedFontList(this.presentationData, null);
		}
		const relsPath = 'ppt/_rels/presentation.xml.rels';
		const relsXml = await this.zip.file(relsPath)?.async('string');
		if (!relsXml) {
			return;
		}
		const relsData = this.parser.parse(relsXml) as XmlObject;
		const root = (relsData.Relationships ?? {}) as XmlObject;
		const relationships = this.ensureArray(root.Relationship) as XmlObject[];
		const retained: XmlObject[] = [];
		for (const relationship of relationships) {
			if (!String(relationship['@_Type'] ?? '').includes('/font')) {
				retained.push(relationship);
				continue;
			}
			const target = String(relationship['@_Target'] ?? '');
			const path = safeResolveZipPath('ppt', target);
			if (path) {
				this.zip.remove(path);
			}
		}
		root.Relationship = retained;
		relsData.Relationships = root;
		this.zip.file(relsPath, this.builder.build(relsData));
	}

	/**
	 * Ensure `ppt/_rels/presentation.xml.rels` contains a relationship
	 * entry for `vbaProject.bin` (required for macro-enabled output).
	 */
	private async ensureVbaRelationship(zip: JSZip): Promise<void> {
		const relsPath = 'ppt/_rels/presentation.xml.rels';
		const relsXml = await zip.file(relsPath)?.async('string');
		if (!relsXml) {
			return;
		}

		const relsData = this.parser.parse(relsXml) as XmlObject;
		const relsRoot = (relsData?.Relationships ?? {}) as XmlObject;
		const relationships = this.ensureArray(relsRoot.Relationship) as XmlObject[];

		const vbaRelType = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
		const hasVbaRel = relationships.some((rel) => String(rel?.['@_Type'] || '') === vbaRelType);
		if (hasVbaRel) {
			return;
		}

		// Compute a unique rId
		let maxId = 0;
		for (const rel of relationships) {
			const id = String(rel?.['@_Id'] || '');
			const num = parseInt(id.replace(/^rId/u, ''), 10);
			if (Number.isFinite(num) && num > maxId) {
				maxId = num;
			}
		}

		relationships.push({
			'@_Id': `rId${maxId + 1}`,
			'@_Type': vbaRelType,
			'@_Target': this.vbaProjectPart.startsWith('ppt/')
				? this.vbaProjectPart.slice('ppt/'.length)
				: `/${this.vbaProjectPart}`,
		});

		relsRoot.Relationship = relationships;
		relsData.Relationships = relsRoot;
		zip.file(relsPath, this.builder.build(relsData));
	}

	/**
	 * Convert all XML parts in the ZIP archive from Transitional namespace URIs
	 * to Strict namespace URIs.
	 *
	 * This is the final step in the save pipeline when the effective conformance
	 * class is `'strict'`. It re-parses each XML entry, applies
	 * `convertXmlToStrict` in-place, and writes the converted XML back.
	 *
	 * The `p:presentation` root element receives `conformance="strict"` to
	 * satisfy the ISO/IEC 29500 Strict schema.
	 */
	protected async convertZipToStrictConformance(zip: JSZip): Promise<void> {
		const xmlPaths: string[] = [];
		zip.forEach((relativePath) => {
			if (relativePath.endsWith('.xml') || relativePath.endsWith('.rels')) {
				xmlPaths.push(relativePath);
			}
		});

		// Use the original (unwrapped) parser for this conversion — the Proxy
		// wrapper would auto-normalize Strict→Transitional which is the opposite
		// of what we want.
		const rawParser =
			(this as unknown as { _originalParser?: unknown })._originalParser || this.parser;
		const parse =
			typeof (rawParser as { parse?: unknown }).parse === 'function'
				? (rawParser as { parse: (s: string) => unknown }).parse.bind(rawParser)
				: this.parser.parse.bind(this.parser);

		for (const path of xmlPaths) {
			const file = zip.file(path);
			if (!file) {
				continue;
			}

			const xmlText = await file.async('string');
			if (!xmlText.trim()) {
				continue;
			}

			// presentation.xml gets the conformance="strict" attribute, so it is
			// always rebuilt. Every other part with no Strict/Transitional URI to
			// convert (custom XML parts, most slide/media relationship targets,
			// tags, ...) has nothing for `convertXmlToStrict` to change; skip the
			// needless reparse/rebuild cycle rather than reformatting the part
			// (self-closing tags, whitespace, attribute quoting) for no reason.
			const isPresentationXml = path === 'ppt/presentation.xml';
			if (!isPresentationXml && !containsConvertibleStrictNamespaceAttribute(xmlText)) {
				continue;
			}

			try {
				const parsed = parse(xmlText) as Record<string, unknown>;
				if (typeof parsed !== 'object' || parsed === null) {
					continue;
				}

				convertXmlToStrict(parsed, isPresentationXml);

				const converted = String(this.builder.build(parsed));
				zip.file(path, converted);
				// The next save compares the parts of the open package with what it last wrote.
				if (zip === this.zip) {
					noteRewrittenNotesPart(this.readNotesParts, path, xmlText, converted);
				}
			} catch {
				// If a part fails to parse (binary content with .xml extension, etc.)
				// leave it unchanged — this is a best-effort conversion.
			}
		}
	}
}
