import { canEditDiagram } from './controller';
import type { VisioPage } from 'ooxml-core/visio';
import {
	VISIO_DATA_GRAPHIC_FILL_ROW,
	VISIO_DATA_GRAPHIC_POSITIONS,
	visioColorRules,
	visioAutoSpaceDataGraphicEdits,
	visioDataGraphicConfigs,
	visioDataGraphicEdits,
	visioDataGraphicFields,
	visioDataGraphicOwners,
	visioPositionDataGraphicEdits,
	type VisioDataGraphicPosition,
	visioLegendEdits,
	visioRemoveDataGraphicEdits,
	visioShapeDataRow,
	visioSetDataGraphicItemEdits,
	editErrorMessage,
	loadModule,
	type VisioDataGraphicItem,
} from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller';
import type { VisioDataCommand } from './ribbon-action';
import type { RibbonCommand } from './ribbon-parts';
import type { DataGraphicForm } from './data-graphic-form';
import { onlySelectedShape } from './shape-inspector';
import { ViewerDataSources } from './viewer-data-sources';
import { ViewerDataLinks } from './viewer-data-links';
import type { ViewerShapeData } from './viewer-shape-data';
import { ViewerGraphicFields } from './viewer-data-fields';
import type { ViewerAdvancedGraphics } from './viewer-data-advanced';
import { ViewerDataVisualizer } from './viewer-data-visualizer';
import { GRAPHIC_KINDS as KINDS, kindLabel } from './viewer-data-labels';

type Run = (action: () => Promise<void>, success: string) => void;
const POSITION_PREFIX = 'graphic-position-';

/**
 * Visio's Data tab: Quick and Custom Import of a local workbook or CSV into a saved recordset,
 * Refresh All, the External Data window with row linking, data graphics, a legend and the
 * Define Shape Data dialog. Documents stay local; nothing is fetched.
 */
export class ViewerData {
	readonly sources: ViewerDataSources;
	/** The Data Graphics dialog; it and its wording load when it is first opened. */
	#graphics: DataGraphicForm | undefined;
	/** Define Shape Data and Advanced Data Graphics load when they are first opened, too. */
	#shapeData: ViewerShapeData | undefined;
	#advanced: ViewerAdvancedGraphics | undefined;
	/** Counts closings: a form still loading then does not open. */
	#closed = 0;
	readonly links: ViewerDataLinks;
	readonly fields: ViewerGraphicFields;
	readonly visualizer: ViewerDataVisualizer;
	/** Set while the item form edits one item of Advanced Data Graphics (undefined replacing: new). */
	#item: { replacing: VisioDataGraphicItem | undefined } | undefined;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
		private readonly run: Run,
	) {
		this.links = new ViewerDataLinks(root, controller, announce, run);
		this.sources = new ViewerDataSources(root, controller, announce, run, this.links);
		this.links.onRefresh = () => void this.sources.refresh();
		this.fields = new ViewerGraphicFields(root, controller, run);
		this.visualizer = new ViewerDataVisualizer(controller, announce, run, this.sources.picker);
	}
	/** Code of a dialog, unless it cannot be had or the drawing changed or went while it loaded. */
	async #load<T>(load: () => Promise<T>): Promise<T | undefined> {
		const closed = this.#closed;
		const page = this.#page();
		try {
			const loaded = await loadModule(load);
			if (closed === this.#closed && this.#page() === page && this.#editable(this.controller.state))
				return loaded;
		} catch (error) {
			this.announce(editErrorMessage(error));
		}
		return undefined;
	}
	async #defineShapeData(): Promise<void> {
		if (!this.#shapeData) {
			const loaded = await this.#load(() => import('./viewer-shape-data'));
			if (!loaded) return;
			this.#shapeData ??= new loaded.ViewerShapeData(this.root, this.controller, this.announce);
		}
		this.#shapeData.open();
	}
	async #editGraphic(): Promise<void> {
		if (!this.#advanced) {
			const loaded = await this.#load(() => import('./viewer-data-advanced'));
			if (!loaded) return;
			this.#advanced ??= new loaded.ViewerAdvancedGraphics(
				this.root,
				this.controller,
				this.announce,
				this.run,
				(page) => this.#targets(page),
			);
			this.#advanced.onEdit = (item) => this.#editItem(item);
		}
		this.#advanced.open();
	}
	/** Open the graphics form for one Advanced Data Graphics item, or a new one. */
	#editItem(item: VisioDataGraphicItem | undefined): void {
		const page = this.#page();
		if (!page) return;
		this.#item = { replacing: item };
		this.#advanced?.dialog.dialog.close();
		void this.#showGraphics(page, item);
	}
	async #showGraphics(page: VisioPage, item?: Partial<VisioDataGraphicItem>): Promise<void> {
		if (!this.#graphics) {
			const loaded = await this.#load(() => import('./data-graphic-form'));
			if (!loaded) return;
			this.#graphics ??= new loaded.DataGraphicForm(this.root, (button) =>
				this.#applyGraphic(button),
			);
		}
		this.#graphics.open(page, item);
	}
	#editable(state: ViewerState): boolean {
		return canEditDiagram(state) && !state.loading && !state.edit.busy;
	}
	#page(): VisioPage | undefined {
		const state = this.controller.state;
		return state.document?.pages[state.pageIndex];
	}
	/** Selected top-level shapes, or every top-level shape on the page. */
	#targets(page: VisioPage): string[] {
		const selected = this.controller.state.selectedShapes
			.filter((shape) => !shape.pageId || shape.pageId === page.id)
			.map((shape) => shape.id)
			.filter((id) => page.shapes.some((shape) => shape.id === id));
		return selected.length ? selected : page.shapes.map((shape) => shape.id);
	}
	handle(command: VisioDataCommand): void {
		const state = this.controller.state;
		if (command === 'external-data-window') return this.links.toggle();
		if (command === 'graphic-fields') return this.fields.toggle();
		this.#item = undefined;
		if (!this.#editable(state)) return;
		if (command === 'define-shape-data') return void this.#defineShapeData();
		if (command === 'graphic-advanced') return void this.#editGraphic();
		if (command === 'visualizer-template') return this.visualizer.downloadTemplate();
		if (command === 'visualizer-refresh') return void this.visualizer.refresh();
		if (command.startsWith('visualizer-'))
			return void this.visualizer.create(
				command === 'visualizer-basic' ? 'basic' : 'cross-functional',
			);
		if (command === 'link-data') {
			this.links.show();
			if (!state.document?.dataRecordsets?.length) void this.sources.import('link');
			return;
		}
		if (command === 'quick-import' || command === 'custom-import')
			return void this.sources.import(command === 'custom-import' ? 'custom' : 'quick');
		if (command === 'refresh') return void this.sources.refresh();
		const page = this.#page();
		if (!page) return;
		if (command === 'graphic-remove') {
			const targets = this.#targets(page);
			const all = targets.length === page.shapes.length;
			const edits = visioRemoveDataGraphicEdits(page, all ? [...targets, 'legend'] : targets);
			if (!edits.length) return this.announce('No data graphics to remove.');
			return this.run(() => this.controller.applyEdits(edits), 'Removed data graphics.');
		}
		if (
			command === 'graphic-auto-space' ||
			command === 'graphic-configure' ||
			command.startsWith(POSITION_PREFIX)
		)
			return this.#arrange(page, command);
		if (command === 'legend') return this.#legend(page, 'vertical');
		if (command === 'legend-horizontal') return this.#legend(page, 'horizontal');
		if (!visioDataGraphicFields(page).length)
			return this.announce(
				'Link or define Shape Data first; data graphics display Shape Data fields.',
			);
		void this.#showGraphics(page, { kind: KINDS[command] ?? 'text' });
	}
	/** Data Graphics Position, Configure and Auto Space act on graphics this viewer generated. */
	#arrange(page: VisioPage, command: VisioDataCommand): void {
		const targets = this.#targets(page);
		const owners = targets.filter((id) => visioDataGraphicConfigs(page, id).length);
		if (!owners.length)
			return this.announce('Select a shape with a text callout, data bar or icon set first.');
		if (command === 'graphic-configure') {
			const config = visioDataGraphicConfigs(page, owners[0]!)[0]!;
			void this.#showGraphics(page, config);
			return;
		}
		const edits =
			command === 'graphic-auto-space'
				? visioAutoSpaceDataGraphicEdits(page, owners)
				: visioPositionDataGraphicEdits(
						page,
						owners,
						command.slice(POSITION_PREFIX.length) as VisioDataGraphicPosition,
					);
		this.run(
			() => this.controller.applyEdits(edits),
			command === 'graphic-auto-space'
				? 'Spaced the data graphics so they do not overlap.'
				: 'Moved the data graphics.',
		);
	}
	#applyGraphic(button: string): void {
		const form = this.#graphics;
		if (!form) return;
		if (button === 'Cancel') {
			form.dialog.close();
			if (this.#item) this.#advanced?.dialog.dialog.show();
			return;
		}
		const page = this.#page();
		if (!page) return;
		const item = form.read();
		if (!item) return;
		if (this.#item) return this.#applyItem(form, page, item);
		const edits = visioDataGraphicEdits(page, this.#targets(page), item);
		if (!edits.length) return form.refuse('No shapes have a usable value for this field.');
		form.dialog.close();
		this.run(
			() => this.controller.applyEdits(edits),
			`Applied ${kindLabel(item.kind)} data graphics.`,
		);
	}
	/** The item form of Advanced Data Graphics: add the item, or change the one being edited. */
	#applyItem(form: DataGraphicForm, page: VisioPage, item: VisioDataGraphicItem): void {
		const replacing = this.#item?.replacing;
		const edits = visioSetDataGraphicItemEdits(page, this.#targets(page), item, replacing);
		if (!edits.length) return form.refuse('No shapes have a usable value for this field.');
		form.dialog.close();
		this.run(
			async () => {
				await this.controller.applyEdits(edits);
				this.#advanced?.refresh();
				this.#advanced?.dialog.dialog.show();
			},
			replacing ? 'Changed the data graphic item.' : 'Added the item to the data graphic.',
		);
	}
	#legend(page: VisioPage, orientation: 'vertical' | 'horizontal'): void {
		const coloured = page.shapes.filter((shape) =>
			visioShapeDataRow(shape, VISIO_DATA_GRAPHIC_FILL_ROW),
		);
		if (!coloured.length)
			return this.announce('Apply Color by Value first; the legend describes it.');
		const field = visioShapeDataRow(coloured[0]!, VISIO_DATA_GRAPHIC_FILL_ROW)!.label ?? '';
		const title = visioDataGraphicFields(page).find((item) => item.name === field)?.label ?? field;
		const rules = visioColorRules(
			page,
			coloured.map((shape) => shape.id),
			field,
		).rules;
		// One edit: an earlier legend is replaced, so the legend stays a single undo step.
		const edits = [
			...visioRemoveDataGraphicEdits(page, ['legend']),
			...visioLegendEdits(page, title, rules, orientation),
		];
		this.run(() => this.controller.applyEdits(edits), 'Inserted a legend for Color by Value.');
	}
	wire(viewport: HTMLElement): () => void {
		const disposeLinks = this.links.wire(viewport);
		const Abort = this.root.ownerDocument.defaultView?.AbortController ?? AbortController;
		const events = new Abort();
		this.root.addEventListener(
			'click',
			(event) => {
				if ((event.target as Element)?.closest?.('[data-define-shape-data]'))
					void this.#defineShapeData();
			},
			{ signal: events.signal },
		);
		return () => {
			events.abort();
			this.#closed++;
			disposeLinks();
			for (const dialog of [
				this.sources.importer,
				this.#graphics,
				this.#advanced?.dialog,
				this.#shapeData?.form,
			])
				dialog?.dialog.close();
		};
	}
	#renderVisualizer(state: ViewerState, editing: boolean): void {
		const page = state.document?.pages[state.pageIndex];
		const set = (name: string, enabled: boolean, title?: string) => {
			const control = this.root.querySelector<RibbonCommand>(`[command="${name}"]`);
			if (!control) return;
			control.disabled = !enabled;
			if (title) control.title = title;
		};
		for (const id of ['visualizer-basic', 'visualizer-cross-functional'])
			set(id, editing && !!page);
		set(
			'visualizer-refresh',
			editing && this.visualizer.drawn(page),
			'Redraw the diagram from the edited table.',
		);
		const menu = this.root.querySelector<RibbonCommand>('[data-menu="data-visualizer"]');
		if (menu) menu.disabled = !editing || !page;
		set('advanced-data-graphics', editing && !!page && visioDataGraphicFields(page).length > 0);
	}
	render(state: ViewerState): void {
		const editing = this.#editable(state);
		const page = state.document?.pages[state.pageIndex];
		const button = (name: string) => this.root.querySelector<RibbonCommand>(`[command="${name}"]`);
		const set = (name: string, enabled: boolean, title?: string) => {
			const control = button(name);
			if (!control) return;
			control.disabled = !enabled;
			if (title) control.title = title;
		};
		const local = 'Open a .vsdx file to import data. Documents stay on this device.';
		set(
			'quick-import',
			editing && !!page,
			editing ? 'Import an Excel workbook or CSV file from this device.' : local,
		);
		set(
			'custom-import',
			editing && !!page,
			editing ? 'Choose the worksheet, range and header row to import.' : local,
		);
		const recordsets = state.document?.dataRecordsets?.length ?? 0;
		set(
			'refresh-all',
			editing && recordsets > 0,
			recordsets ? 'Read the source files again and update linked shapes.' : 'Import data first.',
		);
		const fields = page ? visioDataGraphicFields(page).length : 0;
		for (const id of [
			'graphic-text',
			'graphic-bar',
			'graphic-icon',
			'graphic-color',
			'graphic-remove',
		])
			set(id, editing && fields > 0);
		const arranged =
			editing &&
			!!page &&
			visioDataGraphicOwners(page).some((owner) => visioDataGraphicConfigs(page, owner).length > 0);
		for (const id of ['graphic-configure', 'graphic-auto-space', 'graphic-position'])
			set(id, arranged);
		for (const place of VISIO_DATA_GRAPHIC_POSITIONS) set(POSITION_PREFIX + place, arranged);
		const positionMenu = this.root.querySelector<RibbonCommand>('[data-menu="graphic-position"]');
		if (positionMenu) positionMenu.disabled = !arranged;
		const menuButton = this.root.querySelector<RibbonCommand>('[data-menu="data-graphics"]');
		if (menuButton) menuButton.disabled = !editing || !fields;
		const coloured = !!page?.shapes.some((shape) =>
			visioShapeDataRow(shape, VISIO_DATA_GRAPHIC_FILL_ROW),
		);
		set('legend-vertical', editing && coloured);
		set('legend-horizontal', editing && coloured);
		const legend = this.root.querySelector<RibbonCommand>('[data-menu="insert-legend"]');
		if (legend) {
			legend.disabled = !editing || !coloured;
			legend.title = coloured ? 'Insert Legend' : 'Insert Legend: apply Color by Value first.';
		}
		this.links.render(state);
		const one = editing && !!onlySelectedShape(state);
		for (const item of this.root.querySelectorAll<HTMLButtonElement>('[data-define-shape-data]')) {
			item.disabled = !one;
			item.title = one
				? "Add, change or delete this shape's Shape Data."
				: 'Select one shape on an editable drawing to define Shape Data.';
		}
		this.#shapeData?.render(state);
		this.fields.render(state);
		this.#renderVisualizer(state, editing);
		for (const dialog of [this.sources.importer, this.#graphics, this.#advanced?.dialog])
			if (dialog?.dialog.open && (!canEditDiagram(state) || state.loading)) dialog.dialog.close();
	}
}
