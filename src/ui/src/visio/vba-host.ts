import {
	VbaHostError,
	visioVbaHost,
	type VbaOfficeHost,
	type VbaOfficeShape,
} from 'ooxml-core/vba/run';
import {
	readVisioPageCells,
	visioResultEdit,
	type VisioEdit,
	type VisioShape,
} from 'ooxml-core/visio';
import type { ViewerController } from './controller';

/** Resolve handles again after a source-backed edit, which replaces the entire drawing model. */
export function drawingVbaHost(
	controller: ViewerController,
	name: () => string,
	editable: () => boolean,
	signal: AbortSignal,
): VbaOfficeHost {
	const source = controller.sourceGeneration;
	const current = () => {
		if (
			signal.aborted ||
			controller.destroyed ||
			source !== controller.sourceGeneration ||
			controller.state.loading ||
			!controller.state.document
		)
			throw new VbaHostError(424);
		return controller.state.document;
	};
	const requireWrite = () => {
		current();
		if (!editable() || !controller.canEdit || controller.isPreviewing || controller.state.edit.busy)
			throw new VbaHostError(70);
	};
	// Edits by the macro keep its handles live. Other replacements invalidate old handles,
	// even if an undo or a new shape happens to reuse the same identifiers.
	let generation = controller.documentGeneration;
	let epoch = {};
	// Keep at most one page of cached cells, and only after a macro asks for one.
	let cells:
		| {
				page: string;
				generation: number;
				lookup: ReturnType<typeof readVisioPageCells>;
		  }
		| undefined;
	async function cell(page: string, shape: string | undefined, name: string) {
		const before = generation;
		try {
			if (!cells || cells.page !== page || cells.generation !== before) {
				const lookup = readVisioPageCells(controller.exportVsdx().bytes, page);
				cells = { page, generation: before, lookup };
			}
			const lookup = await cells.lookup;
			current();
			if (before !== controller.documentGeneration) throw new VbaHostError(424);
			return lookup(shape, name);
		} catch (error) {
			if (error instanceof VbaHostError) throw error;
			throw new VbaHostError(5, 'The ShapeSheet cell is unavailable.');
		}
	}
	async function commit(run: AbortSignal | undefined, plan: () => Promise<VisioEdit | undefined>) {
		requireWrite();
		const before = generation;
		const allowed = () =>
			!run?.aborted &&
			!signal.aborted &&
			editable() &&
			!controller.isPreviewing &&
			controller.sourceGeneration === source &&
			controller.documentGeneration === before;
		if (!allowed()) throw new VbaHostError(70);
		const draft = await controller.commitTextEdit();
		if (draft.status !== 'unchanged' || !allowed()) throw new VbaHostError(70);
		try {
			const edit = await plan();
			requireWrite();
			if (!allowed()) throw new VbaHostError(70);
			if (!edit) return;
			await controller.applyEdits([edit], allowed);
		} catch (error) {
			if (error instanceof VbaHostError) throw error;
			throw new VbaHostError(70);
		}
		current();
		if (controller.documentGeneration !== before + 1) throw new VbaHostError(424);
		generation = controller.documentGeneration;
	}
	return visioVbaHost({
		name,
		writableText: true,
		writableShapes: true,
		activePage: () => controller.state.pageIndex,
		pages: () => {
			const drawing = current();
			if (generation !== controller.documentGeneration) {
				generation = controller.documentGeneration;
				epoch = {};
			}
			const handle = epoch;
			return drawing.pages.map((page) => {
				const resolve = () => {
					const document = current();
					if (handle !== epoch || generation !== controller.documentGeneration)
						throw new VbaHostError(424);
					if (document === drawing) return page;
					const live = document.pages.filter((item) => item.id === page.id);
					if (live.length !== 1 || !live[0]) throw new VbaHostError(424);
					return live[0];
				};
				return {
					name: page.name,
					get index() {
						return current().pages.indexOf(resolve()) + 1;
					},
					pageSheet: {
						name: 'ThePage',
						shapeType: 1,
						cell: (name: string) => cell(resolve().id, undefined, name),
					},
					...(page.nameU && { nameU: page.nameU }),
					background: page.isBackground,
					id: Number(page.id),
					get shapes() {
						function children(list: () => readonly VisioShape[], nested = false): VbaOfficeShape[] {
							const original = list();
							return original.map((shape) => {
								const target = () => {
									const live = list();
									if (live === original) return shape;
									const matches = live.filter((item) => item.id === shape.id);
									const item = matches[0];
									if (!item || matches.length !== 1 || item.uniqueId !== shape.uniqueId)
										throw new VbaHostError(424);
									return item;
								};
								const read = () => {
									return target().text.plainText;
								};
								return {
									name: shape.name,
									shapeType: shape.visibility?.guide
										? 5
										: shape.kind === 'foreign'
											? 4
											: shape.kind === 'group'
												? 2
												: 3,
									oneD: shape.kind === 'connector' && !shape.visibility?.guide,
									cell: (key: string) => cell(resolve().id, target().id, key),
									...(shape.nameU && { nameU: shape.nameU }),
									...(shape.uniqueId && { uniqueId: shape.uniqueId }),
									...(/^\d+$/u.test(shape.id) && { id: Number(shape.id) }),
									get children() {
										return children(() => target().children, true);
									},
									get text() {
										return read();
									},
									replaceText(text: string, run?: AbortSignal) {
										return commit(run, async () =>
											read() === text
												? undefined
												: {
														type: 'replace-plain-text',
														pageId: page.id,
														shapeId: shape.id,
														text,
													},
										);
									},
									setResultIU(key: string, value: number, run?: AbortSignal) {
										return commit(run, async () => {
											const live = target();
											if (nested || live.kind === 'connector' || live.visibility?.guide)
												throw new VbaHostError(70);
											return visioResultEdit(
												page.id,
												live.id,
												(name) => cell(resolve().id, target().id, name),
												key,
												value,
											);
										});
									},
								};
							});
						}
						return children(() => resolve().shapes);
					},
				};
			});
		},
	});
}
