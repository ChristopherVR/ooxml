import { DEFAULTS, fail } from './package-common';
import { parseVsdx } from './parser';
import { growAutoSizePages } from './edit-page-auto-size';
import { ensureStencilMaster } from './edit-stencil-master';
import { importStencilMaster } from './edit-stencil-import';
import { isStencilMasterChange } from './edit-change-shape-commands';
import { isVisioMasterDrop } from './edit-master-drop-commands';
import { isVisioPageEdit } from './edit-commands';
import { loadModule } from './load-module';
import type { VisioStencilSource } from './stencil-source';
import type { VisioMasterInstanceEdit } from './edit-master-instance-commands';
import type { EditVsdxOptions, EditVsdxResult, VisioEdit } from './edit';

/** Runs one `insert-master-instance` alone and reports the master's layers and kind. */
export type LoneMasterInstance = (
	bytes: Uint8Array,
	edit: VisioMasterInstanceEdit,
	info: { layers: string[]; group: boolean },
) => Promise<EditVsdxResult>;

/**
 * A transaction with master drops: each drop in order (the master added to the drawing when it
 * comes from a built-in stencil, the instance, then its layers), the remaining edits as one
 * transaction after them, and Auto Size last. Any refusal fails the whole call; the caller's
 * bytes are never changed.
 */
export async function editVsdxMasterDrops(
	source: Uint8Array,
	commands: readonly VisioEdit[],
	options: EditVsdxOptions,
	lone: LoneMasterInstance,
	apply: (bytes: Uint8Array, edits: readonly VisioEdit[]) => Promise<EditVsdxResult>,
): Promise<EditVsdxResult> {
	const limits = { ...DEFAULTS, ...options.limits };
	const maxOutput = options.maxOutputBytes ?? limits.maxInputBytes;
	// Loaded before the clock starts, so a slow download does not count as slow work.
	const orgStencil = commands.some((edit) => 'stencil' in edit && edit.stencil === 'org-chart')
		? (await loadModule(() => import('./org-chart-stencil-data'))).orgStencilBytes()
		: undefined;
	const deadline = Date.now() + limits.maxRuntimeMs;
	const check = () => {
		if (Date.now() >= deadline) fail('LIMIT_RUNTIME', 'Visio edit deadline exceeded.');
	};
	let bytes = source;
	const changed = new Set<string>();
	const diagnostics: EditVsdxResult['diagnostics'][number][] = [];
	const keep = (result: EditVsdxResult): void => {
		bytes = result.bytes;
		for (const part of result.changedParts) changed.add(part);
		for (const item of result.diagnostics)
			if (!diagnostics.some((other) => other.code === item.code)) diagnostics.push(item);
	};
	const touched = new Set<string>();
	// Page edits (a page grown to hold what is dropped) are a transaction of their own and run
	// first: a page with glued connectors cannot be resized.
	const pageEdits = commands.filter(isVisioPageEdit);
	if (pageEdits.length) keep(await apply(bytes, pageEdits));
	const fromStencil = async (stencil: VisioStencilSource, master: string): Promise<string> => {
		const ensured = await importStencilMaster(
			bytes,
			stencil === 'org-chart' ? orgStencil! : stencil,
			master,
			limits,
			maxOutput,
			deadline,
			check,
		);
		bytes = ensured.bytes;
		for (const part of ensured.changedParts) changed.add(part);
		return ensured.masterId;
	};
	for (const drop of commands.filter(isVisioMasterDrop)) {
		check();
		let masterId: string;
		if (drop.type === 'drop-stencil-master') {
			if (drop.stencil) masterId = await fromStencil(drop.stencil, drop.master);
			else {
				const ensured = await ensureStencilMaster(
					bytes,
					drop.master,
					limits,
					maxOutput,
					deadline,
					check,
				);
				bytes = ensured.bytes;
				for (const part of ensured.changedParts) changed.add(part);
				masterId = ensured.masterId;
			}
		} else masterId = drop.masterId;
		const info = { layers: [] as string[], group: false };
		keep(
			await lone(
				bytes,
				drop.type === 'insert-master-instance'
					? { ...drop }
					: {
							type: 'insert-master-instance',
							pageId: drop.pageId,
							shapeId: drop.shapeId,
							masterId,
							x: drop.x,
							y: drop.y,
						},
				info,
			),
		);
		touched.add(drop.pageId);
		// Visio maps the master's layers onto the page by name and adds the missing ones.
		if (info.layers.length && !info.group) {
			const page = (
				await parseVsdx(bytes, options.limits ? { limits: options.limits } : {})
			).pages.find((item) => item.id === drop.pageId);
			const known = new Map(
				(page?.layers ?? []).map((layer) => [layer.name.toLowerCase(), layer.id]),
			);
			const layerIds = info.layers.flatMap((name) => known.get(name.toLowerCase()) ?? []);
			const newLayers = info.layers.filter((name) => !known.has(name.toLowerCase()));
			try {
				keep(
					await apply(bytes, [
						{
							type: 'assign-layers',
							pageId: drop.pageId,
							shapeIds: [drop.shapeId],
							layerIds,
							...(newLayers.length ? { newLayers } : {}),
						},
					]),
				);
			} catch {
				// A locked or formula-driven layer keeps the drop; the shape inherits its membership.
			}
		}
	}
	const rest: VisioEdit[] = [];
	for (const command of commands) {
		if (isVisioMasterDrop(command) || isVisioPageEdit(command)) continue;
		if (!isStencilMasterChange(command)) {
			rest.push(command);
			continue;
		}
		// The master is in the drawing now, so the shape takes it by its ID there.
		check();
		const { type, pageId, shapeId, stencil, master } = command;
		rest.push({ type, pageId, shapeId, masterId: await fromStencil(stencil, master) });
	}
	// Deleting a stencil instance changes the page that glue edits are worked out on, so a batch
	// that glues connectors and deletes shapes (Delete Position in an org chart) runs the
	// deletions last, in a transaction of their own. The call is still one edit for the caller.
	const deletions = rest.filter((command) => command.type === 'delete-shape');
	const split = deletions.length > 0 && rest.some((command) => command.type === 'glue-connector');
	if (split) {
		keep(
			await apply(
				bytes,
				rest.filter((command) => command.type !== 'delete-shape'),
			),
		);
		keep(await apply(bytes, deletions));
	} else if (rest.length) keep(await apply(bytes, rest));
	const result = {
		bytes,
		changedParts: [...changed],
		diagnostics: diagnostics.filter((item) => item.code !== 'edit-layers-experimental'),
	};
	return growAutoSizePages(touched, result, options.limits, apply);
}
