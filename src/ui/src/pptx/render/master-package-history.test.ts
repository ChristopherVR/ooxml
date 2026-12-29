import { PptxHandler, PresentationBuilder } from 'ooxml-core/pptx';
import type { PptxData, PptxSlideMaster } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import type { MasterViewTarget } from './master-view';
import {
	clampMasterViewTarget,
	crossedMasterPackage,
	historyPackage,
} from './master-package-history';
import { applyMasterViewCrudAction } from './master-view-crud';
import type { MasterViewCrudActionId } from './master-view-crud';

function parts(masters: readonly PptxSlideMaster[] | undefined) {
	return (masters ?? []).map((master) => ({
		path: master.path,
		name: master.name,
		layouts: master.layouts?.map((layout) => `${layout.path} ${layout.name}`),
	}));
}

async function reload(handler: PptxHandler, data: PptxData, masters: PptxSlideMaster[]) {
	const bytes = await handler.save(data.slides, { slideMasters: masters });
	return new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
}

/** A deck with a second master, so that there is one to delete. */
async function twoMasters() {
	const { handler, data } = await PresentationBuilder.create();
	const added = await applyMasterViewCrudAction(handler, data, 'addMaster', {
		tab: 'slides',
		masterIndex: 0,
		layoutIndex: null,
	});
	if (!added.ok) throw new Error(added.reason);
	return added;
}

describe('undoing a Slide Master view command', () => {
	const commands: [MasterViewCrudActionId, number, number | null][] = [
		['addLayout', 0, null],
		['duplicateLayout', 0, 0],
		['deleteLayout', 0, 1],
		['renameLayout', 0, 0],
		['addMaster', 0, null],
		['duplicateMaster', 0, null],
		['deleteMaster', 1, null],
		['renameMaster', 0, null],
	];

	it.each(commands)(
		'writes the deck from before %s back, also after it was saved',
		async (id, masterIndex, layoutIndex) => {
			const { handler, data } = await twoMasters();
			const recorded = structuredClone(data.slideMasters!);
			const before = parts(recorded);
			const target: MasterViewTarget = { tab: 'slides', masterIndex, layoutIndex };
			const result = await applyMasterViewCrudAction(handler, data, id, target, {
				name: 'Renamed',
			});
			if (!result.ok) throw new Error(result.reason);
			const after = result.data.slideMasters!;
			expect(parts(after)).not.toStrictEqual(before);
			await reload(result.handler, result.data, after);

			const undone = await reload(handler, data, recorded);
			expect(parts(undone.slideMasters)).toStrictEqual(before);
			const redone = await reload(result.handler, result.data, after);
			expect(parts(redone.slideMasters)).toStrictEqual(parts(after));
		},
		60_000,
	);
});

describe('crossedMasterPackage', () => {
	const first = {} as PptxHandler;
	const second = {} as PptxHandler;
	const masters = [{ path: 'm' }] as PptxSlideMaster[];

	it('hands back the package of the target when the step crosses a command', () => {
		expect(
			crossedMasterPackage(
				{ masterPackage: historyPackage(second) },
				{ masterPackage: historyPackage(first, []), slideMasters: masters },
			),
		).toStrictEqual({ handler: first, layoutOptions: [], slideMasters: masters });
	});

	it('is nothing on the same package, or with no record', () => {
		const step = { masterPackage: historyPackage(first), slideMasters: masters };
		expect(crossedMasterPackage(step, step)).toBeUndefined();
		expect(crossedMasterPackage(step, {})).toBeUndefined();
		expect(historyPackage(null)).toBeUndefined();
	});
});

describe('clampMasterViewTarget', () => {
	const masters = [{ path: 'm', layouts: [{ path: 'a' }] }] as PptxSlideMaster[];

	it('keeps a selection that exists and pulls back one that was taken away', () => {
		const kept = { masterIndex: 0, layoutIndex: 0 };
		expect(clampMasterViewTarget(masters, kept)).toBe(kept);
		expect(clampMasterViewTarget(masters, { masterIndex: 1, layoutIndex: 3 })).toStrictEqual({
			masterIndex: 0,
			layoutIndex: null,
		});
		expect(clampMasterViewTarget(masters, { masterIndex: 0, layoutIndex: 5 })).toStrictEqual({
			masterIndex: 0,
			layoutIndex: 0,
		});
	});
});
