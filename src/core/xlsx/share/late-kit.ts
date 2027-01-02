// What carries 3D models, linked pictures and extended charts in a shared workbook, in a chunk that
// `late.ts` loads with the first of them. These modules import types only: all else is in `tools`.
import type { PartSpec } from '../collab/keyed';
import type { DrawingObject } from '../model';
import type { AssetCodecs } from './asset-share';
import { chartExShare } from './chart-ex-share';
import type { LateList } from './drawn';
import type { LateTools } from './late';
import { linkedShare } from './linked-share';
import { modelShare } from './model-share';

type Specs = Record<LateList, (codecs: AssetCodecs) => PartSpec<DrawingObject>>;

export function lateKit(tools: LateTools) {
	const { modelDetails, modelSpec } = modelShare(tools);
	const specs = { models: modelSpec, linked: linkedShare(tools), chartex: chartExShare(tools) };
	return { modelDetails, specs: specs as unknown as Specs };
}

export type LateKit = ReturnType<typeof lateKit>;
