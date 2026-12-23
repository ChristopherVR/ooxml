// Lists that come with a style someone applied (`stylesForApply`). They have the numbers of the
// document they were made in, where another list can have the same ones here.
import { listLevels, newNumId, nextId } from './numbering-editing';
import type {
	AbstractNumDefinition,
	NumberingCatalog,
	NumberingLevelDefinition,
} from './numbering-model';

/** A style brings one list; this many at most are looked at. */
const MAX_INSTALLED = 10;

const sameLevels = (
	a: Record<number, NumberingLevelDefinition> | undefined,
	b: Record<number, NumberingLevelDefinition>,
): boolean => a !== undefined && JSON.stringify(a) === JSON.stringify(b);

/**
 * `catalog` with the lists of `added`. `numIds` has the number each of them has here where that is
 * another one: a list that is here already is used again, a taken number is left to the list that
 * has it, and what is no list stands for none.
 */
export function withInstalledLists(
	catalog: NumberingCatalog | undefined,
	added: NumberingCatalog,
): { catalog: NumberingCatalog | undefined; numIds: ReadonlyMap<number, number | undefined> } {
	const numIds = new Map<number, number | undefined>();
	const nums = { ...catalog?.nums };
	const abstractNums = { ...catalog?.abstractNums };
	const shared = catalog?.shared === true;
	let changed = false;
	for (const id of Object.keys(added.nums ?? {}).slice(0, MAX_INSTALLED)) {
		const definition = readDefinition(added, id);
		if (!definition) {
			numIds.set(Number(id), undefined);
			continue;
		}
		const holds = (numId: string) =>
			sameLevels(abstractNums[nums[numId]!.abstractNumId]?.levels, definition.levels);
		const known = Object.hasOwn(nums, id);
		if (known && holds(id)) continue;
		// In a shared document somebody else can bring another list with the same number.
		const taken = known || shared;
		let numId = taken ? Object.keys(nums).find(holds) : undefined;
		if (numId === undefined) {
			numId = taken ? newNumId(nums, shared) : id;
			const abstractNumId = Object.hasOwn(abstractNums, definition.id)
				? nextId(Object.keys(abstractNums), 0)
				: definition.id;
			abstractNums[abstractNumId] = { ...definition, id: abstractNumId };
			nums[numId] = { id: numId, abstractNumId };
			changed = true;
		}
		if (numId !== id) numIds.set(Number(id), Number(numId));
	}
	return {
		catalog: changed
			? { ...catalog, nums, abstractNums, warnings: catalog?.warnings ?? [] }
			: catalog,
		numIds,
	};
}

function readDefinition(
	{ nums, abstractNums }: NumberingCatalog,
	numId: string,
): AbstractNumDefinition | undefined {
	// Up to 16 digits: the style of a shared document names a list of the room.
	if (!/^([1-9]\d{0,14}|[1-8]\d{15})$/.test(numId)) return undefined;
	const id = nums[numId]?.abstractNumId;
	if (typeof id !== 'string' || !/^\d{1,10}$/.test(id)) return undefined;
	const abstract = abstractNums?.[id];
	try {
		const levels = listLevels(Object.values(abstract!.levels));
		return { id, levels, ...(abstract!.singleLevel === true && { singleLevel: true }) };
	} catch {
		// Not a list: someone else's editor can send anything.
		return undefined;
	}
}
