import { loadXlsx } from '../../../xlsx/read/index';
import { saveXlsx } from '../../../xlsx/write/index';
import { HEAD, miniPackage, R, ws, X } from '../../../xlsx/write/mini-package-fixtures';
import type { SecurityCase } from '../case';

const PART = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** A sheet with `count` query tables, none of which has the defined name Excel needs. */
function manyQueries(count: number): Promise<Uint8Array> {
	const parts: Record<string, string> = {};
	let types = '';
	let links = '';
	let tables = '';
	for (let i = 1; i <= count; i++) {
		const row = i * 3;
		parts[`xl/tables/table${i}.xml`] =
			`${HEAD}<table xmlns="${X}" id="${i}" name="T${i}" displayName="T${i}" ref="A${row}:A${row + 1}" tableType="queryTable"><tableColumns count="1"><tableColumn id="1" name="a" queryTableFieldId="1"/></tableColumns></table>`;
		parts[`xl/tables/_rels/table${i}.xml.rels`] =
			`${HEAD}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${R}/queryTable" Target="../queryTables/queryTable${i}.xml"/></Relationships>`;
		parts[`xl/queryTables/queryTable${i}.xml`] =
			`${HEAD}<queryTable xmlns="${X}" name="Q${i}" connectionId="1"><queryTableRefresh nextId="2"><queryTableFields count="1"><queryTableField id="1" name="a" tableColumnId="1"/></queryTableFields></queryTableRefresh></queryTable>`;
		types += `<Override PartName="/xl/tables/table${i}.xml" ContentType="${PART}.table+xml"/><Override PartName="/xl/queryTables/queryTable${i}.xml" ContentType="${PART}.queryTable+xml"/>`;
		links += `<Relationship Id="rId${i}" Type="${R}/table" Target="../tables/table${i}.xml"/>`;
		tables += `<tablePart r:id="rId${i}"/>`;
	}
	return miniPackage({
		sheets: [
			{
				name: 'Data',
				xml: ws('', '', `<tableParts count="${count}">${tables}</tableParts>`),
				rels: `${HEAD}<Relationships xmlns="${RELS}">${links}</Relationships>`,
			},
		],
		parts,
		contentTypes: types,
	});
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'a sheet of query tables without a name of their own is saved in linear time',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const saved = await loadXlsx(await saveXlsx(await loadXlsx(await manyQueries(800))));
			const names = saved.definedNames.map(({ name }) => name);
			return { names: names.length, distinct: new Set(names).size, last: names.at(-1) };
		},
		expected: { names: 800, distinct: 800, last: 'ExternalData_800' },
	},
];
