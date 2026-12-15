import { expect, it } from 'vitest';
import { styleAt } from '../styles';
import { loadOds } from './read';
import { saveOds } from './write';
import { odsPackage, table } from './test-support';

it.each(['', ' fo:color="#123456"'])(
	'keeps automatic text distinct from explicit black for default %s',
	async (foreground) => {
		const body = table(
			'<table:table-row>' +
				['Default', 'auto', 'black']
					.map(
						(name) =>
							`<table:table-cell table:style-name="${name}" office:value-type="string"><text:p>${name}</text:p></table:table-cell>`,
					)
					.join('') +
				'</table:table-row>',
		);
		const styles = `<style:style style:family="table-cell" style:name="Default"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt"${foreground}/></style:style>
	<style:style style:family="table-cell" style:name="auto" style:parent-style-name="Default"><style:text-properties style:use-window-font-color="true"/></style:style>
	<style:style style:family="table-cell" style:name="black" style:parent-style-name="auto"><style:text-properties fo:color="#000000"/></style:style>`;
		const source = await loadOds(await odsPackage({ body, styles }));
		for (const book of [source, await loadOds(await saveOds(source))]) {
			const cells = book.sheets[0]!.rows.get(0)!;
			const colors = [0, 1, 2].map((col) => styleAt(book, cells.get(col)?.styleId).font.color);
			expect(colors).toEqual([
				foreground ? { rgb: 'FF123456' } : { auto: true },
				{ auto: true },
				{ rgb: 'FF000000' },
			]);
		}
	},
);
