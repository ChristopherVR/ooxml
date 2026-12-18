import { readFileSync } from 'node:fs';
import { fixture, relation } from './test-fixtures';
import { writeVisioValidation, type VisioValidation, type VisioValidationRule } from './validation';

/** A drawing Visio 16 saved, from `scripts/office/visio/record-visio-validation-rules.ps1`. */
export const nativeValidation = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/validation-${name}.vsdx`, import.meta.url)));

/** A generated drawing with a validation part. */
export const drawingWithValidation = (
	validation: VisioValidation,
	options: Parameters<typeof fixture>[0] = {},
): Promise<Uint8Array> =>
	fixture({
		...options,
		edit(zip) {
			options.edit?.(zip);
			zip.file('visio/validation.xml', writeVisioValidation(validation));
			add(
				zip,
				'[Content_Types].xml',
				'</Types>',
				'<Override PartName="/visio/validation.xml" ContentType="application/vnd.ms-visio.validation+xml"/>',
			);
			add(
				zip,
				'visio/_rels/document.xml.rels',
				'</Relationships>',
				relation('rIdRules', 'validation', 'validation.xml'),
			);
		},
	});

type Zip = Parameters<NonNullable<NonNullable<Parameters<typeof fixture>[0]>['edit']>>[0];
function add(zip: Zip, path: string, before: string, text: string): void {
	const previous = zip.file(path)!;
	zip.file(
		path,
		previous.async('string').then((xml) => xml.replace(before, text + before)),
	);
}

/** One enabled rule set of shape rules whose tests always fail, so each issue is a filter match. */
export const filterRules = (
	filters: readonly string[],
	extra: Partial<VisioValidationRule> = {},
): VisioValidation => ({
	ruleSets: [
		{
			id: '1',
			nameU: 'Set',
			rules: filters.map((filter, index) => ({
				id: String(index + 1),
				nameU: `Rule${index}`,
				filter,
				test: 'FALSE',
				...extra,
			})),
		},
	],
});
