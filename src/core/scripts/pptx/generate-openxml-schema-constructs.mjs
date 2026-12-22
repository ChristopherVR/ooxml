import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';

const [strictDir, transitionalDir, outputDir = 'pptx/core/openxml'] = process.argv.slice(2);
if (!strictDir || !transitionalDir) {
	throw new Error(
		'Usage: bun generate-openxml-schema-constructs.mjs <strict-dir> <transitional-dir> [output-dir]',
	);
}
const schemas = [
	['presentation', 'pml.xsd'],
	['drawing', 'dml-main.xsd'],
	['chart', 'dml-chart.xsd'],
	['diagram', 'dml-diagram.xsd'],
];
const kinds = ['element', 'complexType', 'simpleType', 'attribute', 'group', 'attributeGroup'];

function readConstructs(schemaDir) {
	const constructs = new Set();
	for (const [vocabulary, file] of schemas) {
		const source = readFileSync(join(schemaDir, file), 'utf8');
		for (const kind of kinds) {
			const pattern = new RegExp(`<xsd:${kind}\\s+name="([^"]+)"`, 'gu');
			for (const match of source.matchAll(pattern)) {
				constructs.add(`${vocabulary}:${kind}:${match[1]}`);
			}
		}
	}
	return [...constructs].sort();
}

/** Eight ids to a line. */
function rowsOf(constructs) {
	return Array.from(
		{ length: Math.ceil(constructs.length / 8) },
		(_, index) =>
			`\t${constructs
				.slice(index * 8, index * 8 + 8)
				.map((id) => JSON.stringify(id))
				.join(', ')},`,
	);
}

function transitionalSource(constructs) {
	return [
		'/** Generated from the ECMA-376 5th edition Transitional XSD set. */',
		'// oxfmt-ignore',
		'export const OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS = [',
		...rowsOf(constructs),
		'] as const;',
		'',
	].join('\n');
}

/** Strict as Transitional without what only Transitional names, so shared names are held once. */
function strictSource(strict, transitional) {
	const missing = strict.filter((id) => !transitional.includes(id));
	if (missing.length) throw new Error(`Only Strict names these: ${missing.join(', ')}`);
	return `/** Generated from the ECMA-376 5th edition Strict XSD set. */
import { OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS } from './schema-constructs-transitional.generated';

// Strict is Transitional without these, so the shared names are held once.
// oxfmt-ignore
const TRANSITIONAL_ONLY = [
${rowsOf(transitional.filter((id) => !strict.includes(id))).join('\n')}
] as const;

type StrictSchemaConstructId = Exclude<
	(typeof OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS)[number],
	(typeof TRANSITIONAL_ONLY)[number]
>;

export const OPENXML_STRICT_SCHEMA_CONSTRUCT_IDS: readonly StrictSchemaConstructId[] =
	/* @__PURE__ */ withoutTransitionalOnly();

function withoutTransitionalOnly(): StrictSchemaConstructId[] {
	const left = new Set<string>(TRANSITIONAL_ONLY);
	return OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS.filter(
		(id): id is StrictSchemaConstructId => !left.has(id),
	);
}
`;
}

const strict = readConstructs(strictDir);
const transitional = readConstructs(transitionalDir);
const destination = resolve(outputDir);
mkdirSync(destination, { recursive: true });
writeFileSync(
	join(destination, 'schema-constructs-strict.generated.ts'),
	strictSource(strict, transitional),
);
writeFileSync(
	join(destination, 'schema-constructs-transitional.generated.ts'),
	transitionalSource(transitional),
);
writeFileSync(
	join(destination, 'schema-constructs.generated.ts'),
	`import { OPENXML_STRICT_SCHEMA_CONSTRUCT_IDS } from './schema-constructs-strict.generated';
import { OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS } from './schema-constructs-transitional.generated';

export { OPENXML_STRICT_SCHEMA_CONSTRUCT_IDS, OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS };
export const OPENXML_SCHEMA_CONSTRUCT_IDS = [
\t...new Set([...OPENXML_STRICT_SCHEMA_CONSTRUCT_IDS, ...OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS]),
] as const;
`,
);
console.log(`Wrote ${strict.length} Strict and ${transitional.length} Transitional constructs.`);
