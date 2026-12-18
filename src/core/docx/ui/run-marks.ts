import type { TextRun } from '../model';
import type { Attrs, Mark, Schema } from 'prosemirror-model';
import { expectDefined } from './defined';
import { extraRunProperties } from './run-extra-mark';

/** ProseMirror marks carrying a text run's character formatting, links, fields and revisions. */
export function marksForRun(run: TextRun, schema: Schema): Mark[] {
	const marks: Mark[] = [];
	const add = (name: string, attrs?: Attrs) =>
		marks.push(expectDefined(schema.marks[name], `${name} mark`).create(attrs));
	if (run.link)
		add('link', {
			href: run.link.href ?? null,
			anchor: run.link.anchor ?? null,
			tooltip: run.link.tooltip ?? null,
			relationshipId: run.link.relationshipId ?? null,
		});
	for (const name of ['bold', 'italic', 'underline', 'strike'] as const) if (run[name]) add(name);
	if (run.highlight) add('highlight', { color: run.highlight });
	if (run.verticalAlign)
		add('verticalAlign', {
			value: run.verticalAlign,
		});
	if (
		run.language !== undefined ||
		run.eastAsiaLanguage !== undefined ||
		run.bidiLanguage !== undefined
	)
		add('language', {
			language: run.language ?? null,
			eastAsiaLanguage: run.eastAsiaLanguage ?? null,
			bidiLanguage: run.bidiLanguage ?? null,
		});
	if (run.rtl !== undefined) add('runRtl', { value: run.rtl });
	if (run.fontFamily || run.fontSize || run.color)
		add('font', {
			family: run.fontFamily || null,
			size: run.fontSize || null,
			color: run.color || null,
		});
	if (run.contentControl)
		add('contentControl', {
			data: JSON.stringify(run.contentControl),
			outer: run.outerContentControls ? JSON.stringify(run.outerContentControls) : '',
		});
	if (run.field)
		add('field', {
			instr: run.field.instr,
			simple: Boolean(run.field.simple),
		});
	const revision = run.revision;
	const added = revision?.kind === 'insert' || revision?.kind === 'moveTo';
	if (revision && (added || revision.kind === 'delete' || revision.kind === 'moveFrom'))
		add(added ? 'insertion' : 'deletion', {
			author: revision.author,
			date: revision.date ?? null,
			dateUtc: revision.dateUtc ?? null,
			id: revision.id,
			move: /^move/.test(revision.kind) && revision.move ? JSON.stringify(revision.move) : null,
		});
	for (const id of [...new Set(run.commentIds ?? [])].sort()) add('comment', { ids: [id] });
	if (run.style) add('characterStyle', { id: run.style });
	const extra = extraRunProperties(run);
	if (extra) add('runProperties', { props: extra });
	return marks;
}
