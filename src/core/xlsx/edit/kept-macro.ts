import { parseXml, type XmlElement } from '../../xml/index';
import type { DrawingObject } from '../model';
import { buttonAssignment } from '../read/form-button';
import { drawingMacroFrames, foreignAssignment } from './drawing-macros';

/** A saved macro assignment this editor shows and keeps, and never runs. */
export interface KeptMacro {
	/** The assignment as the file stores it, without the leading book qualifier when it has one. */
	name: string;
	/** `workbook`: a procedure of another workbook. `expression`: anything else that is no name. */
	kind: 'workbook' | 'expression';
	/** One-based index into the workbook's external links, when the assignment uses one. */
	link?: number;
}

/** Reads a raw `macro` attribute; undefined for a local procedure or no assignment. */
export function keptMacroOf(raw: string): KeptMacro | undefined {
	const text = raw.trim().slice(0, 1024);
	if (!text || buttonAssignment(text)) return undefined;
	const at = text.lastIndexOf('!');
	const book = text.slice(0, Math.max(0, at));
	const name = text.slice(at + 1);
	// Only a plain procedure name behind a book is known to be a macro of another workbook.
	if (at <= 0 || book === '[0]' || buttonAssignment(name) !== name)
		return { name: text, kind: 'expression' };
	const link = /^\[(\d{1,6})\]$/.exec(book)?.[1];
	return {
		name: link ? name : text,
		kind: 'workbook',
		...(link ? { link: Number(link) } : {}),
	};
}

const known = new WeakMap<DrawingObject, { xml: string; macro: KeptMacro | undefined }>();

/** The assignment of a button, picture, shape, connector or chart that is no local procedure. */
export function keptMacro(drawing: DrawingObject): KeptMacro | undefined {
	if (drawing.kind === 'formControl') {
		// Null also stands for two saved forms that disagree; only a readable one is described.
		if (drawing.activeX || drawing.assignedMacro !== null) return undefined;
		if (drawing.savedMacro) return keptMacroOf(drawing.savedMacro);
	} else if (drawing.kind !== 'image' && drawing.kind !== 'chart' && drawing.kind !== 'unsupported')
		return undefined;
	const xml =
		drawing.sourceXml ||
		(drawing.kind === 'unsupported' ? drawing.shape?.sourceShapeXml : undefined);
	if (!xml || !xml.includes('macro=')) return undefined;
	const cached = known.get(drawing);
	if (cached?.xml === xml) return cached.macro;
	const macro = keptMacroOf(assignmentIn(xml, drawing.kind === 'formControl') ?? '');
	known.set(drawing, { xml, macro });
	return macro;
}

/** Whether Assign Macro can replace or clear a kept assignment. */
export function canReplaceMacro(drawing: DrawingObject): boolean {
	return drawing.kind === 'formControl'
		? drawing.controlType === 'button' && !!keptMacro(drawing)
		: !!foreignAssignment(drawing);
}

function assignmentIn(xml: string, control: boolean): string | undefined {
	const root = parseXml(xml, { label: 'Excel macro assignment' }).documentElement;
	if (control) {
		const frame: XmlElement | undefined = Array.from(root.getElementsByTagName('*')).find(
			(node) => node.localName === 'sp',
		);
		return frame?.getAttribute('macro') ?? undefined;
	}
	const frames = drawingMacroFrames(root);
	// The members of a group have assignments of their own.
	return frames.length === 1 ? (frames[0]!.getAttribute('macro') ?? undefined) : undefined;
}
