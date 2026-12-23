/**
 * The content stream interpreter (ISO 32000-1 sections 8 and 9): runs a page's operators with
 * the graphics and text state and collects what the page shows as text spans, pictures and
 * rules and paths, in reading coordinates. What a clip cuts and what a mesh shading paints is worked
 * out by modules the first page that needs them loads.
 */
import { inlineImage, unitBox, xobjectImage } from './content-images';
import { PAGE_IMAGE_WORK } from './images';
import { insideClip, intersectClips, type ClipBox } from './content-clip';
import { MAX_SEGMENTS, PathBuilder } from './content-paths';
import type { PdfDocument } from './document';
import { PdfFont } from './fonts';
import { EOF, PdfKeyword, PdfLexer } from './lexer';
import { currentMark, markedEntry, type MarkedEntry } from './marked';
import { apply, multiply, type Matrix } from './matrix';
import {
	isName,
	isNumber,
	PdfName,
	PdfStream,
	PdfString,
	type PdfDict,
	type PdfValue,
} from './objects';
import type { MeshPaint } from './content-mesh';
import type {
	PdfGradientFill,
	PdfPageImage,
	PdfPagePath,
	PdfPageRule,
	PdfPatternFill,
	PdfTextSpan,
} from './page-content';
import type { PdfMeshFill } from './shading';

export type { Matrix };
export { apply, multiply };

interface State {
	ctm: Matrix;
	fill: string;
	stroke: string;
	fillComponents: number;
	strokeComponents: number;
	lineWidth: number;
	charSpacing: number;
	wordSpacing: number;
	scale: number;
	leading: number;
	font: PdfFont | undefined;
	fontSize: number;
	render: number;
	rise: number;
	fillAlpha: number;
	strokeAlpha: number;
	lineCap: number;
	lineJoin: number;
	miterLimit: number;
	dash: number[];
	dashPhase: number;
	fillPattern: boolean;
	strokePattern: boolean;
	fillGradient: PdfGradientFill | undefined;
	fillPatternFill: PdfPatternFill | undefined;
	/** Set with `fillPattern` for a mesh shading, which is painted as a picture. */
	fillMesh: PdfMeshFill | undefined;
	clip: ClipBox | undefined;
}

const hex = (value: number) =>
	Math.round(Math.min(1, Math.max(0, value)) * 255)
		.toString(16)
		.padStart(2, '0');
function colorOf(values: number[]): string {
	if (values.length === 1) return `#${hex(values[0]!).repeat(3)}`;
	if (values.length === 3) return `#${hex(values[0]!)}${hex(values[1]!)}${hex(values[2]!)}`;
	if (values.length === 4) {
		const k = 1 - values[3]!;
		return `#${hex((1 - values[0]!) * k)}${hex((1 - values[1]!) * k)}${hex((1 - values[2]!) * k)}`;
	}
	return '#000000';
}

const isEmpty = (clip: ClipBox | undefined) => !!clip && !(clip.x1 > clip.x0 && clip.y1 > clip.y0);

const MAX_RULES = 20_000;
const MAX_PATHS = 2_000;
/** The text spans one page lists (a very dense page holds some tens of thousands). */
const MAX_SPANS = 500_000;
/** The pictures one page lists (each draw of an image is one). */
const MAX_IMAGES = 20_000;
const MAX_FORM_DEPTH = 12;
/**
 * The form XObject runs one page may make in all. Depth and cycle checks alone still let a few
 * forms that each draw the next many times multiply (n forms of m draws run m^n times).
 */
const MAX_FORM_RUNS = 20_000;
/** The most decoded form content one page keeps for reuse. */
const MAX_FORM_CACHE_BYTES = 16 * 1024 * 1024;
/** The content tokens one page may read in all, its forms included. */
const MAX_PAGE_TOKENS = 5_000_000;
/**
 * The content bytes one page may scan in all, its forms included. Whitespace and comments cost
 * bytes but no tokens, so the token limit alone does not bound a form padded with them.
 */
const MAX_PAGE_SCAN_BYTES = 128 * 1024 * 1024;

export interface ContentResult {
	spans: PdfTextSpan[];
	images: PdfPageImage[];
	rules: PdfPageRule[];
	/** Painted paths that are not straight rules or rectangles (curves, diagonals, polygons). */
	paths: PdfPagePath[];
	notes: Set<string>;
	/** The marked-content id each span or picture was drawn under. */
	marks: Map<PdfTextSpan | PdfPageImage, number>;
	/** Drawings not returned as paths, by reason (shadings, patterns, clips, size, count). */
	drawings: Map<'shading' | 'pattern' | 'clip' | 'size' | 'count', number>;
}

export class ContentReader {
	readonly #fonts = new Map<PdfValue, PdfFont>();
	readonly #marked: MarkedEntry[] = [];
	#formRuns = 0;
	/** Rules and paths listed so far, so a drawing can stack them as they were painted. */
	#painted = 0;
	/** Decoded form content, so a form drawn many times is inflated once. */
	readonly #formData = new Map<PdfStream, Uint8Array>();
	#formDataBytes = 0;
	#tokens = 0;
	#scanned = 0;
	/** The picture work this page may still ask for (see `PAGE_IMAGE_WORK`). */
	readonly #imageBudget = { left: PAGE_IMAGE_WORK };
	/** Image XObjects already decoded on this page, so one drawn many times is decoded once. */
	readonly #images = new Map<PdfStream, PdfPageImage>();
	readonly result: ContentResult = {
		spans: [],
		images: [],
		rules: [],
		paths: [],
		notes: new Set(),
		marks: new Map(),
		drawings: new Map(),
	};
	/**
	 * Where the last space glyph drawn would end at its own advance, in reading space, and where its
	 * span keeps how wide it was drawn.
	 */
	#spaceEnd:
		| { x: number; y: number; em: number; gaps: Map<number, number>; index: number }
		| undefined;

	/** Measures the gap between the last space glyph and the glyph drawn at `x`, `y`. */
	#wordGap(x: number, y: number): void {
		const space = this.#spaceEnd;
		this.#spaceEnd = undefined;
		if (!space || Math.abs(y - space.y) > space.em * 0.05) return;
		const gap = x - space.x;
		// The space's own record keeps any gap on its baseline that does not overlap it.
		if (gap >= -space.em * 0.15) space.gaps.set(space.index, gap);
	}

	#leftOut(reason: 'shading' | 'pattern' | 'clip' | 'size' | 'count'): void {
		this.result.drawings.set(reason, (this.result.drawings.get(reason) ?? 0) + 1);
	}

	constructor(
		readonly document: PdfDocument,
		/** User space to reading space (crop box and page rotation). */
		readonly page: Matrix,
		readonly withImages: boolean,
		/** The page's size in reading space, which bounds what a shading without a clip paints. */
		readonly size?: { width: number; height: number },
	) {}

	async #font(resources: PdfDict, name: string): Promise<PdfFont | undefined> {
		const fonts = await this.document.dict(resources.get('Font'));
		const ref = fonts?.get(name);
		if (ref === undefined) return undefined;
		const cached = this.#fonts.get(ref);
		if (cached) return cached;
		const dict = await this.document.dict(ref);
		if (!dict) return undefined;
		const font = await PdfFont.load(this.document, dict);
		if (font.vertical) this.result.notes.add('Vertical text is read as horizontal text.');
		this.#fonts.set(ref, font);
		return font;
	}

	async run(
		data: Uint8Array,
		resources: PdfDict,
		ctm: Matrix,
		depth = 0,
		forms = new Set<PdfStream>(),
		/** The graphics state a form XObject inherits from the content that draws it. */
		parent?: State,
	): Promise<void> {
		this.#scanned += data.length;
		this.document.work.bytesLeft -= data.length;
		if (this.#scanned > MAX_PAGE_SCAN_BYTES || this.document.work.bytesLeft < 0) {
			this.result.notes.add(
				this.#scanned > MAX_PAGE_SCAN_BYTES
					? 'The page content is too long; the rest was not read.'
					: 'The document is too large to read in full; the rest was not read.',
			);
			return;
		}
		const lexer = new PdfLexer(data);
		const stack: State[] = [];
		let state: State = parent
			? { ...parent, ctm }
			: {
					ctm,
					fill: '#000000',
					stroke: '#000000',
					fillComponents: 1,
					strokeComponents: 1,
					lineWidth: 1,
					charSpacing: 0,
					wordSpacing: 0,
					scale: 1,
					leading: 0,
					font: undefined,
					fontSize: 0,
					render: 0,
					rise: 0,
					fillAlpha: 1,
					strokeAlpha: 1,
					lineCap: 0,
					lineJoin: 0,
					miterLimit: 10,
					dash: [],
					dashPhase: 0,
					fillPattern: false,
					strokePattern: false,
					fillGradient: undefined,
					fillPatternFill: undefined,
					fillMesh: undefined,
					clip: undefined,
				};
		let tm: Matrix = [1, 0, 0, 1, 0, 0];
		let tlm: Matrix = [1, 0, 0, 1, 0, 0];
		const path = new PathBuilder();
		let clipping: 'W' | 'W*' | undefined;
		const markBase = this.#marked.length;
		const operands: PdfValue[] = [];
		const num = (index: number) => {
			const value = operands[index];
			return isNumber(value) ? value : 0;
		};
		const show = (string: PdfString | PdfValue[]) => {
			const font = state.font;
			if (!font) return;
			const items = string instanceof PdfString ? [string] : string;
			const size = state.fontSize;
			const th = state.scale;
			const visible = state.render !== 3 && state.render !== 7;
			let span:
				| { text: string; start: Matrix; advance: number; gaps?: Map<number, number> }
				| undefined;
			const flush = () => {
				if (span && span.text)
					this.#emit(span.text, span.start, span.advance, state, size, span.gaps);
				span = undefined;
			};
			for (const item of items) {
				if (isNumber(item)) {
					const shift = (-item / 1000) * size * th;
					if (Math.abs(item) > 200) flush();
					else if (span) span.advance += shift;
					tm = multiply([1, 0, 0, 1, shift, 0], tm);
					continue;
				}
				if (!(item instanceof PdfString)) continue;
				for (const glyph of font.glyphs(item.bytes)) {
					span ??= { text: '', start: tm, advance: 0 };
					const advance =
						(glyph.width * size +
							state.charSpacing +
							(glyph.bytes === 1 && glyph.code === 32 ? state.wordSpacing : 0)) *
						th;
					if (visible && (glyph.text === ' ' || this.#spaceEnd)) {
						const toPage = multiply(tm, multiply(state.ctm, this.page));
						if (glyph.text === ' ') {
							// The space at its own width: word spacing and TJ shifts are what move the next glyph.
							const [x, y] = apply(toPage, (glyph.width * size + state.charSpacing) * th, 0);
							const em = Math.hypot(toPage[0], toPage[1]) * size * th;
							this.#spaceEnd =
								Math.abs(toPage[1]) < 1e-6 * em && toPage[0] > 0
									? { x, y, em, gaps: (span.gaps ??= new Map()), index: span.text.length }
									: undefined;
						} else {
							const [x, y] = apply(toPage, 0, 0);
							this.#wordGap(x, y);
						}
					}
					span.text += glyph.text;
					span.advance += advance;
					tm = multiply([1, 0, 0, 1, advance, 0], tm);
				}
			}
			flush();
		};
		const paint = async (stroked: boolean, filled: boolean, evenOdd = false) => {
			// A clip set by `W` applies after the path that sets it is painted.
			const clip = clipping ? path.bounds(this.page, state.ctm, clipping === 'W*') : undefined;
			if (filled && state.fillMesh) {
				const segments = path.segments();
				if (segments.length > MAX_SEGMENTS) this.#leftOut('size');
				else
					await this.#paintMesh(state.fillMesh.shading, state.fillMesh.matrix, state, {
						segments,
						matrix: multiply(state.ctm, this.page),
						evenOdd,
					});
				filled = false;
			}
			const painted =
				stroked || filled ? path.paint(this.page, state, stroked, filled, evenOdd) : undefined;
			path.clear();
			if (clipping) {
				clipping = undefined;
				state.clip = intersectClips(state.clip, clip);
			}
			if (!painted) return;
			if ('rules' in painted) this.#addRules(painted.rules);
			else if ('path' in painted) this.#addPath(painted.path);
			else if ('unsupported' in painted) this.#leftOut(painted.unsupported);
			else {
				const { cutPainted } = await import('./artwork');
				const cut = cutPainted(painted.cut, this.document.work.clip);
				this.#addRules(cut.rules);
				cut.paths.forEach((left) => this.#addPath(left));
				cut.leftOut.forEach((reason) => this.#leftOut(reason));
			}
		};
		for (;;) {
			if (++this.#tokens > MAX_PAGE_TOKENS || --this.document.work.tokensLeft < 0) {
				this.result.notes.add(
					this.#tokens > MAX_PAGE_TOKENS
						? 'The page content is too long; the rest was not read.'
						: 'The document is too large to read in full; the rest was not read.',
				);
				break;
			}
			const token = lexer.object();
			if (token === EOF) break;
			if (!(token instanceof PdfKeyword)) {
				operands.push(token);
				continue;
			}
			const op = token.word;
			switch (op) {
				case 'q':
					if (stack.length < 64) stack.push({ ...state });
					break;
				case 'Q':
					state = stack.pop() ?? state;
					break;
				case 'cm':
					state.ctm = multiply([num(0), num(1), num(2), num(3), num(4), num(5)], state.ctm);
					break;
				case 'w':
					state.lineWidth = num(0);
					break;
				case 'J':
					state.lineCap = num(0);
					break;
				case 'j':
					state.lineJoin = num(0);
					break;
				case 'M':
					state.miterLimit = num(0);
					break;
				case 'd': {
					const array = operands[0];
					state.dash = Array.isArray(array)
						? array.filter(isNumber).filter((value) => value >= 0)
						: [];
					if (state.dash.every((value) => value === 0)) state.dash = [];
					state.dashPhase = num(1);
					break;
				}
				case 'gs': {
					const name = operands[0];
					if (name instanceof PdfName) await this.#extGState(resources, name.name, state);
					break;
				}
				case 'g':
				case 'rg':
				case 'k':
					state.fill = colorOf(operands.filter(isNumber));
					state.fillPattern = false;
					state.fillGradient = undefined;
					state.fillPatternFill = undefined;
					state.fillMesh = undefined;
					break;
				case 'G':
				case 'RG':
				case 'K':
					state.stroke = colorOf(operands.filter(isNumber));
					state.strokePattern = false;
					break;
				case 'cs':
				case 'CS': {
					const name = operands[0];
					const components = isName(name)
						? name.name === 'DeviceRGB'
							? 3
							: name.name === 'DeviceCMYK'
								? 4
								: 1
						: 1;
					if (op === 'cs') state.fillComponents = components;
					else state.strokeComponents = components;
					break;
				}
				case 'sc':
				case 'scn':
				case 'SC':
				case 'SCN': {
					const values = operands.filter(isNumber);
					const lastOperand = operands[operands.length - 1];
					const pattern = isName(lastOperand);
					if (values.length === 1 || values.length === 3 || values.length === 4) {
						if (op.startsWith('s')) state.fill = colorOf(values);
						else state.stroke = colorOf(values);
					}
					if (op.startsWith('s')) {
						state.fillGradient = undefined;
						state.fillPatternFill = undefined;
						state.fillMesh = undefined;
						if (pattern) {
							const { readPdfPattern } = await import('./artwork');
							const resolved = await readPdfPattern(
								this.document,
								resources,
								lastOperand.name,
								ctm,
								this.page,
								state.fill,
							);
							state.fillMesh = resolved?.mesh;
							if (resolved?.gradient) {
								state.fillGradient = resolved.gradient;
								state.fillPattern = false;
							} else if (resolved?.patternFill) {
								state.fillPatternFill = resolved.patternFill;
								state.fillPattern = false;
							} else state.fillPattern = true;
						} else state.fillPattern = false;
					} else state.strokePattern = pattern;
					break;
				}
				case 'BT':
					tm = [1, 0, 0, 1, 0, 0];
					tlm = tm;
					break;
				case 'Tc':
					state.charSpacing = num(0);
					break;
				case 'Tw':
					state.wordSpacing = num(0);
					break;
				case 'Tz':
					state.scale = num(0) / 100;
					break;
				case 'TL':
					state.leading = num(0);
					break;
				case 'Tr':
					state.render = num(0);
					break;
				case 'Ts':
					state.rise = num(0);
					break;
				case 'Tf': {
					const name = operands[0];
					state.fontSize = num(1);
					state.font = name instanceof PdfName ? await this.#font(resources, name.name) : undefined;
					break;
				}
				case 'Td':
				case 'TD':
					if (op === 'TD') state.leading = -num(1);
					tlm = multiply([1, 0, 0, 1, num(0), num(1)], tlm);
					tm = tlm;
					break;
				case 'Tm':
					tlm = [num(0), num(1), num(2), num(3), num(4), num(5)];
					tm = tlm;
					break;
				case 'T*':
					tlm = multiply([1, 0, 0, 1, 0, -state.leading], tlm);
					tm = tlm;
					break;
				case 'Tj':
				case 'TJ':
					if (operands[0] instanceof PdfString || Array.isArray(operands[0]))
						show(operands[0] as PdfString | PdfValue[]);
					break;
				case "'":
				case '"': {
					if (op === '"') {
						state.wordSpacing = num(0);
						state.charSpacing = num(1);
					}
					tlm = multiply([1, 0, 0, 1, 0, -state.leading], tlm);
					tm = tlm;
					const string = operands[operands.length - 1];
					if (string instanceof PdfString) show(string);
					break;
				}
				case 'm':
					path.moveTo(num(0), num(1));
					break;
				case 'l':
					path.lineTo(num(0), num(1));
					break;
				case 're':
					path.rect(num(0), num(1), num(2), num(3));
					break;
				case 'c':
					path.curveTo(num(0), num(1), num(2), num(3), num(4), num(5));
					break;
				case 'v': {
					const [x, y] = path.current ?? [num(0), num(1)];
					path.curveTo(x, y, num(0), num(1), num(2), num(3));
					break;
				}
				case 'y':
					path.curveTo(num(0), num(1), num(2), num(3), num(2), num(3));
					break;
				case 'h':
					path.close();
					break;
				case 'S':
					await paint(true, false);
					break;
				case 's':
					path.close();
					await paint(true, false);
					break;
				case 'f':
				case 'F':
				case 'f*':
					await paint(false, true, op === 'f*');
					break;
				case 'B':
				case 'B*':
					await paint(true, true, op === 'B*');
					break;
				case 'b':
				case 'b*':
					path.close();
					await paint(true, true, op === 'b*');
					break;
				case 'n':
					await paint(false, false);
					break;
				case 'W':
				case 'W*':
					clipping = op;
					break;
				case 'sh': {
					// An empty clip lets nothing through, so nothing is left out either.
					if (isEmpty(state.clip)) break;
					const name = operands[0];
					const shadings =
						name instanceof PdfName
							? await this.document.dict(resources.get('Shading'))
							: undefined;
					const { clipPath, readPdfShading } = await import('./artwork');
					const gradient =
						name instanceof PdfName && shadings
							? await readPdfShading(this.document, shadings.get(name.name), state.ctm, this.page)
							: undefined;
					if (gradient && state.clip) {
						if (state.clip.rect) {
							const { x0, y0, x1, y1 } = state.clip;
							this.#addRules([
								{
									x0,
									y0,
									x1,
									y1,
									kind: 'rect',
									stroked: false,
									filled: true,
									color: gradient.stops[0]!.color,
									lineWidth: 0,
									...(state.fillAlpha < 1 ? { alpha: state.fillAlpha } : {}),
									gradient,
								},
							]);
							break;
						}
						const region = clipPath(
							state.clip,
							{
								...state,
								fill: gradient.stops[0]!.color,
								fillGradient: gradient,
								fillPatternFill: undefined,
							},
							this.document.work.clip,
						);
						if (region) this.#addPath(region);
						else this.#leftOut('clip');
					} else if (name instanceof PdfName)
						await this.#paintMesh(shadings?.get(name.name), multiply(state.ctm, this.page), state);
					break;
				}
				case 'BMC':
				case 'BDC':
					if (this.#marked.length < 256)
						this.#marked.push(await markedEntry(this.document, resources, operands));
					break;
				case 'EMC':
					if (this.#marked.length > markBase) this.#marked.pop();
					break;
				case 'Do': {
					const name = operands[0];
					if (name instanceof PdfName)
						await this.#xobject(resources, name.name, state, depth, forms);
					break;
				}
				case 'BI': {
					const box = unitBox(state.ctm, this.page);
					const image = await inlineImage(this.document, lexer, resources, box, {
						decode: this.withImages && box.width > 4 && box.height > 4,
						fill: state.fill,
						budget: this.#imageBudget,
					});
					if (image) await this.#showImage(image, state);
					break;
				}
			}
			operands.length = 0;
		}
		this.#marked.length = Math.min(this.#marked.length, markBase);
	}

	/** Opacity and dashes from a graphics state parameter dictionary (`gs`). */
	async #extGState(resources: PdfDict, name: string, state: State): Promise<void> {
		const states = await this.document.dict(resources.get('ExtGState'));
		const dict = await this.document.dict(states?.get(name));
		if (!dict) return;
		const fill = await this.document.resolve(dict.get('ca'));
		const stroke = await this.document.resolve(dict.get('CA'));
		const width = await this.document.resolve(dict.get('LW'));
		if (isNumber(fill)) state.fillAlpha = Math.min(1, Math.max(0, fill));
		if (isNumber(stroke)) state.strokeAlpha = Math.min(1, Math.max(0, stroke));
		if (isNumber(width)) state.lineWidth = width;
		const cap = await this.document.resolve(dict.get('LC'));
		const join = await this.document.resolve(dict.get('LJ'));
		const miter = await this.document.resolve(dict.get('ML'));
		if (isNumber(cap)) state.lineCap = cap;
		if (isNumber(join)) state.lineJoin = join;
		if (isNumber(miter)) state.miterLimit = miter;
	}

	#addRules(rules: readonly PdfPageRule[]): void {
		for (const rule of rules)
			if (this.result.rules.length < MAX_RULES)
				this.result.rules.push({ ...rule, order: this.#painted++ });
	}

	#addPath(path: PdfPagePath): void {
		if (this.result.paths.length < MAX_PATHS)
			this.result.paths.push({ ...path, order: this.#painted++ });
		else this.#leftOut('count');
	}

	/** Paints a mesh shading, through the clip and the path a mesh pattern fills, as a picture. */
	async #paintMesh(
		shading: PdfValue | undefined,
		matrix: Matrix,
		state: State,
		path?: MeshPaint['path'],
	): Promise<void> {
		if (isEmpty(state.clip)) return;
		const type = await this.document.resolve(
			(await this.document.dict(shading))?.get('ShadingType'),
		);
		if (!isNumber(type) || type < 4 || type > 7) return this.#leftOut('shading');
		if (!this.withImages) return;
		const { meshPicture } = await import('./artwork');
		const picture = await meshPicture(this.document, shading, {
			matrix,
			clip: state.clip,
			...(path && { path }),
			alpha: state.fillAlpha,
			size: this.size,
			budget: this.#imageBudget,
		});
		if (picture === 'shading' || picture === 'clip') this.#leftOut(picture);
		else if (picture !== 'none') this.#addImage(picture);
	}

	/** Adds a picture as the clip leaves it. */
	async #showImage(image: PdfPageImage, state: State): Promise<void> {
		const { clip } = state;
		if (!clip) return this.#addImage(image);
		const { x, y, width, height } = image;
		if (x >= clip.x1 || y >= clip.y1 || x + width <= clip.x0 || y + height <= clip.y0) return;
		const toPage = multiply(state.ctm, this.page);
		const corners = [
			apply(toPage, 0, 0),
			apply(toPage, 1, 0),
			apply(toPage, 1, 1),
			apply(toPage, 0, 1),
		];
		// A picture that was not read keeps its place, for the notice that says so.
		if (image.format === 'unsupported' || insideClip(clip, corners, 0, 1))
			return this.#addImage(image);
		const { clipPicture } = await import('./artwork');
		const shown = await clipPicture(this.document, image, toPage, clip, this.#imageBudget);
		if (!shown)
			this.result.notes.add(
				'A clipping path could not be applied to a picture: the whole picture is shown.',
			);
		if (shown !== 'none') this.#addImage(shown ?? image);
	}

	#addImage(image: PdfPageImage): void {
		if (this.result.images.length >= MAX_IMAGES) {
			this.result.notes.add('The page draws too many pictures; the rest were not read.');
			return;
		}
		const mark = currentMark(this.#marked);
		if (mark.alt) image.alt = mark.alt;
		if (mark.mcid !== undefined) this.result.marks.set(image, mark.mcid);
		this.result.images.push(image);
	}

	#emit(
		text: string,
		start: Matrix,
		advance: number,
		state: State,
		size: number,
		spaceGaps?: Map<number, number>,
	): void {
		if (!text.trim() && !text.includes(' ')) return;
		if (this.result.spans.length >= MAX_SPANS) {
			this.result.notes.add('The page shows too much text; the rest was not read.');
			return;
		}
		const text2page = multiply(start, multiply(state.ctm, this.page));
		const trm = multiply([size * state.scale, 0, 0, size, 0, 0], text2page);
		// The baseline at zero rise; the rise (super- and subscripts) is kept apart.
		const [x, y] = apply(text2page, 0, 0);
		const [ex, ey] = apply(text2page, advance, 0);
		const [rx, ry] = apply(text2page, 0, state.rise);
		const span: PdfTextSpan = {
			text,
			x,
			y,
			width: Math.hypot(ex - x, ey - y),
			fontSize: Math.hypot(trm[2], trm[3]),
			font: state.font!.info,
			color: state.render === 1 ? state.stroke : state.fill,
			angle: Math.atan2(-trm[1], trm[0]) || 0,
			rise: Math.hypot(rx - x, ry - y) * Math.sign(state.rise),
		};
		// Shared with the reader: a gap is measured when the glyph after the space is drawn, later.
		if (spaceGaps) span.spaceGaps = spaceGaps;
		if (state.render === 3 || state.render === 7) span.invisible = true;
		const mark = currentMark(this.#marked);
		if (mark.artifact) span.artifact = true;
		if (mark.mcid !== undefined) this.result.marks.set(span, mark.mcid);
		this.result.spans.push(span);
	}

	async #xobject(
		resources: PdfDict,
		name: string,
		state: State,
		depth: number,
		forms: Set<PdfStream>,
	): Promise<void> {
		const xobjects = await this.document.dict(resources.get('XObject'));
		const stream = await this.document.resolve(xobjects?.get(name));
		if (!(stream instanceof PdfStream)) return;
		const subtype = stream.dict.get('Subtype');
		if (isName(subtype, 'Form')) {
			if (depth >= MAX_FORM_DEPTH || forms.has(stream)) return;
			if (++this.#formRuns > MAX_FORM_RUNS) {
				this.result.notes.add('The page draws too many groups; the rest were not read.');
				return;
			}
			const matrixValue = await this.document.resolve(stream.dict.get('Matrix'));
			const matrix =
				Array.isArray(matrixValue) && matrixValue.length === 6 && matrixValue.every(isNumber)
					? (matrixValue as Matrix)
					: ([1, 0, 0, 1, 0, 0] as Matrix);
			const formResources = (await this.document.dict(stream.dict.get('Resources'))) ?? resources;
			let data = this.#formData.get(stream);
			if (this.#scanned > MAX_PAGE_SCAN_BYTES || this.document.work.bytesLeft < 0) return;
			try {
				if (!data) {
					data = await this.document.streamBytes(stream);
					if (this.#formDataBytes + data.length <= MAX_FORM_CACHE_BYTES) {
						this.#formData.set(stream, data);
						this.#formDataBytes += data.length;
					}
				}
			} catch {
				this.result.notes.add('A drawing group of the page could not be read.');
				return;
			}
			forms.add(stream);
			await this.run(data, formResources, multiply(matrix, state.ctm), depth + 1, forms, state);
			forms.delete(stream);
			return;
		}
		if (!isName(subtype, 'Image') || !this.withImages) return;
		const box = unitBox(state.ctm, this.page);
		// A stencil mask is painted in the current fill, so only other images are reused.
		const mask = (await this.document.resolve(stream.dict.get('ImageMask'))) === true;
		const kept = mask
			? undefined
			: (this.#images.get(stream) ?? this.document.work.images.get(stream));
		// A picture drawn again shares the bytes of its first draw (the Word import writes one media
		// part for it), so only that first draw is charged, in the work below.
		if (kept) return this.#showImage({ ...kept, ...box }, state);
		const image = await xobjectImage(this.document, stream, box, {
			fill: state.fill,
			budget: this.#imageBudget,
		});
		if (!mask) {
			// Distinct kept pictures are bounded by the document, whatever the number of draws.
			this.document.work.keptBytesLeft -= image.data?.length ?? 0;
			if (this.document.work.keptBytesLeft < 0)
				return this.#addImage({
					...box,
					pixelWidth: image.pixelWidth,
					pixelHeight: image.pixelHeight,
					format: 'unsupported',
					reason: 'the document holds more picture data than can be read',
				});
			this.#images.set(stream, { ...image });
			this.document.work.keepImage(stream, { ...image });
		}
		await this.#showImage(image, state);
	}
}
