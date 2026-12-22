import { TextSegment, TextStyle, XmlObject } from '../../types';
import { attachParagraphSource, lineBreakFields } from './notes-paragraph-edits';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeTextRunStyleExtraction';
import { EQUATION_TAGS, equationSegment } from './paragraph-equation';
import { paragraphContentEntries } from './paragraph-sibling-order';
import { at } from '../../../../geometry/indexed';

const REWRITE_CONTENT_TAGS: ReadonlySet<string> = new Set(['a:r', 'a:fld', 'a:br']);
const STRUCTURE_CONTENT_TAGS: ReadonlySet<string> = new Set([
	...REWRITE_CONTENT_TAGS,
	...EQUATION_TAGS,
]);

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/**
	 * @param keepStructure Speaker notes: keep each run, field, line break and paragraph as its
	 *   own segment instead of joining equal ones and spelling every break as text, and read
	 *   equations, which the save path would otherwise leave out of an edited paragraph.
	 */
	protected extractTextSegmentsFromTxBodyForRewrite(
		txBody: XmlObject | undefined,
		baseStyle: TextStyle | undefined,
		relationshipMap?: Map<string, string>,
		keepStructure = false,
	): TextSegment[] {
		if (!txBody) {
			return [];
		}

		const paragraphs = this.ensureArray(txBody['a:p']) as XmlObject[];
		if (paragraphs.length === 0) {
			return [];
		}

		const segments: TextSegment[] = [];

		paragraphs.forEach((paragraph, paragraphIndex) => {
			if (!paragraph) {
				if (keepStructure && paragraphIndex < paragraphs.length - 1) {
					segments.push({ text: '\n', style: {}, isParagraphBreak: true });
				}
				return;
			}
			const paragraphStart = segments.length;

			const paragraphProps = paragraph['a:pPr'] as XmlObject | undefined;
			const alignMap: Record<string, NonNullable<TextStyle['align']>> = {
				l: 'left',
				ctr: 'center',
				r: 'right',
				just: 'justify',
				justify: 'justify',
			};
			const alignToken = String(paragraphProps?.['@_algn'] || '')
				.trim()
				.toLowerCase();
			const paragraphRtl = this.parseOptionalBooleanAttr(paragraphProps?.['@_rtl']);
			// `constructor` / `__proto__` from the file are not alignments.
			const paragraphAlign =
				(Object.hasOwn(alignMap, alignToken) ? alignMap[alignToken] : undefined) ||
				baseStyle?.align ||
				(paragraphRtl ? 'right' : 'left');

			const paragraphDefaultStyle = {
				...baseStyle,
				...(paragraphRtl !== undefined ? { rtl: paragraphRtl } : {}),
				...this.extractTextRunStyle(
					paragraphProps?.['a:defRPr'] as XmlObject | undefined,
					paragraphAlign,
					relationshipMap,
				),
			} as TextStyle;

			// Same authored-versus-resolved split the main paragraph parser
			// records: this rewrite path feeds `createRunPropertiesFromTextStyle`
			// too, so without it every run it produced came back with the whole
			// inherited cascade baked into its `a:rPr`.
			const withAuthoredSplit = (authored: TextStyle): TextStyle =>
				({
					...paragraphDefaultStyle,
					...authored,
					authoredRunStyle: authored,
					inheritedRunStyle: paragraphDefaultStyle,
				}) as TextStyle;

			const appendRunSegment = (value: unknown, runProperties: XmlObject | undefined): void => {
				if (value === undefined || value === null) {
					return;
				}
				const runText = typeof value === 'string' ? value : String(value);
				if (runText.length === 0) {
					return;
				}
				const runStyle = withAuthoredSplit(
					this.extractTextRunStyle(runProperties, paragraphAlign, relationshipMap),
				);
				segments.push({
					text: runText,
					style: runStyle,
				});
			};

			const appendField = (field: XmlObject | undefined): void => {
				if (!field) {
					return;
				}
				const fieldText = field['a:t'];
				const fieldRunProps = field['a:rPr'] as XmlObject | undefined;
				const value =
					fieldText === undefined || fieldText === null
						? undefined
						: typeof fieldText === 'string'
							? fieldText
							: String(fieldText);
				if (value === undefined || value.length === 0) {
					return;
				}
				const runStyle = withAuthoredSplit(
					this.extractTextRunStyle(fieldRunProps, paragraphAlign, relationshipMap),
				);
				const fieldType = String(field['@_type'] || '').trim() || undefined;
				const fieldGuid = String(field['@_id'] || '').trim() || undefined;
				segments.push({
					text: value,
					style: runStyle,
					fieldType,
					fieldGuid,
					...(fieldGuid === undefined && field['@_uuid']
						? { fieldGuid: String(field['@_uuid']), fieldGuidAttr: 'uuid' as const }
						: {}),
					...(keepStructure && field['a:pPr'] && typeof field['a:pPr'] === 'object'
						? { fieldParagraphPropertiesXml: field['a:pPr'] as XmlObject }
						: {}),
				});
			};

			// Replay runs, fields and breaks in authored order: grouping them by tag
			// moved every soft break to the end of its paragraph.
			const contentTags = keepStructure ? STRUCTURE_CONTENT_TAGS : REWRITE_CONTENT_TAGS;
			for (const [tag, item] of paragraphContentEntries(paragraph, contentTags).entries) {
				if (!REWRITE_CONTENT_TAGS.has(tag)) {
					const equation = equationSegment(tag, item);
					if (equation) {
						segments.push(equation);
					}
				} else if (tag === 'a:br') {
					segments.push({
						text: '\n',
						style: this.cloneTextStyleValue(paragraphDefaultStyle),
						...(keepStructure ? lineBreakFields(item) : {}),
					});
				} else if (tag === 'a:fld') {
					appendField(item as XmlObject | undefined);
				} else {
					const run = item as XmlObject | undefined;
					if (run) {
						appendRunSegment(run['a:t'], run['a:rPr'] as XmlObject | undefined);
					}
				}
			}

			if (paragraph['a:t'] !== undefined) {
				appendRunSegment(paragraph['a:t'], paragraph['a:rPr'] as XmlObject | undefined);
			}

			if (paragraphIndex < paragraphs.length - 1) {
				segments.push({
					text: '\n',
					style: this.cloneTextStyleValue(paragraphDefaultStyle),
					...(keepStructure ? { isParagraphBreak: true } : {}),
				});
			}
			if (keepStructure) {
				attachParagraphSource(paragraph, segments, paragraphStart);
			}
		});

		if (keepStructure) {
			return segments;
		}
		return this.compactTextSegments(segments, baseStyle);
	}

	protected remapEditedTextToExistingStyles(
		existingSegments: TextSegment[],
		nextText: string,
		fallbackStyle: TextStyle | undefined,
	): TextSegment[] {
		const normalizedNextText = this.normalizeTextLineBreaks(nextText);
		const existingChars: Array<{ char: string; style: TextStyle }> = [];

		existingSegments.forEach((segment) => {
			const segmentText = this.normalizeTextLineBreaks(String(segment.text || ''));
			const segmentStyle = {
				...fallbackStyle,
				...segment.style,
			} as TextStyle;
			for (const char of Array.from(segmentText)) {
				existingChars.push({
					char,
					style: this.cloneTextStyleValue(segmentStyle),
				});
			}
		});

		const nextChars = Array.from(normalizedNextText);
		if (nextChars.length === 0) {
			return [
				{
					text: '',
					style: this.cloneTextStyleValue(existingChars[0]?.style || fallbackStyle),
				},
			];
		}

		if (existingChars.length === 0) {
			return [
				{
					text: normalizedNextText,
					style: this.cloneTextStyleValue(fallbackStyle),
				},
			];
		}

		const existingTextChars = existingChars.map((entry) => entry.char);
		let prefixLength = 0;
		while (
			prefixLength < existingTextChars.length &&
			prefixLength < nextChars.length &&
			existingTextChars[prefixLength] === nextChars[prefixLength]
		) {
			prefixLength += 1;
		}

		let existingSuffixIndex = existingTextChars.length - 1;
		let nextSuffixIndex = nextChars.length - 1;
		while (
			existingSuffixIndex >= prefixLength &&
			nextSuffixIndex >= prefixLength &&
			existingTextChars[existingSuffixIndex] === nextChars[nextSuffixIndex]
		) {
			existingSuffixIndex -= 1;
			nextSuffixIndex -= 1;
		}

		const remappedChars: Array<{ char: string; style: TextStyle }> = [];
		for (let index = 0; index < prefixLength; index++) {
			remappedChars.push({
				char: at(nextChars, index),
				style: this.cloneTextStyleValue(existingChars[index]?.style),
			});
		}

		const insertedStyle = this.cloneTextStyleValue(
			(prefixLength > 0 ? existingChars[prefixLength - 1]?.style : undefined) ||
				(existingSuffixIndex + 1 < existingChars.length
					? existingChars[existingSuffixIndex + 1]?.style
					: undefined) ||
				existingChars[0]?.style ||
				fallbackStyle,
		);
		for (let index = prefixLength; index <= nextSuffixIndex && index < nextChars.length; index++) {
			remappedChars.push({
				char: at(nextChars, index),
				style: this.cloneTextStyleValue(insertedStyle),
			});
		}

		const existingSuffixStart = existingSuffixIndex + 1;
		const nextSuffixStart = nextSuffixIndex + 1;
		for (let index = 0; index < nextChars.length - nextSuffixStart; index++) {
			remappedChars.push({
				char: at(nextChars, nextSuffixStart + index),
				style: this.cloneTextStyleValue(
					existingChars[existingSuffixStart + index]?.style || insertedStyle,
				),
			});
		}

		const remappedSegments = remappedChars.map((entry) => ({
			text: entry.char,
			style: entry.style,
		}));
		return this.compactTextSegments(remappedSegments, fallbackStyle);
	}
}
