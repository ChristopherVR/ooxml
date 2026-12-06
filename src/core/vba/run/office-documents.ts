import { VbaHostError } from './host-objects';
import {
	officeCollection,
	officeCollectionClass,
	officeGetters,
	officeIndexedProperty,
	officeItem,
	officeLong,
	officeReadClass,
	officeText,
	type VbaOfficeHost,
} from './office';
import type { VbaWireObject } from './wire';

export interface VbaOfficeNamedItem {
	readonly name: string;
}

export interface VbaOfficeShape extends VbaOfficeNamedItem {
	/** Absent for a PowerPoint shape without a text frame. */
	readonly text?: string;
	readonly id?: number;
}

export interface VbaOfficePage extends VbaOfficeNamedItem {
	readonly shapes: readonly VbaOfficeShape[];
	readonly id?: number;
}

/** Word's current document and print-body text. */
export function wordVbaHost(input: {
	readonly name: () => string;
	readonly text: () => string;
}): VbaOfficeHost {
	return (objects) => {
		officeReadClass(objects, 'Application', ['Name', 'ActiveDocument']);
		officeReadClass(objects, 'Document', ['Name', 'Content']);
		officeReadClass(objects, 'Range', ['Text']);
		const body = objects.add('Range', {
			get: officeGetters({ Text: () => officeText(input.text()) }),
		});
		const document = objects.add('Document', {
			get: officeGetters({ Name: () => officeText(input.name()), Content: () => body }),
		});
		const application = objects.add('Application', {
			get: officeGetters({
				Name: () => officeText('Microsoft Word'),
				ActiveDocument: () => document,
			}),
		});
		return {
			globals: [
				{ name: 'Application', object: application },
				{ name: 'ActiveDocument', object: document },
			],
			documentObject: (_module, cls) => (cls === 'Document' ? document : undefined),
		};
	};
}

type VisualDocument = {
	readonly name: () => string;
	readonly pages: () => readonly VbaOfficePage[];
};

/** PowerPoint's current presentation, slides, shapes and shape text. */
export function powerPointVbaHost(input: VisualDocument): VbaOfficeHost {
	return (objects) => {
		officeReadClass(objects, 'Application', ['Name', 'ActivePresentation']);
		objects.defineClass({
			name: 'Presentation',
			members: [{ name: 'Name', get: true }, officeIndexedProperty('Slides')],
		});
		officeCollectionClass(objects, 'Slides');
		objects.defineClass({
			name: 'Slide',
			members: [
				{ name: 'Name', get: true },
				{ name: 'SlideID', get: true },
				officeIndexedProperty('Shapes'),
			],
		});
		officeCollectionClass(objects, 'Shapes');
		officeReadClass(objects, 'Shape', ['Name', 'Id', 'HasTextFrame', 'TextFrame']);
		officeReadClass(objects, 'TextFrame', ['HasText', 'TextRange']);
		officeReadClass(objects, 'TextRange', ['Text']);
		const shape = (item: VbaOfficeShape): VbaWireObject =>
			objects.add('Shape', {
				get: officeGetters({
					Name: () => officeText(item.name),
					Id: () => officeLong(item.id ?? 0),
					HasTextFrame: () => officeLong(item.text === undefined ? 0 : -1),
					TextFrame: () => {
						const text = item.text;
						if (text === undefined) throw new VbaHostError(438);
						return objects.add('TextFrame', {
							get: officeGetters({
								HasText: () => officeLong(text.length ? -1 : 0),
								TextRange: () =>
									objects.add('TextRange', {
										get: officeGetters({ Text: () => officeText(text) }),
									}),
							}),
						});
					},
				}),
			});
		const slide = (item: VbaOfficePage) =>
			objects.add('Slide', {
				get: officeGetters({
					Name: () => officeText(item.name),
					SlideID: () => officeLong(item.id ?? 0),
					Shapes: ([index]) =>
						index && index.t !== 'missing'
							? officeItem(item.shapes, index, shape)
							: officeCollection(objects, 'Shapes', () => item.shapes, shape),
				}),
			});
		const slides = officeCollection(objects, 'Slides', input.pages, slide);
		const presentation = objects.add('Presentation', {
			get: officeGetters({
				Name: () => officeText(input.name()),
				Slides: ([index]) =>
					index && index.t !== 'missing' ? officeItem(input.pages(), index, slide) : slides,
			}),
		});
		const application = objects.add('Application', {
			get: officeGetters({
				Name: () => officeText('Microsoft PowerPoint'),
				ActivePresentation: () => presentation,
			}),
		});
		return {
			globals: [
				{ name: 'Application', object: application },
				{ name: 'ActivePresentation', object: presentation },
			],
		};
	};
}

/** Visio's current drawing, pages, shapes and visible shape text. */
export function visioVbaHost(
	input: VisualDocument & { readonly activePage: () => number },
): VbaOfficeHost {
	return (objects) => {
		officeReadClass(objects, 'Application', ['Name', 'ActiveDocument', 'ActivePage']);
		objects.defineClass({
			name: 'Document',
			members: [{ name: 'Name', get: true }, officeIndexedProperty('Pages')],
		});
		officeCollectionClass(objects, 'Pages');
		objects.defineClass({
			name: 'Page',
			members: [
				{ name: 'Name', get: true },
				{ name: 'ID', get: true },
				officeIndexedProperty('Shapes'),
			],
		});
		officeCollectionClass(objects, 'Shapes');
		officeReadClass(objects, 'Shape', ['Name', 'ID', 'Text']);
		const shape = (item: VbaOfficeShape) =>
			objects.add('Shape', {
				get: officeGetters({
					Name: () => officeText(item.name),
					ID: () => officeLong(item.id ?? 0),
					Text: () => officeText(item.text ?? ''),
				}),
			});
		const page = (item: VbaOfficePage) =>
			objects.add('Page', {
				get: officeGetters({
					Name: () => officeText(item.name),
					ID: () => officeLong(item.id ?? 0),
					Shapes: ([index]) =>
						index && index.t !== 'missing'
							? officeItem(item.shapes, index, shape)
							: officeCollection(objects, 'Shapes', () => item.shapes, shape),
				}),
			});
		const pages = officeCollection(objects, 'Pages', input.pages, page);
		const document = objects.add('Document', {
			get: officeGetters({
				Name: () => officeText(input.name()),
				Pages: ([index]) =>
					index && index.t !== 'missing' ? officeItem(input.pages(), index, page) : pages,
			}),
		});
		const application = objects.add('Application', {
			get: officeGetters({
				Name: () => officeText('Microsoft Visio'),
				ActiveDocument: () => document,
				ActivePage: () => {
					const item = input.pages()[input.activePage()];
					return item ? page(item) : { t: 'object', id: null };
				},
			}),
		});
		return {
			globals: [
				{ name: 'Application', object: application },
				{ name: 'ActiveDocument', object: document },
			],
			globalObject: application,
			documentObject: (_module, cls) => (cls === 'Document' ? document : undefined),
		};
	};
}
