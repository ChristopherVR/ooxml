import type { PptxCoreProperties } from '../../../index';
import { insertSlides, type InsertSlideOptions } from '../model/insert-slides';
import type { DataOwner } from '../runtime/attached-data';
import { ClientObject } from '../runtime/client-object';
import { queueCall } from '../runtime/calls';
import type { ObjectMembers, PropertyMember } from '../runtime/object-types';
import type { DeckTransaction } from '../runtime/deck-transaction';
import { textValue } from '../runtime/values';
import { CustomXmlPartCollection, TagCollection } from './attached';
import { SlideCollection, SlideMasterCollection } from './slides';

const documentProperty = (
	key: 'title' | 'subject' | 'creator' | 'keywords' | 'description' | 'category',
): PropertyMember<DeckTransaction> => ({
	get: async (transaction) => (await transaction.deck()).coreProperties?.[key] ?? '',
	set: async (transaction, value) => {
		const deck = await transaction.deck();
		const properties: PptxCoreProperties = { ...deck.coreProperties, [key]: textValue(value) };
		deck.coreProperties = properties;
	},
});

export class DocumentProperties extends ClientObject {
	declare author: string;
	declare category: string;
	declare comments: string;
	declare keywords: string;
	declare subject: string;
	declare title: string;

	static readonly members: ObjectMembers<DeckTransaction> = {
		properties: {
			author: documentProperty('creator'),
			category: documentProperty('category'),
			comments: documentProperty('description'),
			keywords: documentProperty('keywords'),
			subject: documentProperty('subject'),
			title: documentProperty('title'),
		},
	};
}

const OWNER: DataOwner = { kind: 'presentation', key: '' };

export class Presentation extends ClientObject {
	declare readonly title: string;
	declare readonly slides: SlideCollection;
	declare readonly slideMasters: SlideMasterCollection;
	declare readonly tags: TagCollection;
	declare readonly customXmlParts: CustomXmlPartCollection;
	declare readonly properties: DocumentProperties;

	static readonly members: ObjectMembers<DeckTransaction> = {
		properties: { title: { get: documentProperty('title').get } },
		navigation: {
			slides: { type: () => SlideCollection, get: (transaction) => transaction },
			slideMasters: { type: () => SlideMasterCollection, get: (transaction) => transaction },
			tags: { type: () => TagCollection, get: () => OWNER },
			customXmlParts: { type: () => CustomXmlPartCollection, get: () => ({ owner: OWNER }) },
			properties: { type: () => DocumentProperties, get: (transaction) => transaction },
		},
	};

	/** Copies slides of another presentation into this one, fitted to its slide size. */
	insertSlidesFromBase64(base64File: string, options?: InsertSlideOptions): void {
		queueCall<DeckTransaction>(
			this,
			'insertSlidesFromBase64',
			[base64File, options],
			(transaction, args) => insertSlides(transaction, args[0], args[1]),
			{ keepsDeck: true, takesFile: true },
		);
	}
}
