import { PptxComment, PptxCommentAuthor, XmlObject } from '../../types';
import { nestLegacyCommentReplies } from '../../utils/legacy-comment-threading';
import {
	MODERN_AUTHOR_RELATIONSHIP,
	MODERN_COMMENT_RELATIONSHIP,
	parseModernAuthors,
	parseModernCommentPart,
} from '../../utils/modern-comment-xml';
import { xmlChild } from '../../utils/xml-access';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeThemeSwitching';
import { at } from '../../../../geometry/indexed';

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/**
	 * Parse modern threaded comments (PowerPoint 2019+ / Office 365).
	 * Modern comments use `p188:cmLst`/`p15:cmLst` roots within
	 * `ppt/comments/modernComment*.xml` or `ppt/comments-extended/...`.
	 * Each `p188:cm` / `p15:cm` node carries `@_id`, `@_authorId`,
	 * `@_created`, `@_status`, text body in `p188:txBody`/`p15:txBody`,
	 * and thread-parent via `@_parentCmId`.
	 */
	protected async extractModernSlideComments(slidePath: string): Promise<PptxComment[]> {
		try {
			const relsPath = `${slidePath.replace('slides/', 'slides/_rels/')}.rels`;
			const relsData = await this.readPartXml(relsPath);
			if (!relsData) {
				return [];
			}
			const rels = this.ensureArray(
				xmlChild(relsData, 'Relationships')?.Relationship,
			) as XmlObject[];

			const modernCommentRels = rels.filter(
				(rel) => String(rel?.['@_Type'] || '') === MODERN_COMMENT_RELATIONSHIP,
			);
			if (modernCommentRels.length === 0) {
				return [];
			}

			const modernComments: PptxComment[] = [];
			for (const rel of modernCommentRels) {
				const target = String(rel?.['@_Target'] || '').trim();
				if (!target) {
					continue;
				}
				const filePath = this.resolvePath(slidePath, target);
				const xml = await this.readOptionalPartText(filePath, slidePath);
				if (!xml) {
					continue;
				}

				const parsed = parseModernCommentPart(
					this.parser.parse(xml) as XmlObject,
					{
						path: filePath,
						relationshipId: String(rel?.['@_Id'] || '').trim(),
					},
					(id) => this.modernCommentAuthors.get(id)?.name,
					PptxHandlerRuntime.EMU_PER_PX,
				);
				modernComments.push(...parsed.comments);
				this.modernCommentParts.set(slidePath, parsed.part);
			}
			return modernComments;
		} catch (e) {
			console.warn('Failed to parse modern comments:', e);
		}
		return [];
	}

	protected async loadModernCommentAuthors(): Promise<void> {
		const relsData = await this.readPartXml('ppt/_rels/presentation.xml.rels');
		if (!relsData) {
			return;
		}
		const relationships = this.ensureArray(
			xmlChild(relsData, 'Relationships')?.Relationship,
		) as XmlObject[];
		const relationship = relationships.find(
			(entry) => String(entry?.['@_Type'] || '') === MODERN_AUTHOR_RELATIONSHIP,
		);
		const target = String(relationship?.['@_Target'] || '').trim();
		if (!target) {
			return;
		}
		const partPath = this.resolvePath('ppt/presentation.xml', target);
		this.modernCommentAuthorsPartPath = partPath;
		this.modernCommentAuthorsRelationshipId = String(relationship?.['@_Id'] || '').trim();
		const xml = await this.readOptionalPartText(partPath);
		if (!xml) {
			return;
		}
		const parsed = parseModernAuthors(this.parser.parse(xml) as XmlObject);
		this.modernCommentAuthors.clear();
		for (const author of parsed.authors) {
			if (author.id) {
				this.modernCommentAuthors.set(author.id, author);
			}
		}
		this.modernCommentAuthorsRootXml = parsed.root;
	}

	protected async resolveSlideCommentTarget(slidePath: string): Promise<string | undefined> {
		const named = [...(this.slideRelsMap.get(slidePath)?.values() ?? [])].filter((target) =>
			String(target || '')
				.toLowerCase()
				.includes('comments/comment'),
		);

		// The type decides: a threaded comment part can have the name of a legacy one, and some
		// decks name their legacy parts in their own way.
		const relsPath = `${slidePath.replace('slides/', 'slides/_rels/')}.rels`;
		const relsXml = await this.readPartText(relsPath);
		if (!relsXml) {
			return named[0];
		}

		try {
			const relsData = await this.readPartXml(relsPath);
			const rels = this.ensureArray(
				xmlChild(relsData, 'Relationships')?.Relationship,
			) as XmlObject[];
			const threaded = new Set(
				rels
					.filter((relation) => relation?.['@_Type'] === MODERN_COMMENT_RELATIONSHIP)
					.map((relation) => String(relation['@_Target'] || '')),
			);
			const legacy = named.find((target) => !threaded.has(target));
			if (legacy) {
				return legacy;
			}
			const commentRelation = rels.find((relation) => {
				const relationType = String(relation?.['@_Type'] || '');
				// The modern (2018/10) threaded-comment relationship type also ends
				// in `/comments`, and `extractModernSlideComments` already owns it.
				// Matching it here parses the same `p188:cmLst` part a second time
				// as a legacy list, which surfaces every threaded comment twice.
				if (relationType === MODERN_COMMENT_RELATIONSHIP) {
					return false;
				}
				return relationType.toLowerCase().endsWith('/comments');
			});
			const target = String(commentRelation?.['@_Target'] || '').trim();
			return target.length > 0 ? target : undefined;
		} catch (error) {
			console.warn('Failed to parse slide relationships for comments:', error);
			return undefined;
		}
	}

	protected extractCommentText(commentNode: XmlObject): string {
		const directText =
			commentNode?.['p:text'] ??
			commentNode?.['text'] ??
			this.xmlLookupService.getChildByLocalName(commentNode, 'text');
		if (typeof directText === 'string') {
			return directText.trim();
		}
		if (directText !== undefined && directText !== null) {
			return String(directText).trim();
		}

		const textBody =
			(commentNode?.['p:txBody'] as XmlObject | undefined) ||
			this.xmlLookupService.getChildByLocalName(commentNode, 'txBody');
		const bodyText = this.extractTextFromTxBody(textBody);
		if (bodyText.length > 0) {
			return bodyText;
		}

		return '';
	}

	protected async extractSlideComments(slidePath: string): Promise<PptxComment[]> {
		const commentTarget = await this.resolveSlideCommentTarget(slidePath);
		if (!commentTarget) {
			return [];
		}

		const commentsPath = this.resolveImagePath(slidePath, commentTarget);
		const commentsXml = await this.readOptionalPartText(commentsPath, slidePath);
		if (!commentsXml) {
			return [];
		}

		try {
			const commentsData = this.parser.parse(commentsXml) as XmlObject;
			const commentsRoot = this.xmlLookupService.getChildByLocalName(commentsData, 'cmLst');
			const commentNodes = this.xmlLookupService.getChildrenArrayByLocalName(commentsRoot, 'cm');

			const flatComments = commentNodes.map((commentNode, index) => {
				const commentId = String(commentNode?.['@_idx'] || commentNode?.['@_id'] || index).trim();
				const authorId = String(commentNode?.['@_authorId'] || '').trim();
				// Without a readable author list, the stand-in name keeps the id for a save.
				if (this.hasRefusedParts && authorId && !this.commentAuthorMap.has(authorId)) {
					this.commentAuthorMap.set(authorId, `Author ${authorId}`);
				}
				const createdAtRaw = String(commentNode?.['@_dt'] || '').trim();
				const position =
					(commentNode?.['p:pos'] as XmlObject | undefined) ||
					this.xmlLookupService.getChildByLocalName(commentNode, 'pos');
				const xValue = Number.parseInt(String(position?.['@_x'] || ''), 10);
				const yValue = Number.parseInt(String(position?.['@_y'] || ''), 10);

				// Check if comment is resolved/done
				const resolvedToken = String(commentNode?.['@_done'] || commentNode?.['@_resolved'] || '')
					.trim()
					.toLowerCase();
				const resolved = resolvedToken === '1' || resolvedToken === 'true' ? true : undefined;

				return {
					id: commentId.length > 0 ? commentId : String(index),
					text: this.extractCommentText(commentNode),
					author:
						authorId.length > 0
							? this.commentAuthorMap.get(authorId) || `Author ${authorId}`
							: undefined,
					createdAt: createdAtRaw.length > 0 ? createdAtRaw : undefined,
					x: Number.isFinite(xValue)
						? Math.round(xValue / PptxHandlerRuntime.EMU_PER_PX)
						: undefined,
					y: Number.isFinite(yValue)
						? Math.round(yValue / PptxHandlerRuntime.EMU_PER_PX)
						: undefined,
					resolved,
					rawXml: commentNode,
				};
			});
			return nestLegacyCommentReplies(flatComments);
		} catch (error) {
			console.warn('Failed to parse slide comments:', error);
			return [];
		}
	}

	protected async loadCommentAuthors(): Promise<void> {
		const commentAuthorsXml = await this.readOptionalPartText('ppt/commentAuthors.xml');
		if (!commentAuthorsXml) {
			return;
		}

		try {
			const commentAuthorsData = this.parser.parse(commentAuthorsXml) as XmlObject;
			const authorRoot = this.xmlLookupService.getChildByLocalName(
				commentAuthorsData,
				'cmAuthorLst',
			);
			this.commentAuthorsRootXml = authorRoot;
			const authors = this.xmlLookupService.getChildrenArrayByLocalName(authorRoot, 'cmAuthor');

			authors.forEach((author, index) => {
				const authorId = String(author?.['@_id'] || index).trim();
				if (authorId.length === 0) {
					return;
				}

				const authorNameRaw = String(
					author?.['@_name'] || author?.['@_initials'] || `Author ${authorId}`,
				).trim();
				const authorName = authorNameRaw.length > 0 ? authorNameRaw : `Author ${authorId}`;
				this.commentAuthorMap.set(authorId, authorName);

				// Preserve full author details for round-trip
				const initialsRaw = String(author?.['@_initials'] || '').trim();
				const lastIdxRaw = Number.parseInt(String(author?.['@_lastIdx'] || '0'), 10);
				const clrIdxRaw = Number.parseInt(String(author?.['@_clrIdx'] || '0'), 10);
				const authorDetail: PptxCommentAuthor = {
					id: authorId,
					name: authorName,
					initials: initialsRaw.length > 0 ? initialsRaw : this.toCommentInitials(authorName),
					lastIdx: Number.isFinite(lastIdxRaw) ? lastIdxRaw : 0,
					clrIdx: Number.isFinite(clrIdxRaw) ? clrIdxRaw : 0,
					rawXml: author,
				};
				this.commentAuthorDetails.set(authorId, authorDetail);
			});
		} catch (error) {
			console.warn('Failed to parse PowerPoint comment authors:', error);
		}
	}

	/** Derive initials from an author name (first letter of up to 2 tokens). */
	private toCommentInitials(authorName: string): string {
		const tokens = authorName
			.split(/\s+/)
			.map((token) => token.trim())
			.filter((token) => token.length > 0);
		if (tokens.length === 0) {
			return 'U';
		}
		return tokens
			.slice(0, 2)
			.map((token) => at(token, 0).toUpperCase())
			.join('');
	}
}
