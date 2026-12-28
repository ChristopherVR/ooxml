/**
 * The links of a diagram's words. A `a:hlinkClick` names a relationship of the part it is written
 * in, so the data part and the drawing cache each need their own for a link, as PowerPoint writes
 * them. The relationship ids of one writer are shared by the two parts.
 *
 * @module runtime/smartart-part-links
 */
import {
	buildRelationshipsXml,
	parseRelationships,
	type RelationshipInput,
} from '../../../../opc/relationships';
import type { TextStyle, XmlObject } from '../../types';
import { isInternalSlideTarget } from '../builders/PptxSlideRelationshipRegistry';
import {
	SLIDE_JUMP_ACTION,
	withRunSlideJumpTarget,
	type SlideTargetAt,
} from './run-slide-jump-targets';

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const LINK_TAGS = ['a:hlinkClick', 'a:hlinkMouseOver'] as const;

/** The run writer of the slide text (`createRunPropertiesFromTextStyle`). */
export type LinkRunWriter = (
	style: TextStyle,
	resolve: (target: string) => string | undefined,
) => XmlObject | undefined;

const slidePartName = (target: string): string => target.slice(target.lastIndexOf('/') + 1);

/**
 * The link relationships of a diagram part, by id, with a slide as slide text names it
 * (`slide2.xml`), so a link read from a diagram is followed like any other.
 */
export function diagramLinkTargets(relsXml: string | undefined): Map<string, string> | undefined {
	const targets = new Map<string, string>();
	for (const { id, type, target } of parseRelationships(relsXml).values()) {
		if (type === `${RELATIONSHIPS}/hyperlink`) targets.set(id, target);
		else if (type === `${RELATIONSHIPS}/slide`) targets.set(id, slidePartName(target));
	}
	return targets.size ? targets : undefined;
}

export class SmartArtPartLinks {
	private readonly added = new Map<string, RelationshipInput>();
	private readonly existing: ReturnType<typeof parseRelationships>;

	constructor(
		private readonly writeRun: LinkRunWriter,
		private readonly slideTargetAt?: SlideTargetAt,
		existingRelsXml?: string,
	) {
		this.existing = parseRelationships(existingRelsXml);
	}

	private readonly relationshipId = (target: string): string => {
		const relationship: RelationshipInput = isInternalSlideTarget(target)
			? {
					type: `${RELATIONSHIPS}/slide`,
					target: `../slides/${slidePartName(target)}`,
					mode: 'Internal',
				}
			: { type: `${RELATIONSHIPS}/hyperlink`, target, mode: 'External' };
		const known = [...this.existing, ...this.added].find(
			([, entry]) => entry.type === relationship.type && entry.target === relationship.target,
		);
		if (known) return known[0];
		let index = 1;
		while (this.existing.has(`rIdLink${index}`) || this.added.has(`rIdLink${index}`)) index++;
		const id = `rIdLink${index}`;
		this.added.set(id, relationship);
		return id;
	};

	/** The `a:hlinkClick` and `a:hlinkMouseOver` of a run with this look, if it is a link. */
	private linkNodes(style: TextStyle): XmlObject {
		const resolved = withRunSlideJumpTarget(style, this.slideTargetAt);
		// A relationship id and an embedded sound belong to the part the link came from.
		const {
			hyperlinkRId: _rId,
			hyperlinkSoundXml: _sound,
			hyperlinkMouseOverSoundXml: _overSound,
			hyperlinkExtensionXml: _extension,
			...link
		} = resolved;
		// A slide jump without its slide makes PowerPoint refuse the file.
		if (link.hyperlinkAction === SLIDE_JUMP_ACTION && link.hyperlink?.startsWith('ppaction:')) {
			delete link.hyperlink;
		}
		const written = this.writeRun(link, this.relationshipId);
		const nodes: XmlObject = {};
		for (const tag of LINK_TAGS) {
			const node = written?.[tag] as XmlObject | undefined;
			if (node) nodes[tag] = { '@_xmlns:r': RELATIONSHIPS, ...node };
		}
		return nodes;
	}

	/**
	 * `rPr` with the links of `style`, written against this part's relationships. A link the style
	 * does not know keeps its node only with `keepUnknown`, for a part that already had it.
	 */
	apply(rPr: XmlObject, style: TextStyle | undefined, keepUnknown = false): XmlObject {
		const linked = Boolean(
			style?.hyperlink ||
			style?.hyperlinkMouseOver ||
			style?.hyperlinkTargetSlideIndex !== undefined,
		);
		if (!linked && (keepUnknown || !LINK_TAGS.some((tag) => tag in rPr))) return rPr;
		const nodes = linked ? this.linkNodes(style!) : {};
		const entries = Object.entries(rPr).filter(
			([key]) => !(LINK_TAGS as readonly string[]).includes(key),
		);
		// CT_TextCharacterProperties: the links come before `a:rtl` and `a:extLst`.
		const after = entries.findIndex(([key]) => key === 'a:rtl' || key === 'a:extLst');
		entries.splice(after < 0 ? entries.length : after, 0, ...Object.entries(nodes));
		return Object.fromEntries(entries) as XmlObject;
	}

	/** The part's relationships with the new links, or `undefined` when there is no new one. */
	relationshipsXml(currentRelsXml?: string): string | undefined {
		if (this.added.size === 0) return undefined;
		return buildRelationshipsXml(new Map([...parseRelationships(currentRelsXml), ...this.added]));
	}
}
