import { parseRelationships } from '../../opc/relationships';

/** Whether the relationships part `xml` holds a relationship whose `Type` is exactly `type`. */
export function relatesType(xml: string, type: string): boolean {
	for (const relationship of parseRelationships(xml).values()) {
		if (relationship.type === type) return true;
	}
	return false;
}
