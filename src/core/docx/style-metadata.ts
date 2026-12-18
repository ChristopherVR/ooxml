import { onOffElement, parseInteger, parseOnOff } from './simple-types';
import { first, getW, type XmlElement } from './xml';

export interface StyleMetadata {
	id: string;
	name?: string;
	basedOn?: string;
	isDefault?: boolean;
	customStyle?: boolean;
	uiPriority?: number;
	quickFormat?: boolean;
	/** `w:hidden`: never shown in the style lists. */
	hidden?: boolean;
	/** `w:semiHidden`: left out of the style lists and the gallery. */
	semiHidden?: boolean;
	/** `w:unhideWhenUsed`: Word clears `semiHidden` when the user applies the style. */
	unhideWhenUsed?: boolean;
	/** `w:locked`: with formatting protection enforced, the style cannot be applied. */
	locked?: boolean;
	/** `w:aliases`: other names, comma-separated; Word shows them after the name. */
	aliases?: string;
}

export function readStyleMetadata(element: XmlElement, id: string): StyleMetadata {
	const name = getW(first(element, 'name'), 'val');
	const basedOn = getW(first(element, 'basedOn'), 'val');
	const isDefault = parseOnOff(getW(element, 'default'));
	const customStyle = parseOnOff(getW(element, 'customStyle'));
	const uiPriority = parseInteger(getW(first(element, 'uiPriority'), 'val'));
	const quickFormat = onOffElement(first(element, 'qFormat'));
	const hidden = onOffElement(first(element, 'hidden'));
	const semiHidden = onOffElement(first(element, 'semiHidden'));
	const unhideWhenUsed = onOffElement(first(element, 'unhideWhenUsed'));
	const locked = onOffElement(first(element, 'locked'));
	const aliases = getW(first(element, 'aliases'), 'val');
	return {
		id,
		...(name !== undefined && { name }),
		...(basedOn !== undefined && { basedOn }),
		...(isDefault !== undefined && { isDefault }),
		...(customStyle !== undefined && { customStyle }),
		...(uiPriority !== undefined && { uiPriority }),
		...(quickFormat !== undefined && { quickFormat }),
		...(hidden !== undefined && { hidden }),
		...(semiHidden !== undefined && { semiHidden }),
		...(unhideWhenUsed !== undefined && { unhideWhenUsed }),
		...(locked !== undefined && { locked }),
		...(aliases && { aliases }),
	};
}
