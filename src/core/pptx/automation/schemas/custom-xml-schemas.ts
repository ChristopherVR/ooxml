import { z } from 'zod';

import { CUSTOM_XML_PART_LIMIT } from '../../../opc/custom-xml-limit';

const scope = {
	slideIndex: z
		.number()
		.int()
		.min(0)
		.optional()
		.describe('Zero-based slide whose own parts are meant; the presentation when left out'),
};
const ref = {
	namespace: z.string().min(1).max(2048).optional().describe('Root namespace of the part'),
	storeId: z.string().min(1).max(64).optional().describe('Store id of the part'),
};

export const ListCustomXmlPartsSchema = z.object({ ...scope, ...ref });
export const SetCustomXmlPartSchema = z.object({
	...scope,
	xml: z.string().min(1).max(CUSTOM_XML_PART_LIMIT).describe('The part, as well-formed UTF-8 XML'),
});
export const RemoveCustomXmlPartSchema = z.object({ ...scope, ...ref });
