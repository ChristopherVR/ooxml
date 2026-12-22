/** Generated from the ECMA-376 5th edition Strict XSD set. */
import { OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS } from './schema-constructs-transitional.generated';

// Strict is Transitional without these, so the shared names are held once.
// oxfmt-ignore
const TRANSITIONAL_ONLY = [
	"chart:element:legacyDrawingHF", "chart:simpleType:ST_BubbleScaleUInt", "chart:simpleType:ST_DepthPercentUShort", "chart:simpleType:ST_GapAmountUShort", "chart:simpleType:ST_HPercentUShort", "chart:simpleType:ST_HoleSizeUByte", "chart:simpleType:ST_LblOffsetUShort", "chart:simpleType:ST_OverlapByte",
	"chart:simpleType:ST_SecondPieSizeUShort", "drawing:simpleType:ST_FixedPercentageDecimal", "drawing:simpleType:ST_PercentageDecimal", "drawing:simpleType:ST_PositiveFixedPercentageDecimal", "drawing:simpleType:ST_PositivePercentageDecimal", "drawing:simpleType:ST_TextBulletSizeDecimal", "drawing:simpleType:ST_TextFontScalePercent", "drawing:simpleType:ST_TextSpacingPercent",
	"presentation:attribute:algIdExt", "presentation:attribute:algIdExtSource", "presentation:attribute:allowPng", "presentation:attribute:clr", "presentation:attribute:cryptAlgorithmClass", "presentation:attribute:cryptAlgorithmSid", "presentation:attribute:cryptAlgorithmType", "presentation:attribute:cryptProvider",
	"presentation:attribute:cryptProviderType", "presentation:attribute:cryptProviderTypeExt", "presentation:attribute:cryptProviderTypeExtSource", "presentation:attribute:encoding", "presentation:attribute:hashData", "presentation:attribute:imgSz", "presentation:attribute:organizeInFolders", "presentation:attribute:relyOnVml",
	"presentation:attribute:resizeGraphics", "presentation:attribute:saltData", "presentation:attribute:spinCount", "presentation:attribute:useLongFilenames", "presentation:complexType:CT_WebProperties", "presentation:element:htmlPubPr", "presentation:element:webPr", "presentation:simpleType:ST_WebColorType",
	"presentation:simpleType:ST_WebEncoding", "presentation:simpleType:ST_WebScreenSize",
] as const;

type StrictSchemaConstructId = Exclude<
	(typeof OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS)[number],
	(typeof TRANSITIONAL_ONLY)[number]
>;

export const OPENXML_STRICT_SCHEMA_CONSTRUCT_IDS: readonly StrictSchemaConstructId[] =
	/* @__PURE__ */ withoutTransitionalOnly();

function withoutTransitionalOnly(): StrictSchemaConstructId[] {
	const left = new Set<string>(TRANSITIONAL_ONLY);
	return OPENXML_TRANSITIONAL_SCHEMA_CONSTRUCT_IDS.filter(
		(id): id is StrictSchemaConstructId => !left.has(id),
	);
}
