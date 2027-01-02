// What of a shape's DrawingML a room carries (ECMA-376 Part 1, 20.1 and 21.1): for each element the
// attributes it may have, each with the check of its value, and the children in schema order. What
// is not here stays with its peer: relationship ids, macros, links, connection ids, extensions and
// effect graphs. A peer's shape is written into this peer's file only when all of it is in here.
import { ST_SHAPE_TYPE_VALUES } from '../../geometry/preset-geometry-names';
import { isCellLink } from './checks';

/** One place among an element's children: the elements that may stand there, by rule name. */
export interface Slot {
	names: ReadonlyMap<string, string>;
	many: boolean;
	required: boolean;
}

export interface Rule {
	/** Attribute name -> the check of its value; `!` attributes are in `required` too. */
	attrs: ReadonlyMap<string, (value: string) => boolean>;
	required: readonly string[];
	slots: readonly Slot[];
	/** The element holds text and nothing else: the check of it. */
	text?: (value: string) => boolean;
}

const NON_XML = /[\0-\b\v\f\x0E-\x1F\uFFFE\uFFFF\uD800-\uDFFF]/u;
/** Text an XML document can hold, of at most `max` characters. */
export const isXmlText = (value: unknown, max: number): value is string =>
	typeof value === 'string' && value.length <= max && !NON_XML.test(value);

const matches = (pattern: RegExp) => (value: string) => pattern.test(value);
let presets: ReadonlySet<string> | undefined;

type Types = Readonly<Record<string, (value: string) => boolean>>;

/** The checks an attribute names; any other check is a list of the words it may be. */
const TYPES: Types = {
	b: matches(/^(?:0|1|true|false)$/),
	i: matches(/^-?\d{1,13}$/),
	p: matches(/^-?(?:\d{1,13}|\d{1,6}(?:\.\d{1,6})?%)$/),
	h: matches(/^[\da-f]{6}$/i),
	w: matches(/^[a-z]\w{0,63}$/i),
	g: matches(/^(?:-?\d{1,13}|[a-z]\w{0,63})$/i),
	f: matches(/^(?:[a-z]\w{0,6}|[*+?][/:-])(?: (?:-?\d{1,13}|\w{1,64})){1,3}$/i),
	x: matches(/^[\da-f]{20}$/i),
	L: matches(/^[a-z]{1,8}(?:-[a-z\d]{1,8}){0,4}$/i),
	U: matches(/^\{[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}\}$/i),
	H: matches(/^[\da-f]{64}$/),
	// A cell or a name, of this workbook.
	R: isCellLink,
	t: (value) => isXmlText(value, 32_767),
	P: (value) => (presets ??= new Set<string>(ST_SHAPE_TYPE_VALUES)).has(value),
};

const COLOR = 'scrgbClr/srgbClr/hslClr/sysClr/schemeClr/prstClr';
const FILL = 'noFill/solidFill/gradFill/pattFill/grpFill';
const MACROS: Record<string, string> = {
	$locks: 'noGrp:b noSelect:b noRot:b noChangeAspect:b noMove:b noResize:b',
	$edit: 'noEditPoints:b noAdjustHandles:b noChangeArrowheads:b noChangeShapeType:b',
	$color: COLOR,
	$mods:
		'tint/shade/alpha/alphaOff/alphaMod/hue/hueOff/hueMod/sat/satOff/satMod/lum/lumOff/lumMod/' +
		'red/redOff/redMod/green/greenOff/greenMod/blue/blueOff/blueMod/comp/inv/gray/gamma/invGamma*',
	$fill: FILL,
	$blip: `${FILL}/blipFill`,
	$shift: 'dist:i dir:i',
	$skew: 'sx:p sy:p kx:i ky:i algn:w rotWithShape:b',
	$sides: 'l:p t:p r:p b:p',
	$font: 'typeface!:t panose:x pitchFamily:i charset:i',
	$levels: 'defPPr lvl1pPr lvl2pPr lvl3pPr lvl4pPr lvl5pPr lvl6pPr lvl7pPr lvl8pPr lvl9pPr',
};

const SHEET_RULES = `
sp|textlink:R fLocksText:b|nvSpPr! spPr! style txBody
cxnSp||nvCxnSpPr! spPr! style
grpSp||nvGrpSpPr! grpSpPr!
nvSpPr||cNvPr! cNvSpPr!
nvCxnSpPr||cNvPr! cNvCxnSpPr!
nvGrpSpPr||cNvPr! cNvGrpSpPr!
cNvPr|name!:t descr:t title:t hidden:b
cNvSpPr|txBox:b|spLocks
cNvCxnSpPr||cxnSpLocks
cNvGrpSpPr||grpSpLocks
spPr|bwMode:w|custGeom/prstGeom $blip ln effectLst scene3d sp3d
grpSpPr|bwMode:w|$blip effectLst scene3d
style||lnRef! fillRef! effectRef! fontRef!
txBody||bodyPr! lstStyle p! p*
`;

const RULES = `
spLocks|$locks $edit noTextEdit:b
cxnSpLocks|$locks $edit
grpSpLocks|$locks noUngrp:b
prstGeom|prst!:P|avLst
avLst,gdLst||gd*
gd|name!:g fmla!:f
custGeom||avLst gdLst ahLst cxnLst rect pathLst!
ahLst||ahXY/ahPolar*
ahXY|gdRefX:g minX:g maxX:g gdRefY:g minY:g maxY:g|pos!
ahPolar|gdRefR:g minR:g maxR:g gdRefAng:g minAng:g maxAng:g|pos!
cxnLst||cxn*
cxn|ang!:g|pos!
pos,pt|x!:g y!:g
rect|l!:g t!:g r!:g b!:g
pathLst||path*
path|w:i h:i fill:none,norm,lighten,lightenLess,darken,darkenLess stroke:b extrusionOk:b|close/moveTo/lnTo/arcTo/quadBezTo/cubicBezTo*
close,noFill,grpFill,round,bevel,grayscl,noAutofit,spAutoFit,buClrTx,buSzTx,buFontTx,buNone,comp,inv,gray,gamma,invGamma|
moveTo,lnTo||pt!
arcTo|wR!:g hR!:g stAng!:g swAng!:g
quadBezTo||pt! pt!
cubicBezTo||pt! pt! pt!
solidFill,buClr,fgClr,bgClr,highlight,clrFrom,clrTo,extrusionClr,contourClr||$color!
srgbClr|val!:h|$mods
scrgbClr|r!:p g!:p b!:p|$mods
hslClr|hue!:i sat!:p lum!:p|$mods
sysClr|val!:w lastClr:h|$mods
schemeClr|val!:bg1,tx1,bg2,tx2,accent1,accent2,accent3,accent4,accent5,accent6,hlink,folHlink,phClr,dk1,lt1,dk2,lt2|$mods
prstClr|val!:w|$mods
tint,shade,alpha,alphaOff,alphaMod,hue,hueOff,hueMod,sat,satOff,satMod,lum,lumOff,lumMod,red,redOff,redMod,green,greenOff,greenMod,blue,blueOff,blueMod,spcPct,spcPts,buSzPct,buSzPts|val!:p
gradFill|flip:none,x,y,xy rotWithShape:b|gsLst lin/path=gradientPath tileRect
gsLst||gs! gs! gs*
gs|pos!:p|$color!
lin|ang:i scaled:b
gradientPath|path:shape,circle,rect|fillToRect
fillToRect,tileRect,srcRect,fillRect|$sides
blipFill|dpi:i rotWithShape:b|blip! srcRect tile/stretch
blip|h!:H|alphaModFix/biLevel/clrChange/duotone/grayscl/lum=light*
alphaModFix|amt:p
biLevel|thresh!:p
clrChange|useA:b|clrFrom! clrTo!
duotone||$color! $color!
light|bright:p contrast:p
tile|tx:i ty:i sx:p sy:p flip:none,x,y,xy algn:w
stretch||fillRect
pattFill|prst!:w|fgClr bgClr
ln,uLn|w:i cap:rnd,sq,flat cmpd:sng,dbl,thickThin,thinThick,tri algn:ctr,in|noFill/solidFill/gradFill/pattFill prstDash/custDash round/bevel/miter headEnd tailEnd
prstDash|val:w
custDash||ds*
ds|d!:p sp!:p
miter|lim:p
headEnd,tailEnd|type:none,triangle,stealth,diamond,oval,arrow w:sm,med,lg len:sm,med,lg
effectLst||blur fillOverlay glow innerShdw outerShdw prstShdw reflection softEdge
blur|rad:i grow:b
fillOverlay|blend!:over,mult,screen,darken,lighten|$fill!
glow|rad:i|$color!
innerShdw|blurRad:i $shift|$color!
outerShdw|blurRad:i $shift $skew|$color!
prstShdw|prst!:w $shift|$color!
reflection|blurRad:i stA:p stPos:p endA:p endPos:p $shift fadeDir:i $skew
softEdge|rad!:i
scene3d||camera! lightRig! backdrop
camera|prst!:w fov:i zoom:p|rot
lightRig|rig!:w dir!:t,l,b,r,tl,tr,bl,br|rot
rot|lat!:i lon!:i rev!:i
backdrop||anchor! norm! up!
anchor|x!:i y!:i z!:i
norm,up|dx!:i dy!:i dz!:i
sp3d|z:i extrusionH:i contourW:i prstMaterial:w|bevelT bevelB extrusionClr contourClr
bevelT,bevelB|w:i h:i prst:w
lnRef,fillRef,effectRef|idx!:i|$color
fontRef|idx!:major,minor,none|$color
bodyPr|rot:i spcFirstLastPara:b vertOverflow:overflow,ellipsis,clip horzOverflow:overflow,clip vert:w wrap:none,square lIns:i tIns:i rIns:i bIns:i numCol:i spcCol:i rtlCol:b fromWordArt:b anchor:t,ctr,b,just,dist anchorCtr:b forceAA:b upright:b compatLnSpc:b|prstTxWarp noAutofit/normAutofit/spAutoFit scene3d sp3d/flatTx
prstTxWarp|prst!:w|avLst
normAutofit|fontScale:p lnSpcReduction:p
flatTx|z:i
lstStyle||$levels
p||pPr r/br/fld/a14:m* endParaRPr
pPr,defPPr,lvl1pPr,lvl2pPr,lvl3pPr,lvl4pPr,lvl5pPr,lvl6pPr,lvl7pPr,lvl8pPr,lvl9pPr|marL:i marR:i lvl:i indent:i algn:l,ctr,r,just,justLow,dist,thaiDist defTabSz:i rtl:b eaLnBrk:b fontAlgn:auto,t,ctr,base,b latinLnBrk:b hangingPunct:b|lnSpc spcBef spcAft buClrTx/buClr buSzTx/buSzPct/buSzPts buFontTx/buFont buNone/buAutoNum/buChar tabLst defRPr
lnSpc,spcBef,spcAft||spcPct/spcPts!
latin,ea,cs,sym,buFont|$font
buAutoNum|type!:w startAt:i
buChar|char!:t
tabLst||tab*
tab|pos:i algn:l,ctr,r,dec
r||rPr t!
br||rPr
fld|id!:U type:w|rPr pPr t
rPr,defRPr,endParaRPr|kumimoji:b lang:L altLang:L sz:i b:b i:b u:w strike:noStrike,sngStrike,dblStrike kern:i cap:none,small,all spc:i normalizeH:b baseline:p noProof:b|ln $fill effectLst highlight uLnTx/uLn uFillTx/uFill latin ea cs sym
uLnTx,uFillTx|
fmtScheme|name:t|fillStyleLst! lnStyleLst! effectStyleLst! bgFillStyleLst!
fillStyleLst,bgFillStyleLst||$blip*
lnStyleLst||ln*
effectStyleLst||effectStyle*
effectStyle||effectLst! scene3d sp3d
uFill||$fill!
`;

const expand = (text: string): string => {
	const next = text.replace(/\$\w+/g, (name) => MACROS[name] ?? name);
	return next === text ? text : expand(next);
};

const words = (text: string | undefined): string[] => (text ? expand(text).split(' ') : []);

function slotOf(text: string, prefix: string): Slot {
	const [, list = '', flag] = /^(.*?)([!*]?)$/.exec(text) ?? [];
	return {
		many: flag === '*',
		required: flag === '!',
		names: new Map(
			list.split('/').map((entry) => {
				const [name = '', rule = name] = entry.split('=');
				return [prefix + name, prefix + rule];
			}),
		),
	};
}

function parse(text: string, into: Map<string, Rule>, types = TYPES, prefix = ''): Set<string> {
	const names = new Set<string>();
	for (const line of text.trim().split('\n')) {
		const [heads = '', attributes, children] = line.split('|');
		const required: string[] = [];
		const attrs = new Map(
			words(attributes).map((entry) => {
				const [spelled = '', type = ''] = entry.split(':');
				const name = spelled.replace('!', '');
				if (name !== spelled) required.push(name);
				const list = type.split(',');
				return [name, types[type] ?? ((value: string) => list.includes(value))] as const;
			}),
		);
		// `#` and a check: the element holds text.
		const textOf = children?.startsWith('#') ? types[children.slice(1)] : undefined;
		const rule: Rule = {
			attrs,
			required,
			slots: textOf ? [] : words(children).map((slot) => slotOf(slot, prefix)),
			...(textOf && { text: textOf }),
		};
		for (const head of heads.split(',')) {
			names.add(head);
			into.set(prefix + head, rule);
		}
	}
	return names;
}

export interface Grammar {
	rules: Map<string, Rule>;
	/** The elements of the worksheet drawing's own namespace; every other one is DrawingML's. */
	sheet: ReadonlySet<string>;
}

let grammar: Grammar | undefined;

export function shapeGrammar(): Grammar {
	if (grammar) return grammar;
	const rules = new Map<string, Rule>();
	parse(RULES, rules);
	const sheet = parse(SHEET_RULES, rules);
	rules.set('t', { attrs: new Map(), required: [], slots: [], text: TYPES.t! });
	return (grammar = { rules, sheet });
}

/**
 * Adds the elements of another namespace, named with its prefix. `like` gives those that hold what
 * a DrawingML element does.
 */
export function addRules(
	prefix: string,
	text: string,
	types: Types,
	like: Readonly<Record<string, string>>,
): void {
	const { rules } = shapeGrammar();
	parse(text, rules, { ...TYPES, ...types }, prefix);
	for (const [name, rule] of Object.entries(like)) rules.set(prefix + name, rules.get(rule)!);
}
