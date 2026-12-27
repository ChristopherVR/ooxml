/**
 * Writes the drawing `record-visio-theme-paint.ps1` measures: a theme of its own with a different
 * format in every matrix, and one shape per Quick Style selector, variation or override. The second
 * page has the shapes whose scheme is another kind: one of Visio's own IDs, none, or one left out.
 *
 *   node scripts/office/visio/create-visio-theme-drawing.mjs <output.vsdx> <cases.json>
 */
import { writeFileSync } from 'node:fs';
import JSZip from 'jszip';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const VT = 'http://schemas.microsoft.com/office/visio/2012/theme';
const V = 'http://schemas.microsoft.com/office/visio/2012/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const VISIO_REL = 'http://schemas.microsoft.com/visio/2010/relationships';
/** Visio keeps the first theme it reads under an ID for the whole session, so it is an unusual one. */
const SCHEME = 1287,
	OTHER = 1288;
/** Visio paints the IDs below 60 with themes of its own. The first is one, the second is not. */
const BUILT_IN = 34,
	CUSTOM = 60;
/** An ID no part of the drawing has. */
const UNKNOWN = 1300;
const header = '<?xml version="1.0" encoding="utf-8" standalone="yes"?>';

const color = (value, ...transforms) => {
	const inner = transforms.map(([name, by]) => `<a:${name} val="${by}"/>`).join('');
	return /^[0-9A-F]{6}$/.test(value)
		? `<a:srgbClr val="${value}">${inner}</a:srgbClr>`
		: `<a:schemeClr val="${value}">${inner}</a:schemeClr>`;
};
const own = (...transforms) => color('phClr', ...transforms);
const solid = (paint) => `<a:solidFill>${paint}</a:solidFill>`;
const gradient = (kind, ...stops) =>
	`<a:gradFill rotWithShape="1"><a:gsLst>${stops.map(([at, paint]) => `<a:gs pos="${at}">${paint}</a:gs>`).join('')}</a:gsLst>${kind}</a:gradFill>`;
const line = (fill, width, cap, dash = 'solid') =>
	`<a:ln w="${width}" cap="${cap}" cmpd="sng">${fill}<a:prstDash val="${dash}"/></a:ln>`;
const path = (kind, l, t, r, b) =>
	`<a:path path="${kind}"><a:fillToRect l="${l}" t="${t}" r="${r}" b="${b}"/></a:path>`;

const fills = [
	solid(own(['satMod', 60000], ['lumMod', 120000])),
	gradient('<a:lin ang="3000000" scaled="0"/>', [0, own(['tint', 40000])], [100000, own()]),
	gradient(
		path('circle', 50000, 130000, 50000, -30000),
		[0, own(['lumMod', 140000])],
		[60000, own()],
		[100000, own(['shade', 50000], ['hueMod', 90000])],
	),
	`<a:pattFill prst="ltDnDiag"><a:fgClr>${own()}</a:fgClr><a:bgClr>${own(['tint', 30000])}</a:bgClr></a:pattFill>`,
	solid(own(['alpha', 45000])),
	solid(color('FAFAF5')),
];
const lines = [
	line(solid(own(['shade', 60000])), 12700, 'flat', 'dash'),
	line(solid(own(['lumMod', 60000], ['alpha', 50000])), 28575, 'sq'),
	line(solid(own()), 3175, 'rnd'),
	line(
		gradient(
			'<a:lin ang="5400000" scaled="0"/>',
			[0, own(['tint', 50000])],
			[100000, own(['shade', 50000])],
		),
		57150,
		'flat',
	),
	line('<a:noFill/>', 25400, 'sq'),
	line(solid(color('F4F4F4')), 19050, 'flat'),
];
const connectorLines = [
	line(solid(own(['shade', 70000])), 15875, 'rnd'),
	line(solid(own(['satMod', 40000])), 6350, 'sq'),
	line(solid(own()), 25400, 'flat', 'sysDot'),
];
const connectorFills = [solid(own(['tint', 25000])), '<a:noFill/>', fills[3]];
const effects = [
	'',
	`<a:glow rad="101600">${own(['satMod', 175000], ['alpha', 40000])}</a:glow>`,
	'<a:softEdge rad="63500"/>',
	'<a:reflection blurRad="6350" stA="50000" endPos="40000" dist="12700" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>',
	`<a:outerShdw blurRad="50800" dist="63500" dir="2700000" algn="tl" rotWithShape="0">${color('000000', ['alpha', 40000])}</a:outerShdw>`,
	'',
];
const effectStyles = effects
	.map((effect) => `<a:effectStyle><a:effectLst>${effect}</a:effectLst></a:effectStyle>`)
	.join('');
const noEffects = '<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3);
const background = `<a:bgFillStyleLst>${solid(own()).repeat(3)}</a:bgFillStyleLst>`;
/** pattern, corner radius, begin arrow and size, end arrow and size */
const lineStyle = ([pattern, rounding, start, startSize, end, endSize]) =>
	`<vt:lineStyle><vt:lineEx rndg="${rounding}" start="${start}" startSize="${startSize}" end="${end}" endSize="${endSize}" pattern="${pattern}"/></vt:lineStyle>`;
const plain = [1, 0, 0, 2, 0, 2];
const shapeStyles = [
	plain,
	plain,
	[10, 91440, 0, 2, 0, 2],
	plain,
	plain,
	plain,
	[23, 0, 0, 2, 0, 2],
];
const connectorStyles = [plain, [1, 0, 0, 2, 4, 2], [9, 0, 10, 1, 5, 3], [16, 45720, 22, 2, 3, 4]];
const fonts = (choices) =>
	choices
		.map(
			([style, paint]) =>
				`<vt:fontProps style="${style}"><vt:color>${paint}</vt:color></vt:fontProps>`,
		)
		.join('');
const shapeFonts = [
	[0, color('dk1')],
	[1, own(['shade', 40000])],
	[2, color('lt1')],
	[4, color('dk1')],
	[0, color('F2F2F2')],
	[0, color('dk1')],
];
const connectorFonts = [
	[1, color('C00000')],
	[2, own()],
	[0, color('dk1')],
];
const palette = {
	dk1: '202428',
	lt1: 'FFFFFF',
	dk2: '44546A',
	lt2: 'E7E6E6',
	accent1: '4080C0',
	accent2: 'C06020',
	accent3: '30A060',
	accent4: 'A040A0',
	accent5: 'E0B030',
	accent6: '208080',
	hlink: '0563C1',
	folHlink: '954F72',
};
const variants = [
	['6E50C8', '20A0C0', 'D07050', '60A030', 'C03060', '406080', 'B09040'],
	['C04040', '4040C0', '40A040', 'B0A030', 'A05080', '307070', '806040'],
	['105080', 'A06010', '507030', '803070', 'B05040', '3060A0', '607080'],
	['D0A060', '60D0A0', 'A060D0', 'D06080', '80A0D0', 'C0C060', '9090B0'],
];
const ext = (uri, inner) => `<a:ext uri="{${uri}}">${inner}</a:ext>`;
const typeface = (name) =>
	`<a:${name}><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:${name}>`;
/** The other theme lists its fills and lines backwards, and its first variant is monotone. */
function themePart(scheme) {
	const other = scheme === OTHER;
	const order = (list) => (other ? list.toReversed() : list);
	const id = `<vt:schemeID schemeEnum="${scheme}" schemeGUID="{00000000-0000-0000-0000-000000000000}"/>`;
	const variantColors = order(variants)
		.map(
			(list, variant) =>
				`<vt:variationClrScheme${other && !variant ? ' monotone="1"' : ''}>${list.map((value, i) => `<vt:varColor${i + 1}>${color(value)}</vt:varColor${i + 1}>`).join('')}</vt:variationClrScheme>`,
		)
		.join('');
	const variantStyles = variants
		.map(
			(_, variant) =>
				`<vt:variationStyleScheme embellishment="1">${[0, 1, 2, 3]
					.map((step) => {
						const matrix = ((variant + step + (other ? 3 : 0)) % 6) + 1;
						return `<vt:varStyle fillIdx="${matrix}" lineIdx="${matrix}" effectIdx="${matrix}" fontIdx="${matrix}"/>`;
					})
					.join('')}</vt:variationStyleScheme>`,
		)
		.join('');
	return `${header}<a:theme xmlns:a="${A}" xmlns:vt="${VT}" name="Generated"><a:themeElements><a:clrScheme name="Generated">${Object.entries(
		palette,
	)
		.map(([name, value]) => `<a:${name}>${color(value)}</a:${name}>`)
		.join(
			'',
		)}<a:extLst>${ext('2703A3B3-D2E1-43D9-8057-6E9D74E0F44A', id)}${ext('093E89EA-6996-430E-BFF9-83A9FAAAAB73', `<vt:bkgnd>${color('FFFFFF')}</vt:bkgnd>`)}${ext('DDD2D869-C2EF-471E-B8FA-914AFA308C9F', `<vt:variationClrSchemeLst>${variantColors}</vt:variationClrSchemeLst>`)}</a:extLst></a:clrScheme><a:fontScheme name="Generated">${typeface('majorFont')}${typeface('minorFont')}<a:extLst>${ext('B3C0788F-89CC-4CDB-A57D-0664CFDA821B', id)}</a:extLst></a:fontScheme><a:fmtScheme name="Generated"><a:fillStyleLst>${order(fills).join('')}</a:fillStyleLst><a:lnStyleLst>${order(lines).join('')}</a:lnStyleLst><a:effectStyleLst>${effectStyles}</a:effectStyleLst>${background}</a:fmtScheme><a:extLst>${[
		[
			'1342405F-259F-4C95-8CDF-A9DCE2D418A2',
			`<vt:fmtConnectorScheme name="Generated"><a:fillStyleLst>${connectorFills.join('')}</a:fillStyleLst><a:lnStyleLst>${connectorLines.join('')}</a:lnStyleLst><a:effectStyleLst>${noEffects}</a:effectStyleLst>${background}</vt:fmtConnectorScheme>`,
		],
		[
			'56243398-1771-4C39-BF73-A5702A9C147F',
			`<vt:fillStyles>${order([1, 1, 1, 5, 1, 1])
				.map((pattern) => `<vt:fillProps pattern="${pattern}"/>`)
				.join('')}</vt:fillStyles>`,
		],
		[
			'6CAB99AB-0A78-4BAB-B597-526D62367CB4',
			`<vt:lineStyles><vt:fmtConnectorSchemeLineStyles>${connectorStyles.map(lineStyle).join('')}</vt:fmtConnectorSchemeLineStyles><vt:fmtSchemeLineStyles>${shapeStyles.map(lineStyle).join('')}</vt:fmtSchemeLineStyles></vt:lineStyles>`,
		],
		[
			'EBE24D50-EC5C-4D6F-A1A3-C5F0A18B936A',
			`<vt:fontStylesGroup><vt:connectorFontStyles>${fonts(connectorFonts)}</vt:connectorFontStyles><vt:fontStyles>${fonts(shapeFonts)}</vt:fontStyles></vt:fontStylesGroup>`,
		],
		[
			'494CE47F-D151-47DC-95E8-85652EA8A67E',
			`<vt:variationStyleSchemeLst>${variantStyles}</vt:variationStyleSchemeLst>`,
		],
		['D75FF423-9257-4291-A4FE-1B2448832E17', `<vt:themeScheme>${id}</vt:themeScheme>`],
		['27CD58D4-7086-4B73-B2AB-7AEBE2148A8C', `<vt:fmtSchemeEx>${id}</vt:fmtSchemeEx>`],
		[
			'C6430689-8E98-42EC-ADBF-087148533A3F',
			`<vt:fmtConnectorSchemeEx>${id}</vt:fmtConnectorSchemeEx>`,
		],
	]
		.map(([uri, inner]) => ext(uri, inner))
		.join('')}</a:extLst></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
}

// The drawing.
const cells = (values) =>
	Object.entries(values)
		.map(
			([name, value]) =>
				`<Cell N="${name}" V="${value}"${value === 'Themed' ? ' F="THEMEVAL()"' : ''}/>`,
		)
		.join('');
const stopRow = (index, paint, transparency, position) =>
	`<Row IX="${index}">${cells({ GradientStopColor: paint, GradientStopColorTrans: transparency, GradientStopPosition: position })}</Row>`;
const root = {
	EnableLineProps: 1,
	EnableFillProps: 1,
	EnableTextProps: 1,
	LineWeight: 0.01,
	LineColor: 0,
	LinePattern: 1,
	Rounding: 0,
	EndArrowSize: 2,
	BeginArrow: 0,
	EndArrow: 0,
	LineCap: 0,
	BeginArrowSize: 2,
	LineColorTrans: 0,
	FillForegnd: 1,
	FillBkgnd: 0,
	FillPattern: 1,
	ShdwForegnd: 0,
	ShdwPattern: 0,
	FillForegndTrans: 0,
	FillBkgndTrans: 0,
	ShdwForegndTrans: 0,
	ShapeShdwType: 0,
	ShapeShdwOffsetX: 0,
	ShapeShdwOffsetY: 0,
	ShapeShdwScaleFactor: 1,
	ShapeShdwBlur: 0,
	ShapeShdwShow: 0,
	QuickStyleLineColor: 100,
	QuickStyleFillColor: 100,
	QuickStyleShadowColor: 100,
	QuickStyleFontColor: 100,
	QuickStyleLineMatrix: 100,
	QuickStyleFillMatrix: 100,
	QuickStyleEffectsMatrix: 100,
	QuickStyleFontMatrix: 100,
	QuickStyleType: 0,
	QuickStyleVariation: 0,
	LineGradientDir: 0,
	LineGradientAngle: 1.5707963267949,
	FillGradientDir: 0,
	FillGradientAngle: 1.5707963267949,
	LineGradientEnabled: 0,
	FillGradientEnabled: 0,
	RotateGradientWithShape: 1,
	UseGroupGradient: 0,
	BevelTopType: 0,
	BevelTopWidth: 0,
	BevelTopHeight: 0,
	ReflectionTrans: 0,
	ReflectionSize: 0,
	ReflectionDist: 0,
	ReflectionBlur: 0,
	GlowColor: 1,
	GlowColorTrans: 0,
	GlowSize: 0,
	SoftEdgesSize: 0,
	ColorSchemeIndex: 0,
	EffectSchemeIndex: 0,
	ConnectorSchemeIndex: 0,
	FontSchemeIndex: 0,
	ThemeIndex: 0,
	VariationColorIndex: 65534,
	VariationStyleIndex: 65534,
};
const fromTheme = Object.keys(root).filter((name) =>
	/^(Line(Weight|Color|Pattern|Cap|ColorTrans|Gradient.*)|Rounding|(Begin|End)Arrow.*|Fill.*|Shdw.*|ShapeShdw(?!Show).*|Rotate.*|UseGroup.*|BevelTop.*|Reflection.*|Glow.*|SoftEdges.*)$/.test(
		name,
	),
);
const themed = Object.fromEntries(fromTheme.map((name) => [name, 'Themed']));
const sections = (stops, character) =>
	`<Section N="Character"><Row IX="0">${cells({ Font: 'Arial', Color: character, Style: character === 'Themed' ? 'Themed' : 0, Size: 0.2, ColorTrans: 0 })}</Row></Section>` +
	['Line', 'Fill'].map((name) => `<Section N="${name}Gradient">${stops}</Section>`).join('');
const schemes = ['Color', 'Effect', 'Connector', 'Font'].map((name) => `${name}SchemeIndex`);
const follow = Object.fromEntries([...schemes, 'ThemeIndex'].map((name) => [name, 65534]));
const OWN = {
	glow: { GlowColor: '#00a000', GlowColorTrans: 0.3, GlowSize: 0.12 },
	'soft edge': { SoftEdgesSize: 0.09 },
	reflection: {
		ReflectionTrans: 0.4,
		ReflectionSize: 0.5,
		ReflectionDist: 0.02,
		ReflectionBlur: 0.01,
	},
	bevel: { BevelTopType: 1, BevelTopWidth: 0.1, BevelTopHeight: 0.1 },
};
const sheet = (number, name, parent, inner) =>
	`<StyleSheet ID="${number}" NameU="${name}" Name="${name}"${parent === undefined ? '' : ` LineStyle="${parent}" FillStyle="${parent}" TextStyle="${parent}"`}>${inner}</StyleSheet>`;
const enabled = cells({ EnableLineProps: 1, EnableFillProps: 1, EnableTextProps: 1 });
const quick = (matrix, paint = 2, more = {}) => ({
	...Object.fromEntries(
		['Fill', 'Line', 'Font', 'Shadow'].map((kind) => [`QuickStyle${kind}Color`, paint]),
	),
	...Object.fromEntries(
		['Fill', 'Line', 'Font'].map((kind) => [`QuickStyle${kind}Matrix`, matrix]),
	),
	QuickStyleEffectsMatrix: 1,
	...more,
});
const styles = [
	sheet(0, 'No Style', undefined, cells(root) + sections(stopRow(0, 1, 0, 0), 0)),
	sheet(
		1,
		'Theme',
		0,
		enabled +
			cells({ ...themed, ...follow }) +
			sections(
				Array.from({ length: 10 }, (_, i) => stopRow(i, 'Themed', 'Themed', 'Themed')).join(''),
				'Themed',
			),
	),
	...Object.entries(OWN).map(([name, values], index) =>
		sheet(index + 2, `Own ${name}`, 1, enabled + cells(values)),
	),
	// Selectors reach a shape through its FillStyle alone; a style without a category is looked through.
	sheet(
		6,
		'Selectors',
		1,
		enabled +
			cells({
				...quick(6, 3, { QuickStyleLineMatrix: 3, QuickStyleFontMatrix: 5 }),
				QuickStyleType: 2,
				EffectSchemeIndex: OTHER,
			}),
	),
	sheet(
		7,
		'No fill category',
		6,
		cells({
			EnableLineProps: 1,
			EnableFillProps: 0,
			EnableTextProps: 1,
			FillForegnd: '#00ff00',
			QuickStyleFillMatrix: 1,
		}),
	),
].join('');

const cases = [];
const add = (name, values, options = {}) => cases.push({ name, values, ...options });
for (const type of [2, 3, 1])
	for (let matrix = 1; matrix <= 6; matrix++)
		add(`type ${type} matrix ${matrix}`, quick(matrix, 2, { QuickStyleType: type }));
for (const matrix of [0, 7, 100, 101, 102, 103]) add(`matrix ${matrix}`, quick(matrix, 3));
for (const variant of [1, 3, 4])
	add(`style variant ${variant} matrix 101`, quick(101, 3, { VariationStyleIndex: variant }));
for (const index of [0, 1, 7, 8, 50, 100, 106, 200, 206, 300])
	add(`color ${index}`, quick(1, index));
for (const variant of [1, 3, 4])
	for (const index of [101, 106])
		add(`color variant ${variant} ${index}`, quick(1, index, { VariationColorIndex: variant }));
for (const bits of [2, 4, 8, 14]) {
	add(`variation ${bits} pale`, quick(1, 1, { QuickStyleVariation: bits }));
	add(`variation ${bits} matrix 6`, quick(6, 2, { QuickStyleVariation: bits }));
	add(`variation ${bits} dark fill`, {
		...quick(6, 2, { QuickStyleVariation: bits }),
		QuickStyleFillMatrix: 1,
		QuickStyleFontMatrix: 5,
	});
	add(
		`variation ${bits} own fill`,
		quick(6, 2, { QuickStyleVariation: bits, FillForegnd: '#803010' }),
	);
}
const stops = (paint, rows, gone = []) =>
	`<Section N="${paint}Gradient">${rows.map((row) => stopRow(...row)).join('')}${gone.map((index) => `<Row IX="${index}" Del="1"/>`).join('')}</Section>`;
const green = [0, '#00c000', 0, 0],
	pink = [1, '#e000e0', 0, 1];
add('gradient own angle', quick(2, 2, { FillGradientAngle: 0 }));
add('gradient own direction', quick(2, 2, { FillGradientDir: 3 }));
add('gradient own first stop', quick(2), { section: stops('Fill', [green]) });
add('gradient own two stops', quick(3), { section: stops('Fill', [green, pink]) });
add('gradient own two stops only', quick(3), {
	section: stops('Fill', [green, pink], [2, 3, 4, 5, 6, 7, 8, 9]),
});
add('gradient own color', quick(2, 2, { FillForegnd: '#803010' }));
add('gradient over pattern 0', quick(2, 2, { FillPattern: 0 }));
add('gradient off', quick(2, 2, { FillGradientEnabled: 0 }));
add('gradient on over a solid', quick(1, 2, { FillGradientEnabled: 1 }));
add('gradient on over a solid, pattern 0', quick(1, 2, { FillGradientEnabled: 1, FillPattern: 0 }));
add(
	'gradient on over a solid, own color',
	quick(1, 2, { FillGradientEnabled: 1, FillForegnd: '#803010' }),
);
add('gradient on over a solid, two stops', quick(1, 2, { FillGradientEnabled: 1 }), {
	section: stops('Fill', [green, pink]),
});
add('gradient on, stop past the next', quick(3), {
	section: stops('Fill', [[0, '#00c000', 0, 0.7]]),
});
add('hatch own pattern', quick(4, 2, { FillPattern: 3 }));
add('hatch own color', quick(4, 2, { FillForegnd: '#803010' }));
add('own transparency', quick(1, 2, { FillForegndTrans: 0.5 }));
add('line own color', quick(1, 2, { LineColor: '#e00000' }));
add('line own weight', quick(2, 2, { LineWeight: 0.08 }));
add('line own pattern', quick(2, 2, { LinePattern: 1 }));
add('line own corners', quick(2, 2, { Rounding: 0 }));
add('line gradient own angle', quick(4, 2, { LineGradientAngle: 0 }));
add('line gradient on over a solid', quick(1, 2, { LineGradientEnabled: 1, LineWeight: 0.08 }));
add('text own color', quick(2, 2), { character: { Color: '#e00000' } });
for (const matrix of [2, 3, 4, 5])
	add(`effects matrix ${matrix}`, quick(1, 2, { QuickStyleEffectsMatrix: matrix }));
Object.keys(OWN).forEach((name, index) => {
	for (const by of ['FillStyle', 'LineStyle'])
		add(`${name} of the ${by}`, quick(1), { style: { [by]: index + 2 } });
});
// Only a connector that Visio routes (bit 2 of ObjType) takes the line ends of the theme.
for (const matrix of [1, 2, 3, 4])
	add(`connector matrix ${matrix}`, quick(matrix, 2, { ObjType: 2 }), { line: true });
for (const type of [1, 2, 3])
	add(`connector type ${type}`, quick(2, 2, { ObjType: 2, QuickStyleType: type }), { line: true });
for (const object of [0, 1, 4, 6])
	add(`connector object ${object}`, quick(2, 2, { ObjType: object }), { line: true });
// The other theme, chosen as a whole or in part, by the shape or by the group it is in.
const pick = (scheme, names = [...schemes, 'ThemeIndex']) =>
	Object.fromEntries(names.map((name) => [name, scheme]));
for (const index of [2, 100, 102, 202])
	add(`other theme color ${index}`, quick(6, index, pick(OTHER)));
for (const matrix of [1, 2, 6, 101]) {
	add(`other theme matrix ${matrix}`, quick(matrix, 2, pick(OTHER)));
	add(`other effects matrix ${matrix}`, quick(matrix, 2, pick(OTHER, ['EffectSchemeIndex'])));
}
add('without a theme index, matrix 101', quick(101, 2, { ThemeIndex: 0 }));
add('other theme index, matrix 101', quick(101, 2, { ThemeIndex: OTHER }));
const VARIANT = { VariationColorIndex: 2, VariationStyleIndex: 2 };
for (const [name, group, member] of [
	['nothing', {}, {}],
	['the other theme', pick(OTHER), {}],
	['the other colors', pick(OTHER, ['ColorSchemeIndex']), {}],
	['the other effects', pick(OTHER, ['EffectSchemeIndex']), {}],
	['a variant', VARIANT, {}],
	['a variant of the other theme', { ...pick(OTHER), ...VARIANT }, {}],
	['the other theme, against its own', pick(OTHER), pick(SCHEME)],
	['no theme', pick(0), {}],
])
	add(`member of a group with ${name}`, quick(101, 101, member), { group });
add('connector own end', quick(2, 2, { ObjType: 2, EndArrow: 0 }), { line: true });

// The second page.
const first = cases.length;
const single = { QuickStyleEffectsMatrix: 0 };
for (const id of [BUILT_IN, CUSTOM]) {
	add(`scheme ${id} type 2 matrix 0`, quick(0, 2, { ...pick(id), ...single, QuickStyleType: 2 }));
	for (const matrix of [0, 4, 6])
		add(
			`scheme ${id} type 1 matrix ${matrix}`,
			quick(matrix, 2, { ...pick(id), ...single, QuickStyleType: 1 }),
		);
}
for (const [name, type] of [
	['EffectSchemeIndex', 2],
	['ConnectorSchemeIndex', 1],
])
	add(
		`only ${name} ${BUILT_IN}, matrix 0`,
		quick(0, 2, { [name]: BUILT_IN, ...single, QuickStyleType: type }),
	);
for (const name of schemes.slice(0, 3))
	for (const type of [2, 1])
		add(`unknown ${name}, type ${type}`, quick(2, 2, { [name]: UNKNOWN, QuickStyleType: type }));
for (const paint of [2, 3])
	for (let matrix = 0; matrix <= 6; matrix++)
		add(
			`colors alone, type 2 matrix ${matrix}, color ${paint}`,
			quick(matrix, paint, { EffectSchemeIndex: 0, QuickStyleType: 2 }),
		);
for (const paint of [2, 3])
	for (let matrix = 0; matrix <= 4; matrix++)
		add(
			`colors alone, type 1 matrix ${matrix}, color ${paint}`,
			quick(matrix, paint, { ConnectorSchemeIndex: 0, QuickStyleType: 1 }),
		);
for (const by of ['FillStyle', 'LineStyle', 'TextStyle'])
	add(`selectors of the ${by}`, {}, { style: { [by]: 6 } });
add('selectors behind a FillStyle without a fill', {}, { style: { FillStyle: 7 } });

const COLUMNS = 12,
	STEP = 1.4;
const width = COLUMNS * STEP + 0.3;
const sizes = [first, cases.length - first].map((count) => Math.ceil(count / COLUMNS) * STEP + 0.3);
const point = (type, index, x, y) =>
	`<Row T="${type}" IX="${index}"><Cell N="X" V="${x}"/><Cell N="Y" V="${y}"/></Row>`;
const outline = (points, noFill) =>
	`<Section N="Geometry" IX="0">${cells({ NoFill: noFill, NoLine: 0, NoShow: 0, NoSnap: 0, NoQuickDrag: 0 })}${points.map(([x, y], i) => point(i ? 'RelLineTo' : 'RelMoveTo', i + 1, x, y)).join('')}</Section>`;
const box = (number, x, y, w, h, values, inner = '', style = {}) => {
	const look = { LineStyle: 1, FillStyle: 1, TextStyle: 1, ...style };
	return `<Shape ID="${number}" Type="Shape" ${Object.entries(look)
		.map(([name, value]) => `${name}="${value}"`)
		.join(
			' ',
		)}>${cells({ PinX: x + w / 2, PinY: y + h / 2, Width: w, Height: h, LocPinX: w / 2, LocPinY: h / 2, Angle: 0, ...values })}${inner}</Shape>`;
};
const square = [
	[0, 0],
	[1, 0],
	[1, 1],
	[0, 1],
	[0, 0],
];
const record = [];
const shapes = cases.map(
	({ name, values, section = '', character, style, line: isLine, group }, index) => {
		const page = index < first ? 0 : 1,
			place = page ? index - first : index;
		const x = +(0.35 + STEP * (place % COLUMNS)).toFixed(4),
			y = +(sizes[page] - 0.3 - 1 - STEP * Math.floor(place / COLUMNS)).toFixed(4);
		record.push({ id: index + 1, page: page + 1, name, x, y });
		if (group) {
			const member = box(index + 1, 0, 0, 1, 1, values, `${outline(square, 0)}<Text>T</Text>`);
			return box(index + 501, x, y, 1, 1, group, `<Shapes>${member}</Shapes>`).replace(
				'Type="Shape"',
				'Type="Group"',
			);
		}
		const text = character
			? `<Section N="Character"><Row IX="0">${cells(character)}</Row></Section>`
			: '';
		const middle = +(y + 0.5).toFixed(4),
			right = +(x + 1).toFixed(4);
		const placed = isLine
			? {
					PinY: middle,
					Height: 0,
					LocPinY: 0,
					BeginX: x,
					BeginY: middle,
					EndX: right,
					EndY: middle,
				}
			: {};
		const geometry = isLine
			? outline(
					[
						[0, 0],
						[1, 0],
					],
					1,
				)
			: outline(square, 0);
		return box(
			index + 1,
			x,
			y,
			1,
			1,
			{ ...placed, ...values },
			`${section}${text}${geometry}${isLine ? '' : '<Text>T</Text>'}`,
			style,
		);
	},
);
// Corner marks pin the exported area to the whole page.
const mark = { FillForegnd: '#000000', FillPattern: 1, FillGradientEnabled: 0, LinePattern: 0 };
const contents = sizes.map((height, page) =>
	[
		...(page ? shapes.slice(first) : shapes.slice(0, first)),
		box(901, 0, 0, 0.02, 0.02, mark, outline(square, 0)),
		box(902, width - 0.02, height - 0.02, 0.02, 0.02, mark, outline(square, 0)),
	].join(''),
);

const main = `xmlns="${V}" xmlns:r="${R}" xml:space="preserve"`;
const relationships = (...list) =>
	`${header}<Relationships xmlns="${PACKAGE}/relationships">${list.map(([rid, type, target]) => `<Relationship Id="${rid}" Type="${type}" Target="${target}"/>`).join('')}</Relationships>`;
const pageCells = (height) => ({
	PageWidth: width,
	PageHeight: height,
	ShdwOffsetX: 0.125,
	ShdwOffsetY: -0.125,
	PageScale: 1,
	DrawingScale: 1,
	DrawingSizeType: 3,
	DrawingScaleType: 0,
	...Object.fromEntries([...schemes, 'ThemeIndex'].map((name) => [name, SCHEME])),
	VariationColorIndex: 0,
	VariationStyleIndex: 0,
});
const parts = {
	'[Content_Types].xml': `${header}<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/><Override PartName="/visio/pages/pages.xml" ContentType="application/vnd.ms-visio.pages+xml"/><Override PartName="/visio/pages/page1.xml" ContentType="application/vnd.ms-visio.page+xml"/><Override PartName="/visio/pages/page2.xml" ContentType="application/vnd.ms-visio.page+xml"/><Override PartName="/visio/windows.xml" ContentType="application/vnd.ms-visio.windows+xml"/>${[1, 2, 3, 4].map((number) => `<Override PartName="/visio/theme/theme${number}.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`).join('')}</Types>`,
	'_rels/.rels': relationships(['rId1', `${VISIO_REL}/document`, 'visio/document.xml']),
	'visio/document.xml': `${header}<VisioDocument ${main}><DocumentSettings TopPage="0" DefaultTextStyle="1" DefaultLineStyle="1" DefaultFillStyle="1"/><StyleSheets>${styles}</StyleSheets></VisioDocument>`,
	'visio/_rels/document.xml.rels': relationships(
		['rId1', `${VISIO_REL}/pages`, 'pages/pages.xml'],
		['rId2', `${R}/theme`, 'theme/theme1.xml'],
		['rId3', `${VISIO_REL}/windows`, 'windows.xml'],
		['rId4', `${R}/theme`, 'theme/theme2.xml'],
		['rId5', `${R}/theme`, 'theme/theme3.xml'],
		['rId6', `${R}/theme`, 'theme/theme4.xml'],
	),
	// Visio refuses the drawing without this part.
	'visio/windows.xml': `${header}<Windows ClientWidth="800" ClientHeight="600" ${main}><Window ID="0" WindowType="Drawing" WindowState="1073741824" ContainerType="Page" Page="0" ViewScale="-1" ViewCenterX="1" ViewCenterY="1"/></Windows>`,
	'visio/pages/pages.xml': `${header}<Pages ${main}>${sizes.map((height, page) => `<Page ID="${page}" NameU="Theme ${page + 1}" Name="Theme ${page + 1}"><PageSheet LineStyle="0" FillStyle="0" TextStyle="0">${cells(pageCells(height))}</PageSheet><Rel r:id="rId${page + 1}"/></Page>`).join('')}</Pages>`,
	'visio/pages/_rels/pages.xml.rels': relationships(
		['rId1', `${VISIO_REL}/page`, 'page1.xml'],
		['rId2', `${VISIO_REL}/page`, 'page2.xml'],
	),
	...Object.fromEntries(
		contents.map((inner, page) => [
			`visio/pages/page${page + 1}.xml`,
			`${header}<PageContents ${main}><Shapes>${inner}</Shapes></PageContents>`,
		]),
	),
	'visio/theme/theme1.xml': themePart(SCHEME),
	'visio/theme/theme2.xml': themePart(OTHER),
	'visio/theme/theme3.xml': themePart(BUILT_IN),
	'visio/theme/theme4.xml': themePart(CUSTOM),
};
const zip = new JSZip();
for (const [name, content] of Object.entries(parts))
	zip.file(name, content, { date: new Date(Date.UTC(2026, 0, 1)), createFolders: false });
const [output, list] = process.argv.slice(2);
writeFileSync(
	output,
	await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', platform: 'DOS' }),
);
writeFileSync(list, JSON.stringify({ width, heights: sizes, cases: record }));
