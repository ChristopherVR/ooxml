/**
 * The markup a layout, a master and a theme consist of (ECMA-376 Part 1, 19.3, 20.1 and 21.1), for
 * `layout-structure.ts`.
 *
 * One line an element: its name, its attributes as `name=type` with `!` for one it must have, and
 * after a colon its children in their order. `?`, `*` and `+` are as in a regular expression, `(a|b)`
 * is a choice, and `{name}` stands for an entry of {@link GROUPS}. Elements of PresentationML have
 * their prefix. `name>other` is a child with the markup of the line `other`. An element without a
 * line is not looked into.
 *
 * @module core/carried/layout-grammar
 */
const COLOR_CHANGES =
	'tint shade comp inv gray alpha alphaOff alphaMod hue hueOff hueMod sat satOff satMod lum lumOff lumMod red redOff redMod green greenOff greenMod blue blueOff blueMod gamma invGamma';
const PLAIN_CHANGES: ReadonlySet<string> = new Set(['comp', 'inv', 'gray', 'gamma', 'invGamma']);

const choice = (names: string, mark = ''): string => `(${names.split(' ').join('|')})${mark}`;

export const GROUPS: Readonly<Record<string, string>> = {
	color: choice('scrgbClr srgbClr hslClr sysClr schemeClr prstClr'),
	fill: choice('noFill solidFill gradFill blipFill pattFill grpFill'),
	effects: '(effectLst|effectDag)',
	shapes: choice('p:sp p:grpSp p:graphicFrame p:cxnSp p:pic p:contentPart', '*'),
	changes: `(${COLOR_CHANGES.split(' ')
		.map((name) => `${name}>${PLAIN_CHANGES.has(name) ? 'none' : 'change'}`)
		.join('|')})*`,
	media: choice('audioCd wavAudioFile audioFile videoFile quickTimeFile', '?'),
	pictureEffects:
		'(alphaBiLevel|alphaCeiling|alphaFloor|alphaInv|alphaMod|alphaModFix|alphaRepl|biLevel|blur|clrChange|clrRepl|duotone|fillOverlay|grayscl|hsl|lum>lumEffect|tint>tintEffect)*',
	nineLevels: [1, 2, 3, 4, 5, 6, 7, 8, 9].map((level) => `lvl${level}pPr?`).join(' '),
};

const LAYOUTS =
	'title|tx|twoColTx|tbl|txAndChart|chartAndTx|dgm|chart|txAndClipArt|clipArtAndTx|titleOnly|blank|txAndObj|objAndTx|objOnly|obj|txAndMedia|mediaAndTx|objOverTx|txOverObj|txAndTwoObj|twoObjAndTx|twoObjOverTx|fourObj|vertTx|clipArtAndVertTx|vertTitleAndTx|vertTitleAndTxOverChart|twoObj|objAndTwoObj|twoObjAndObj|cust|secHead|twoTxTwoObj|objTx|picTx';
const CHARACTERS =
	'kumimoji=b lang=s altLang=s sz=size b=b i=b u=w strike=w kern=u cap=none|small|all spc=c normalizeH=b baseline=p noProof=b dirty=b err=b smtClean=b smtId=u bmk=s : ln? {fill}? {effects}? highlight? (uLnTx|uLn>ln)? (uFillTx|uFill)? latin? ea? cs? sym? hlinkClick? hlinkMouseOver? rtl? extLst?';
const PARAGRAPH =
	'marL=c marR=c lvl=u indent=c algn=l|ctr|r|just|justLow|dist|thaiDist defTabSz=c rtl=b eaLnBrk=b fontAlgn=auto|t|ctr|base|b latinLnBrk=b hangingPunct=b : lnSpc? spcBef? spcAft? (buClrTx|buClr)? (buSzTx|buSzPct|buSzPts)? (buFontTx|buFont)? (buNone|buAutoNum|buChar|buBlip)? tabLst? defRPr? extLst?';
const FONT = 'typeface=s! panose=x pitchFamily=i charset=i';
const BLACK = 'bwMode=w';
const LOCKS =
	'noGrp=b noUngrp=b noSelect=b noRot=b noChangeAspect=b noMove=b noResize=b noEditPoints=b noAdjustHandles=b noChangeArrowheads=b noChangeShapeType=b noTextEdit=b noCrop=b noDrilldown=b';
const SHADOW = 'dist=c dir=i sx=p sy=p kx=i ky=i algn=w rotWithShape=b';
const LINK = 'invalidUrl=s action=s tgtFrame=s tooltip=s history=b highlightClick=b endSnd=b';
const SIDES = 'l=p t=p r=p b=p';

const same = (names: string, line: string): string =>
	names
		.split(' ')
		.map((name) => `${name} ${line}`)
		.join('\n');

export const GRAMMAR = `
p:sldLayout matchingName=s type=${LAYOUTS} preserve=b userDrawn=b showMasterSp=b showMasterPhAnim=b : p:cSld p:clrMapOvr? p:transition? p:timing? p:hf? p:extLst?
p:sldMaster preserve=b : p:cSld p:clrMap p:sldLayoutIdLst? p:transition? p:timing? p:hf? p:txStyles? p:extLst?
p:cSld name=s : p:bg? p:spTree p:custDataLst? p:controls? p:extLst?
p:bg ${BLACK} : (p:bgPr|p:bgRef)
p:bgPr shadeToTitle=b : {fill} {effects}? p:extLst?
p:bgRef idx=u! : {color}?
p:clrMapOvr : (masterClrMapping|overrideClrMapping)
masterClrMapping :
p:clrMap bg1=map! tx1=map! bg2=map! tx2=map! accent1=map! accent2=map! accent3=map! accent4=map! accent5=map! accent6=map! hlink=map! folHlink=map! : extLst?
overrideClrMapping bg1=map! tx1=map! bg2=map! tx2=map! accent1=map! accent2=map! accent3=map! accent4=map! accent5=map! accent6=map! hlink=map! folHlink=map! : extLst?
p:hf sldNum=b hdr=b ftr=b dt=b : p:extLst?
p:txStyles : p:titleStyle? p:bodyStyle? p:otherStyle? p:extLst?
${same('p:titleStyle p:bodyStyle p:otherStyle lstStyle', ': defPPr? {nineLevels} extLst?')}
${same('p:spTree p:grpSp', ': p:nvGrpSpPr p:grpSpPr {shapes} p:extLst?')}
p:sp useBgFill=b : p:nvSpPr p:spPr p:style? p:txBody? p:extLst?
p:cxnSp : p:nvCxnSpPr p:spPr p:style? p:extLst?
p:pic : p:nvPicPr p:blipFill p:spPr p:style? p:extLst?
p:graphicFrame ${BLACK} : p:nvGraphicFramePr p:xfrm graphic p:extLst?
p:nvGrpSpPr : p:cNvPr p:cNvGrpSpPr p:nvPr
p:nvSpPr : p:cNvPr p:cNvSpPr p:nvPr
p:nvCxnSpPr : p:cNvPr p:cNvCxnSpPr p:nvPr
p:nvPicPr : p:cNvPr p:cNvPicPr p:nvPr
p:nvGraphicFramePr : p:cNvPr p:cNvGraphicFramePr p:nvPr
p:cNvPr id=u! name=s! descr=s hidden=b title=s : hlinkClick? hlinkHover? extLst?
p:cNvGrpSpPr : grpSpLocks? extLst?
p:cNvSpPr txBox=b : spLocks? extLst?
p:cNvCxnSpPr : cxnSpLocks? stCxn? endCxn? extLst?
p:cNvPicPr preferRelativeResize=b : picLocks? extLst?
p:cNvGraphicFramePr : graphicFrameLocks? extLst?
${same('grpSpLocks spLocks cxnSpLocks picLocks graphicFrameLocks', `${LOCKS} : extLst?`)}
${same('stCxn endCxn', 'id=u! idx=u! :')}
p:nvPr isPhoto=b userDrawn=b : p:ph? {media} p:custDataLst? p:extLst?
p:ph type=title|body|ctrTitle|subTitle|dt|sldNum|ftr|hdr|obj|chart|tbl|clipArt|dgm|media|sldImg|pic orient=horz|vert sz=full|half|quarter idx=u hasCustomPrompt=b : p:extLst?
p:spPr ${BLACK} : xfrm? (custGeom|prstGeom)? {fill}? ln? {effects}? scene3d? sp3d? extLst?
p:grpSpPr ${BLACK} : xfrm>groupXfrm? {fill}? {effects}? scene3d? extLst?
p:style : lnRef fillRef effectRef fontRef
${same('xfrm p:xfrm', 'rot=i flipH=b flipV=b : off? ext?')}
groupXfrm rot=i flipH=b flipV=b : off? ext? chOff>off? chExt>ext?
off x=c! y=c! :
ext cx=size0! cy=size0! :
prstGeom prst=w! : avLst?
custGeom : avLst? gdLst? ahLst? cxnLst? rect? pathLst
${same('avLst gdLst', ': gd*')}
gd name=s! fmla=s! :
ahLst : (ahXY|ahPolar)*
ahXY gdRefX=s minX=s maxX=s gdRefY=s minY=s maxY=s : pos
ahPolar gdRefR=s minR=s maxR=s gdRefAng=s minAng=s maxAng=s : pos
cxnLst : cxn*
cxn ang=s! : pos
${same('pos pt', 'x=s! y=s! :')}
rect l=s! t=s! r=s! b=s! :
pathLst : path>shapePath*
shapePath w=c h=c fill=none|norm|lighten|lightenLess|darken|darkenLess stroke=b extrusionOk=b : (moveTo|lnTo|arcTo|quadBezTo|cubicBezTo|close)*
${same('moveTo lnTo', ': pt')}
quadBezTo : pt pt
cubicBezTo : pt pt pt
arcTo wR=s! hR=s! stAng=s! swAng=s! :
close :
none :
change val=p! :
scrgbClr r=p! g=p! b=p! : {changes}
srgbClr val=hex! : {changes}
hslClr hue=i! sat=p! lum=p! : {changes}
sysClr val=w! lastClr=hex : {changes}
schemeClr val=bg1|tx1|bg2|tx2|accent1|accent2|accent3|accent4|accent5|accent6|hlink|folHlink|phClr|dk1|lt1|dk2|lt2! : {changes}
prstClr val=w! : {changes}
noFill :
grpFill :
solidFill : {color}?
gradFill flip=none|x|y|xy rotWithShape=b : gsLst? (lin|path)? tileRect?
gsLst : gs+
gs pos=p! : {color}
lin ang=i scaled=b :
path path=shape|circle|rect : fillToRect?
${same('fillToRect tileRect srcRect fillRect', `${SIDES} :`)}
pattFill prst=w : fgClr? bgClr?
${same('fgClr bgClr highlight clrFrom clrTo extrusionClr contourClr buClr', ': {color}')}
${same('blipFill p:blipFill', 'dpi=u rotWithShape=b : blip? srcRect? (tile|stretch)?')}
blip cstate=email|screen|print|hqprint|none : {pictureEffects} extLst?
alphaBiLevel thresh=p! :
${same('alphaCeiling alphaFloor grayscl', ':')}
alphaInv : {color}?
alphaModFix amt=p :
alphaRepl a=p! :
biLevel thresh=p! :
clrChange useA=b : clrFrom clrTo
clrRepl : {color}
duotone : {color} {color}
hsl hue=i sat=p lum=p :
lumEffect bright=p contrast=p :
tintEffect hue=i amt=p :
tile tx=c ty=c sx=p sy=p flip=none|x|y|xy algn=w :
stretch : fillRect?
ln w=c cap=rnd|sq|flat cmpd=sng|dbl|thickThin|thinThick|tri algn=ctr|in : (noFill|solidFill|gradFill|pattFill)? (prstDash|custDash)? (round|bevel>none|miter)? headEnd? tailEnd? extLst?
prstDash val=solid|dot|dash|lgDash|dashDot|lgDashDot|lgDashDotDot|sysDash|sysDot|sysDashDot|sysDashDotDot :
custDash : ds*
ds d=p! sp=p! :
round :
miter lim=p :
${same('headEnd tailEnd', 'type=none|triangle|stealth|diamond|oval|arrow w=sm|med|lg len=sm|med|lg :')}
effectLst : blur? fillOverlay? glow? innerShdw? outerShdw? prstShdw? reflection? softEdge?
blur rad=c grow=b :
fillOverlay blend=over|mult|screen|darken|lighten! : {fill}
glow rad=c : {color}
innerShdw blurRad=c dist=c dir=i : {color}
outerShdw blurRad=c ${SHADOW} : {color}
prstShdw prst=w! dist=c dir=i : {color}
reflection blurRad=c stA=p stPos=p endA=p endPos=p fadeDir=i ${SHADOW} :
softEdge rad=c! :
scene3d : camera lightRig backdrop? extLst?
camera prst=w! fov=i zoom=p : rot?
lightRig rig=w! dir=tl|t|tr|l|r|bl|b|br! : rot?
rot lat=i! lon=i! rev=i! :
sp3d z=c extrusionH=c contourW=c prstMaterial=w : bevelT? bevelB? extrusionClr? contourClr? extLst?
${same('bevelT bevelB', 'w=c h=c prst=w :')}
${same('lnRef fillRef effectRef', 'idx=u! : {color}?')}
fontRef idx=major|minor|none! : {color}?
p:txBody : bodyPr lstStyle? p+
bodyPr rot=i spcFirstLastPara=b vertOverflow=overflow|ellipsis|clip horzOverflow=overflow|clip vert=horz|vert|vert270|wordArtVert|eaVert|mongolianVert|wordArtVertRtl wrap=none|square lIns=c tIns=c rIns=c bIns=c numCol=u spcCol=c rtlCol=b fromWordArt=b anchor=t|ctr|b|just|dist anchorCtr=b forceAA=b upright=b compatLnSpc=b : prstTxWarp? (noAutofit|normAutofit|spAutoFit)? scene3d? (sp3d|flatTx)? extLst?
prstTxWarp prst=w! : avLst?
${same('noAutofit spAutoFit', ':')}
normAutofit fontScale=p lnSpcReduction=p :
flatTx z=c :
p : pPr? (r|br|fld)* endParaRPr?
r : rPr? t
br : rPr?
fld id=s! type=s : rPr? pPr? t?
t :
${same('rPr endParaRPr defRPr', CHARACTERS)}
${same('pPr defPPr lvl1pPr lvl2pPr lvl3pPr lvl4pPr lvl5pPr lvl6pPr lvl7pPr lvl8pPr lvl9pPr', PARAGRAPH)}
${same('lnSpc spcBef spcAft', ': (spcPct|spcPts)')}
spcPct val=p! :
spcPts val=i! :
${same('buClrTx buSzTx buFontTx buNone uLnTx uFillTx', ':')}
buSzPct val=p! :
buSzPts val=size! :
buAutoNum type=w! startAt=u :
buChar char=s! :
buBlip : blip
tabLst : tab*
tab pos=c algn=l|ctr|r|dec :
uFill : {fill}
${same('latin ea cs sym buFont', `${FONT} :`)}
rtl val=b :
${same('hlinkClick hlinkHover hlinkMouseOver', `${LINK} : snd? extLst?`)}
snd name=s builtIn=b :
graphic : graphicData
theme name=s : themeElements objectDefaults? extraClrSchemeLst? custClrLst? extLst?
themeElements : clrScheme fontScheme fmtScheme extLst?
clrScheme name=s! : dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink extLst?
${same('dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink', ': {color}')}
fontScheme name=s! : majorFont minorFont extLst?
${same('majorFont minorFont', ': latin ea cs font* extLst?')}
font script=s! typeface=s! :
fmtScheme name=s : fillStyleLst lnStyleLst effectStyleLst bgFillStyleLst
${same('fillStyleLst bgFillStyleLst', ': {fill} {fill} {fill} {fill}*')}
lnStyleLst : ln ln ln ln*
effectStyleLst : effectStyle effectStyle effectStyle effectStyle*
effectStyle : {effects} scene3d? sp3d?
objectDefaults : spDef>defaults? lnDef>defaults? txDef>defaults? extLst?
defaults : spPr>p:spPr bodyPr lstStyle style>p:style? extLst?
extLst : ext>extension*
p:extLst : p:ext>extension*
custClrLst : custClr*
custClr name=s : {color}
`;
