// Generates test/fixtures. Edit this script, not the files.
import { mkdirSync, writeFileSync } from 'node:fs';
import { deflateSync } from 'node:zlib';
import JSZip from 'jszip';

const out = new URL('../test/fixtures/', import.meta.url);
mkdirSync(out, { recursive: true });
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS = ['w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', 'r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', 'wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"', 'a="http://schemas.openxmlformats.org/drawingml/2006/main"', 'pic="http://schemas.openxmlformats.org/drawingml/2006/picture"', 'm="http://schemas.openxmlformats.org/officeDocument/2006/math"', 'mc="http://schemas.openxmlformats.org/markup-compatibility/2006"', 'w14="http://schemas.microsoft.com/office/word/2010/wordml"', 'wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"', 'w15="http://schemas.microsoft.com/office/word/2012/wordml"'].map((n) => `xmlns:${n}`).join(' ') + ' mc:Ignorable="w14 w15"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

function png(w, h, f) {
  const crcT = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  const crc = (b) => { let c = 0xffffffff; for (const x of b) c = crcT[(c ^ x) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const chunk = (t, d) => { const b = Buffer.concat([Buffer.from(t), d]); const l = Buffer.alloc(4); l.writeUInt32BE(d.length); const c = Buffer.alloc(4); c.writeUInt32BE(crc(b)); return Buffer.concat([l, b, c]); };
  const raw = Buffer.alloc(h * (w * 3 + 1));
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) raw.set(f(x / w, y / h), y * (w * 3 + 1) + 1 + x * 3);
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', ihdr), chunk('IDAT', deflateSync(raw)), chunk('IEND', Buffer.alloc(0))]);
}

const r = (t, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (c, pr = '') => `<w:p>${pr ? `<w:pPr>${pr}</w:pPr>` : ''}${c}</w:p>`;
const h = (n, t, id) => p(`<w:bookmarkStart w:id="${id}" w:name="_Toc${id}"/>${r(t)}<w:bookmarkEnd w:id="${id}"/>`, `<w:pStyle w:val="Heading${n}"/>`);
const li = (t, num, lvl = 0) => p(r(t), `<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${num}"/></w:numPr>`);
const fld = (code, res) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${res}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const tc = (c, w, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${pr}</w:tcPr>${c}</w:tc>`;
const picture = (id, cx, cy) => `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
const inlinePic = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1905000" cy="952500"/><wp:docPr id="1" name="Picture 1" descr="A colour gradient"/>${picture(1, 1905000, 952500)}</wp:inline></w:drawing></w:r>`;
const floatPic = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1143000" cy="762000"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="2" name="Picture 2"/>${picture(2, 1143000, 762000)}</wp:anchor></w:drawing></w:r>`;
const textBox = `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2857500" cy="571500"/><wp:docPr id="3" name="Text Box 3"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2857500" cy="571500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="BF9000"/></a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent>${p(r('Text inside a ') + r('text box', '<w:b/>'))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>`;
const mr = (t) => `<m:r><m:t>${t}</m:t></m:r>`;
const math = `<m:oMath>${mr('x=')}<m:f><m:num>${mr('-b±')}<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:sSup><m:e>${mr('b')}</m:e><m:sup>${mr('2')}</m:sup></m:sSup>${mr('-4ac')}</m:e></m:rad></m:num><m:den>${mr('2a')}</m:den></m:f></m:oMath>`;
const checkbox = `<w:sdt><w:sdtPr><w:id w:val="77"/><w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☐</w:t></w:r></w:sdtContent></w:sdt>`;
const toc = `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${p(r('Contents'), '<w:pStyle w:val="TOCHeading"/>')}${p(`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:hyperlink w:anchor="_Toc1" w:history="1">${r('Text formatting')}<w:r><w:tab/></w:r>${fld('PAGEREF _Toc1 \\h', r('1'))}</w:hyperlink>`, '<w:pStyle w:val="TOC1"/>')}${p(`<w:hyperlink w:anchor="_Toc4" w:history="1">${r('Tables')}<w:r><w:tab/></w:r>${fld('PAGEREF _Toc4 \\h', r('2'))}</w:hyperlink><w:r><w:fldChar w:fldCharType="end"/></w:r>`, '<w:pStyle w:val="TOC1"/>')}</w:sdtContent></w:sdt>`;

const body = [
  p(r('Word Reader sample'), '<w:pStyle w:val="Title"/>'),
  toc,
  h(1, 'Text formatting', 1),
  p([r('Plain, '), r('bold', '<w:b/>'), r(', '), r('italic', '<w:i/>'), r(', '), r('underlined', '<w:u w:val="single"/>'), r(', '), r('struck', '<w:strike/>'), r(', '), r('red', '<w:color w:val="C00000"/>'), r(', '), r('highlighted', '<w:highlight w:val="yellow"/>'), r(', H'), r('2', '<w:vertAlign w:val="subscript"/>'), r('O, E=mc'), r('2', '<w:vertAlign w:val="superscript"/>'), r(', '), r('small caps', '<w:smallCaps/>'), r(', '), r('Courier 14', '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="28"/>'), r(', '), r('character style', '<w:rStyle w:val="Strong"/>'), r('.')].join('')),
  p(r('A link to ') + `<w:hyperlink r:id="rIdLink" w:history="1">${r('example.com', '<w:rStyle w:val="Hyperlink"/>')}</w:hyperlink>` + r(' and a footnote') + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r>' + r('. ') + '<w:commentRangeStart w:id="0"/>' + r('This part has a comment.') + '<w:commentRangeEnd w:id="0"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>'),
  p(r('Centred paragraph'), '<w:jc w:val="center"/>'),
  p(r('Justified text with a first line indent. '.repeat(6).trim()), '<w:ind w:firstLine="720"/><w:jc w:val="both"/>'),
  p(r('A shaded paragraph'), '<w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="2F5496"/><w:bottom w:val="single" w:sz="4" w:space="4" w:color="2F5496"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="DEEAF6"/>'),
  p(r('shared border'), '<w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="2F5496"/><w:bottom w:val="single" w:sz="4" w:space="4" w:color="2F5496"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="DEEAF6"/>'),
  p(r('Item') + '<w:r><w:tab/></w:r>' + r('Centre') + '<w:r><w:tab/></w:r>' + r('19.99'), '<w:tabs><w:tab w:val="center" w:pos="4513"/><w:tab w:val="right" w:leader="dot" w:pos="9026"/></w:tabs>'),
  h(1, 'Lists', 2),
  li('First bullet', 1), li('Nested bullet', 1, 1), li('Second bullet', 1),
  li('First step', 2), li('Sub-step', 2, 1), li('Another sub-step', 2, 1), li('Second step', 2), li('Restarted list', 3),
  h(1, 'Pictures and objects', 3),
  p(r('Inline picture: ') + inlinePic),
  p(floatPic + r('This text wraps around a floating picture on the right-hand side. '.repeat(5).trim())),
  p(textBox),
  p(r('An equation: ') + math),
  p(checkbox + r(' A check box')),
  p(r('Kept ') + `<w:ins w:id="50" w:author="Sam" w:date="2026-01-02T10:00:00Z">${r('inserted ')}</w:ins><w:del w:id="51" w:author="Sam" w:date="2026-01-02T10:00:00Z"><w:r><w:delText xml:space="preserve">deleted </w:delText></w:r></w:del>` + r('text')),
  p('<w:r><w:br w:type="page"/></w:r>'),
  h(1, 'Tables', 4),
  `<w:tbl><w:tblPr><w:tblStyle w:val="Fancy"/><w:tblW w:w="9000" w:type="dxa"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[['Name', 'Role', 'City'], ['Ada', 'Engineer', 'London'], ['Lin', 'Designer', 'Penang'], ['Sam', 'Manager', 'Oslo']].map((x) => `<w:tr>${x.map((c) => tc(p(r(c)), 3000)).join('')}</w:tr>`).join('')}</w:tbl>`,
  p(''),
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/><w:tblLook w:val="0000"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${tc(p(r('Tall')), 2000, '<w:vMerge w:val="restart"/><w:shd w:val="clear" w:color="auto" w:fill="1F3864"/><w:vAlign w:val="center"/>')}${tc(p(r('Wide')), 7000, '<w:gridSpan w:val="2"/>')}</w:tr><w:tr>${tc('<w:p/>', 2000, '<w:vMerge/>')}${tc(p(r('B2')), 3000)}${tc(p(r('C2')), 4000)}</w:tr><w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>${tc(p(r('B3')), 3000)}${tc(p(r('C3')), 4000)}</w:tr></w:tbl>`,
  p(r('The end.')),
].join('');

const lvl = (i, fmt, text, font = '') => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>${font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>` : ''}</w:lvl>`;
const style = (type, id, name, inner, extra = '') => `<w:style w:type="${type}"${extra} w:styleId="${id}"><w:name w:val="${name}"/>${inner}</w:style>`;
const border = (names, c, sz = 4) => names.map((n) => `<w:${n} w:val="single" w:sz="${sz}" w:space="0" w:color="${c}"/>`).join('');
const styles = `${HEAD}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
${style('paragraph', 'Normal', 'Normal', '<w:qFormat/>', ' w:default="1"')}
${style('paragraph', 'Heading1', 'heading 1', '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="0"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="2F5496" w:themeColor="accent1" w:themeShade="BF"/><w:sz w:val="32"/></w:rPr>')}
${style('paragraph', 'Heading2', 'heading 2', '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="40" w:after="0"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:color w:val="2F5496"/><w:sz w:val="26"/></w:rPr>')}
${style('paragraph', 'Title', 'Title', '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:contextualSpacing/></w:pPr><w:rPr><w:spacing w:val="-10"/><w:sz w:val="56"/></w:rPr>')}
${style('paragraph', 'ListParagraph', 'List Paragraph', '<w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr>')}
${style('paragraph', 'TOCHeading', 'TOC Heading', '<w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="9"/></w:pPr>')}
${style('paragraph', 'TOC1', 'toc 1', '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9016"/></w:tabs><w:spacing w:after="100"/></w:pPr>')}
${style('paragraph', 'FootnoteText', 'footnote text', '<w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr>')}
${style('character', 'DefaultParagraphFont', 'Default Paragraph Font', '<w:semiHidden/>', ' w:default="1"')}
${style('character', 'Strong', 'Strong', '<w:qFormat/><w:rPr><w:b/></w:rPr>')}
${style('character', 'Hyperlink', 'Hyperlink', '<w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr>')}
${style('character', 'FootnoteReference', 'footnote reference', '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>')}
${style('character', 'CommentReference', 'annotation reference', '<w:rPr><w:sz w:val="16"/></w:rPr>')}
${style('table', 'TableNormal', 'Normal Table', '<w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>', ' w:default="1"')}
${style('table', 'TableGrid', 'Table Grid', `<w:basedOn w:val="TableNormal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders>${border(['top', 'left', 'bottom', 'right', 'insideH', 'insideV'], 'auto')}</w:tblBorders></w:tblPr>`)}
${style('table', 'Fancy', 'Grid Table 4 Accent 1', `<w:basedOn w:val="TableNormal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/><w:tblBorders>${border(['top', 'left', 'bottom', 'right', 'insideH', 'insideV'], '8EAADB')}</w:tblBorders></w:tblPr><w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:tcBorders>${border(['top', 'left', 'bottom', 'right'], '4472C4')}<w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tcBorders><w:shd w:val="clear" w:color="auto" w:fill="4472C4"/></w:tcPr></w:tblStylePr><w:tblStylePr w:type="firstCol"><w:rPr><w:b/></w:rPr></w:tblStylePr><w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/></w:tcPr></w:tblStylePr>`)}
</w:styles>`;
const theme = `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${'<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
const numbering = `${HEAD}<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${lvl(0, 'bullet', '\uf0b7', 'Symbol')}${lvl(1, 'bullet', 'o', 'Courier New')}</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>${lvl(0, 'decimal', '%1.')}${lvl(1, 'decimal', '%1.%2.')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="3"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num></w:numbering>`;
const sect = '<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/><w:footerReference w:type="default" r:id="rIdFtr"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';

async function docx(name, bodyXml, { macro = false, settings = '', extra = {} } = {}) {
  const zip = new JSZip();
  const put = (path, data) => zip.file(path, data, { createFolders: false, date: new Date('2026-01-01T00:00:00Z') });
  const parts = { styles: 'styles', theme: 'theme', numbering: 'numbering', settings: 'settings', footnotes: 'footnotes', comments: 'comments', header1: 'header', footer1: 'footer' };
  const ct = (n) => (n === 'theme' ? 'application/vnd.openxmlformats-officedocument.theme+xml' : `${WML}.${n}+xml`);
  const main = macro ? 'application/vnd.ms-word.document.macroEnabled.main+xml' : `${WML}.document.main+xml`;
  put('[Content_Types].xml', `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${macro ? '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' : ''}<Override PartName="/word/document.xml" ContentType="${main}"/>${Object.entries(parts).map(([f, t]) => `<Override PartName="/word/${f}.xml" ContentType="${ct(t)}"/>`).join('')}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);
  put('_rels/.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`);
  put('docProps/core.xml', `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${name}</dc:title><dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:modified></cp:coreProperties>`);
  put('word/document.xml', `${HEAD}<w:document ${NS}><w:body>${bodyXml}${sect}</w:body></w:document>`);
  const ids = { header1: 'rIdHdr', footer1: 'rIdFtr' };
  put('word/_rels/document.xml.rels', `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${Object.entries(parts).map(([f, t], i) => `<Relationship Id="${ids[f] ?? `rId${i + 1}`}" Type="${REL}/${t}" Target="${f}.xml"/>`).join('')}<Relationship Id="rIdImg" Type="${REL}/image" Target="media/image1.png"/><Relationship Id="rIdLink" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/>${macro ? '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>' : ''}</Relationships>`);
  put('word/styles.xml', styles);
  put('word/theme.xml', theme);
  put('word/numbering.xml', numbering);
  put('word/settings.xml', `${HEAD}<w:settings ${NS}>${settings}<w:defaultTabStop w:val="720"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  put('word/footnotes.xml', `${HEAD}<w:footnotes ${NS}><w:footnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="2">${p('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' + r(' A footnote with '), '<w:pStyle w:val="FootnoteText"/>').replace('</w:p>', `${r('bold', '<w:b/>')}${r(' text.')}</w:p>`)}</w:footnote></w:footnotes>`);
  put('word/comments.xml', `${HEAD}<w:comments ${NS}><w:comment w:id="0" w:author="Sam" w:date="2026-01-02T10:00:00Z" w:initials="S">${p(r('Please check this sentence.'))}</w:comment></w:comments>`);
  put('word/header1.xml', `${HEAD}<w:hdr ${NS}>${p(r('Sample header'), '<w:jc w:val="right"/>')}</w:hdr>`);
  put('word/footer1.xml', `${HEAD}<w:ftr ${NS}>${p(r('Page ') + fld('PAGE', r('1')), '<w:jc w:val="center"/>')}</w:ftr>`);
  put('word/media/image1.png', png(200, 100, (x, y) => [Math.round(255 * x), Math.round(160 * y + 60), Math.round(220 * (1 - x))]));
  for (const [k, v] of Object.entries(extra)) put(k, v);
  writeFileSync(new URL(name, out), await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

await docx('sample.docx', body);
await docx('simple.docx', p(r('Hello world')) + p(r('Second paragraph')));
await docx('macros.docm', p(r('This document has macros')), { macro: true, extra: { 'word/vbaProject.bin': Buffer.from('fake vba project, only compared byte for byte') } });
await docx('protected.docx', p(r('Read only')), { settings: '<w:documentProtection w:edit="readOnly" w:enforcement="1"/>' });
writeFileSync(new URL('empty.docx', out), '');
