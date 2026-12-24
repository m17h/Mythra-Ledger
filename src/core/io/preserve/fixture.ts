/**
 * Test helper: a hand-built .xlsx/.xlsm holding one of everything the model has no feature for, as
 * Excel writes it (trimmed), and a checker for what makes Excel "repair" a package. Not part of
 * the app.
 */
import { fileError } from '../fileErrors'
import JSZip from 'jszip'
import { SHEET_ORDER, WORKBOOK_ORDER } from './claims'
import { elementsOf, local, parseEl, sliceKids, walk } from './xml'

const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const MS = 'http://schemas.microsoft.com/office'
const SS = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aN1sAAAAASUVORK5CYII='

export const VBA_BYTES = Uint8Array.from({ length: 4000 }, (_, i) => (i * 73 + (i >> 3)) & 255)
export const PRINTER_BYTES = Uint8Array.from({ length: 300 }, (_, i) => (i * 7) & 255)
export const THREAD = '{11111111-2222-3333-4444-555555555555}'
export const PERSON = '{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}'
export const X14_RULE = '{00000000-000E-0000-0000-000001000000}'

const rels = (list: [id: string, type: string, target: string, external?: boolean][]) =>
  `${H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, t, target, ext]) => `<Relationship Id="${id}" Type="${t.startsWith('http') ? t : `${R}/${t}`}" Target="${target}"${ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`

const pos = (tag: string, col: number, row: number) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`
const anchor = (r0: number, r1: number, body: string, c0 = 8, c1 = 10) => `<xdr:twoCellAnchor>${pos('from', c0, r0)}${pos('to', c1, r1)}${body}<xdr:clientData/></xdr:twoCellAnchor>`
const shape = (id: number, name: string, extra = '', textlink = '') => `<xdr:sp macro=""${` textlink="${textlink}"`}><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr${extra}/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${name} text</a:t></a:r></a:p></xdr:txBody></xdr:sp>`
const frame = (id: number, name: string, uri: string, body: string) => `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${uri}">${body}</a:graphicData></a:graphic></xdr:graphicFrame>`

const DRAWING = `${H}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">${[
  anchor(1, 4, shape(2, 'Back Shape')),
  anchor(5, 8, `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Logo" descr="Company logo"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${R}" r:embed="rId1"><a:lum bright="20000"/></a:blip><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm rot="900000"><a:off x="1" y="1"/><a:ext cx="100" cy="100"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`),
  anchor(9, 20, frame(4, 'Sales Chart', C, `<c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rId2"/>`)),
  anchor(21, 24, shape(5, 'Text Box 1', ' txBox="1"', 'Data!$A$5')),
  anchor(25, 28, frame(6, 'Diagram 1', 'http://schemas.openxmlformats.org/drawingml/2006/diagram', `<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:r="${R}" r:dm="rId3" r:lo="rId3" r:qs="rId3" r:cs="rId3"/>`)),
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:sle15="${MS}/drawing/2012/slicer" Requires="sle15">${anchor(29, 34, frame(7, 'Region', `${MS}/drawing/2010/slicer`, `<sle:slicer xmlns:sle="${MS}/drawing/2010/slicer" name="Region"/>`))}</mc:Choice><mc:Fallback>${anchor(29, 34, shape(0, ''))}</mc:Fallback></mc:AlternateContent>`,
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:cx1="${MS}/drawing/2015/9/8/chartex" Requires="cx1">${anchor(35, 45, frame(8, 'Waterfall', `${MS}/drawing/2014/chartex`, `<cx:chart xmlns:cx="${MS}/drawing/2014/chartex" xmlns:r="${R}" r:id="rId4"/>`))}</mc:Choice><mc:Fallback>${anchor(35, 45, shape(0, ''))}</mc:Fallback></mc:AlternateContent>`,
  anchor(46, 48, `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="9" name="Metafile"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${R}" r:embed="rId5"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`),
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:a14="${MS}/drawing/2010/main" Requires="a14">${anchor(49, 50, `<xdr:sp macro="[0]!Button1_Click" textlink=""><xdr:nvSpPr><xdr:cNvPr id="1025" name="Check Box 1" hidden="1"><a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt spid="_x0000_s1025"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>`)}</mc:Choice><mc:Fallback/></mc:AlternateContent>`
].join('')}</xdr:wsDr>`

const CHART = `${H}<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}"><c:date1904 val="0"/><c:style val="26"/><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Amount</c:v></c:pt></c:strCache></c:strRef></c:tx><c:invertIfNegative val="0"/><c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="1"/><c:dispEq val="0"/></c:trendline><c:errBars><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="0"/><c:val val="5"/></c:errBars><c:cat><c:strRef><c:f>Data!$A$2:$A$6</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$6</c:f></c:numRef></c:val></c:ser><c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:logBase val="10"/><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`

const VML = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"/><v:shape id="_x0000_s1025" type="#_x0000_t201" style='position:absolute;margin-left:10pt;width:60pt'><v:textbox><div>Check<br></div></v:textbox><x:ClientData ObjectType="Checkbox"><x:Anchor>8, 0, 49, 0, 10, 0, 50, 0</x:Anchor><x:FmlaMacro>[0]!Button1_Click</x:FmlaMacro><x:FmlaLink>$A$5</x:FmlaLink></x:ClientData></v:shape><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/><v:shape id="_x0000_s1026" type="#_x0000_t202" style='position:absolute;width:250pt;height:80pt;visibility:visible' fillcolor="#ff0000"><x:ClientData ObjectType="Note"><x:Anchor>3, 15, 2, 2, 7, 15, 8, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>2</x:Row><x:Column>2</x:Column><x:Visible/></x:ClientData></v:shape><v:shape id="_x0000_s1027" type="#_x0000_t202" style='position:absolute;width:100pt;height:80pt;visibility:hidden'><x:ClientData ObjectType="Note"><x:Anchor>3, 15, 3, 2, 5, 15, 8, 4</x:Anchor><x:Row>3</x:Row><x:Column>2</x:Column></x:ClientData></v:shape></xml>`

const SHEET1 = `${H}<worksheet xmlns="${M}" xmlns:r="${R}" xmlns:mc="${MC}" mc:Ignorable="x14ac" xmlns:x14="${X14}" xmlns:x14ac="${X14}/ac"><sheetPr codeName="Sheet1" filterMode="0"><tabColor theme="5" tint="0.4"/><outlinePr summaryBelow="0"/></sheetPr><dimension ref="A1:C8"/><sheetViews><sheetView tabSelected="1" view="pageBreakPreview" zoomScale="90" zoomScaleNormal="100" zoomScaleSheetLayoutView="80" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B5" sqref="B5"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols><col min="1" max="1" width="20" customWidth="1" style="2"/></cols><sheetData>` +
  `<row r="1" s="2" customFormat="1"><c r="A1" s="2" t="s"><v>0</v></c><c r="B1" s="3" t="s"><v>1</v></c><c r="C1" s="2" t="s"><v>8</v></c></row>` +
  ['North', 'South', 'East', 'West', 'Mid'].map((_, i) => `<row r="${i + 2}"><c r="A${i + 2}" t="s"><v>${i + 2}</v></c><c r="B${i + 2}" s="4"><v>${(i + 1) * 10}</v></c><c r="C${i + 2}"><f>B${i + 2}*2</f><v>${(i + 1) * 20}</v></c></row>`).join('') +
  `<row r="7"><c r="A7" t="s"><v>7</v></c><c r="B7" t="inlineStr"><is><r><rPr><i/><sz val="11"/><rFont val="Calibri"/></rPr><t xml:space="preserve">inline </t></r><r><t>rich</t></r></is></c><c r="C7"><f>[1]Sheet1!A1+1</f><v>43</v></c></row><row r="8"><c r="B8"><f>SUM(B2:B6)</f><v>150</v></c></row></sheetData>` +
  `<sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0"/><protectedRanges><protectedRange sqref="B2:B6" name="Amounts"/></protectedRanges><scenarios current="0"><scenario name="Best" count="1"><inputCells r="B2" val="99"/></scenario></scenarios>` +
  `<autoFilter ref="A1:C6"><filterColumn colId="1"><colorFilter dxfId="1"/></filterColumn></autoFilter>` +
  `<customSheetViews><customSheetView guid="{99999999-0000-0000-0000-000000000001}" scale="70"><pageMargins left="9" right="9" top="9" bottom="9" header="9" footer="9"/><pageSetup orientation="landscape"/></customSheetView></customSheetViews>` +
  `<conditionalFormatting sqref="B2:B6"><cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>$C$2</formula></cfRule><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color theme="4"/></dataBar><extLst><ext xmlns:x14="${X14}" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${X14_RULE}</x14:id></ext></extLst></cfRule></conditionalFormatting>` +
  `<conditionalFormatting sqref="C2:C6"><cfRule type="timePeriod" dxfId="1" priority="3" timePeriod="lastWeek"><formula>AND(TODAY()-C2&gt;1)</formula></cfRule></conditionalFormatting>` +
  `<dataValidations count="1"><dataValidation type="whole" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B6"><formula1>1</formula1><formula2>100</formula2></dataValidation></dataValidations>` +
  `<hyperlinks><hyperlink ref="A2" r:id="rIdLink" location="Sheet2!B3" tooltip="Other book"/></hyperlinks>` +
  `<printOptions horizontalCentered="1"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait" errors="blank" r:id="rIdPrinter"/><headerFooter><oddHeader>&amp;L&amp;G</oddHeader></headerFooter>` +
  `<customProperties><customPr name="Tag" r:id="rIdCustom"/></customProperties><cellWatches><cellWatch r="C5"/></cellWatches><ignoredErrors><ignoredError sqref="B2:B6 C3" numberStoredAsText="1"/></ignoredErrors>` +
  `<drawing r:id="rIdDrawing"/><legacyDrawing r:id="rIdVml"/><legacyDrawingHF r:id="rIdHF"/><picture r:id="rIdBack"/>` +
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14"><controls><mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14"><control shapeId="1025" r:id="rIdCtrl" name="Check Box 1"><controlPr defaultSize="0" macro="[0]!Button1_Click"><anchor moveWithCells="1"><from><xdr:col xmlns:xdr="${XDR}">8</xdr:col><xdr:colOff xmlns:xdr="${XDR}">0</xdr:colOff><xdr:row xmlns:xdr="${XDR}">49</xdr:row><xdr:rowOff xmlns:xdr="${XDR}">0</xdr:rowOff></from><to><xdr:col xmlns:xdr="${XDR}">10</xdr:col><xdr:colOff xmlns:xdr="${XDR}">0</xdr:colOff><xdr:row xmlns:xdr="${XDR}">50</xdr:row><xdr:rowOff xmlns:xdr="${XDR}">0</xdr:rowOff></to></anchor></controlPr></control></mc:Choice></mc:AlternateContent></controls></mc:Choice></mc:AlternateContent>` +
  `<tableParts count="1"><tablePart r:id="rIdTable"/></tableParts>` +
  `<extLst><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="dataBar" id="${X14_RULE}"><x14:dataBar minLength="0" maxLength="100" border="1"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor theme="4"/></x14:dataBar></x14:cfRule><xm:sqref>B2:B6</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>` +
  `<ext xmlns:x14="${X14}" uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1" xmlns:xm="${XM}"><x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>C2:C6</xm:sqref></x14:dataValidation></x14:dataValidations></ext>` +
  `<ext xmlns:x14="${X14}" uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"><x14:slicerList><x14:slicer r:id="rIdSlicer"/></x14:slicerList></ext></extLst></worksheet>`

const LISTS = `${H}<worksheet xmlns="${M}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData>${['x', 'y', 'z'].map((v, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="str"><v>${v}</v></c></row>`).join('')}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`
const REPORT = `${H}<worksheet xmlns="${M}" xmlns:r="${R}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData><row r="3"><c r="A3" s="5" t="inlineStr"><is><t>Row Labels</t></is></c><c r="B3" t="inlineStr"><is><t>Sum of Amount</t></is></c></row><row r="4"><c r="A4" t="inlineStr"><is><t>North</t></is></c><c r="B4"><v>10</v></c></row><row r="5"><c r="A5" t="inlineStr"><is><t>Grand Total</t></is></c><c r="B5"><v>10</v></c></row></sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`

const SST = `${H}<sst xmlns="${M}" count="9" uniqueCount="9"><si><t>Region</t></si><si><t>Amount</t></si><si><t>North</t></si><si><t>South</t></si><si><t>East</t></si><si><t>West</t></si><si><t>Mid</t></si><si><r><rPr><b/><sz val="11"/><color theme="4"/><rFont val="Calibri"/><family val="2"/><scheme val="minor"/></rPr><t xml:space="preserve">bold </t></r><r><rPr><sz val="11"/><color rgb="FFFF0000"/><rFont val="Calibri"/></rPr><t>red</t></r></si><si><t>Double</t></si></sst>`

const STYLES = `${H}<styleSheet xmlns="${M}" xmlns:mc="${MC}" mc:Ignorable="x14ac" xmlns:x14ac="${X14}/ac"><numFmts count="1"><numFmt numFmtId="170" formatCode="0.000&quot; u&quot;"/></numFmts>` +
  `<fonts count="3" x14ac:knownFonts="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font><font><b/><sz val="11"/><color theme="0"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font><font><sz val="11"/><color rgb="FF006100"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>` +
  `<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor theme="4" tint="-0.249977111117893"/><bgColor indexed="64"/></patternFill></fill><fill><gradientFill degree="90"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color theme="4"/></stop></gradientFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/></patternFill></fill></fills>` +
  `<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color theme="4"/></bottom><diagonal/></border></borders>` +
  `<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="2" fillId="4" borderId="0" applyNumberFormat="0" applyBorder="0"/></cellStyleXfs>` +
  `<cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="170" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/><xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="4" borderId="0" xfId="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" pivotButton="1"/></cellXfs>` +
  `<cellStyles count="2"><cellStyle name="Good" xfId="1" builtinId="26"/><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
  `<dxfs count="3"><dxf><font><color theme="9"/></font><fill><patternFill><bgColor theme="9" tint="0.8"/></patternFill></fill></dxf><dxf><fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf><dxf><font><b/><color rgb="FF112233"/></font></dxf></dxfs>` +
  `<tableStyles count="1" defaultTableStyle="House" defaultPivotStyle="PivotStyleLight16"><tableStyle name="House" pivot="0" count="1"><tableStyleElement type="headerRow" dxfId="2"/></tableStyle></tableStyles><colors><mruColors><color rgb="FF123456"/></mruColors></colors></styleSheet>`

const THEME = (base: string) => base.replace('<a:srgbClr val="4F81BD"/>', '<a:srgbClr val="AA1177"/>').replace(/name="Office Theme"/, 'name="House Theme"')

const pivotDef = `<pivotTableDefinition xmlns="${M}" name="PivotTable1" cacheId="13" applyNumberFormats="0" dataCaption="Values" updatedVersion="6" createdVersion="6" outline="1"><location ref="A3:B5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="2"><pivotField axis="axisRow" showAll="0"><items count="2"><item x="0"/><item t="default"/></items></pivotField><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><dataFields count="1"><dataField name="Sum of Amount" fld="1"/></dataFields><formats count="1"><format dxfId="2"><pivotArea type="all" dataOnly="0" outline="0" fieldPosition="0"/></format></formats></pivotTableDefinition>`

export interface FixtureOptions {
  /** With a VBA project and macro content types. */
  macros?: boolean
  template?: boolean
  /** Change or remove parts before zipping. */
  edit?: (files: Record<string, string | Uint8Array>) => void
}

export async function everythingFile(themeXml: string, opts: FixtureOptions = {}): Promise<Uint8Array> {
  const files: Record<string, string | Uint8Array> = {
    '_rels/.rels': rels([['rId1', 'officeDocument', 'xl/workbook.xml'], ['rId2', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml'], ['rId3', 'extended-properties', 'docProps/app.xml'], ['rId4', 'custom-properties', 'docProps/custom.xml'], ['rId5', `${MS}/2007/relationships/ui/extensibility`, 'customUI/customUI14.xml']]),
    'docProps/core.xml': `${H}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Everything</dc:title><dc:subject>Fidelity</dc:subject><dc:creator>Someone</dc:creator><cp:keywords>a, b</cp:keywords><dcterms:created xsi:type="dcterms:W3CDTF">2001-02-03T04:05:06Z</dcterms:created></cp:coreProperties>`,
    'docProps/app.xml': `${H}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application><Manager>Boss</Manager><Company>ACME &amp; Co</Company></Properties>`,
    'docProps/custom.xml': `${H}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Project"><vt:lpwstr>Apollo</vt:lpwstr></property></Properties>`,
    'customUI/customUI14.xml': `<customUI xmlns="${MS}/2009/07/customui"><ribbon/></customUI>`,
    'xl/workbook.xml': `${H}<workbook xmlns="${M}" xmlns:r="${R}" xmlns:mc="${MC}" mc:Ignorable="x15" xmlns:x15="${MS}/spreadsheetml/2010/11/main"><fileVersion appName="xl"/><workbookPr codeName="ThisWorkbook" defaultThemeVersion="166925"/><workbookProtection lockStructure="1"/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="20000" windowHeight="10000" tabRatio="700" activeTab="1"/></bookViews><sheets><sheet name="Data" sheetId="3" r:id="rId1"/><sheet name="Lists" sheetId="5" r:id="rId2"/><sheet name="Chart1" sheetId="7" r:id="rId3"/><sheet name="Report" sheetId="9" r:id="rId4"/></sheets><externalReferences><externalReference r:id="rId10"/></externalReferences><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$C$6</definedName><definedName name="_xlnm.Criteria" localSheetId="3">Report!$D$1:$D$2</definedName><definedName name="Ext">[1]Sheet1!$A$1</definedName><definedName name="Hid" hidden="1">Data!$B$2</definedName><definedName name="Loc" localSheetId="3">Report!$A$3</definedName></definedNames><calcPr calcId="191029" refMode="R1C1"/><customWorkbookViews><customWorkbookView name="Mine" guid="{99999999-0000-0000-0000-000000000001}" xWindow="0" yWindow="0" windowWidth="1" windowHeight="1" activeSheetId="3"/></customWorkbookViews><pivotCaches><pivotCache cacheId="13" r:id="rId11"/></pivotCaches><extLst><ext xmlns:x14="${X14}" uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}"><x14:slicerCaches><x14:slicerCache r:id="rId12"/></x14:slicerCaches></ext></extLst></workbook>`,
    'xl/_rels/workbook.xml.rels': rels([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'worksheet', 'worksheets/sheet2.xml'], ['rId3', 'chartsheet', 'chartsheets/sheet1.xml'], ['rId4', 'worksheet', 'worksheets/sheet3.xml'], ['rId5', 'theme', 'theme/theme1.xml'], ['rId6', 'styles', 'styles.xml'], ['rId7', 'sharedStrings', 'sharedStrings.xml'], ['rId10', 'externalLink', 'externalLinks/externalLink1.xml'], ['rId11', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml'], ['rId12', `${MS}/2007/relationships/slicerCache`, 'slicerCaches/slicerCache1.xml'], ['rId13', `${MS}/2017/10/relationships/person`, 'persons/person.xml'], ['rId14', 'connections', 'connections.xml'], ['rId15', 'customXml', '../customXml/item1.xml'], ...(opts.macros ? [['rId16', `${MS}/2006/relationships/vbaProject`, 'vbaProject.bin'] as [string, string, string]] : [])]),
    'xl/theme/theme1.xml': THEME(themeXml),
    'xl/styles.xml': STYLES,
    'xl/sharedStrings.xml': SST,
    'xl/worksheets/sheet1.xml': SHEET1,
    'xl/worksheets/_rels/sheet1.xml.rels': rels([['rIdLink', 'hyperlink', 'other.xlsx', true], ['rIdPrinter', 'printerSettings', '../printerSettings/printerSettings1.bin'], ['rIdCustom', 'customProperty', '../customProperty1.bin'], ['rIdDrawing', 'drawing', '../drawings/drawing1.xml'], ['rIdVml', 'vmlDrawing', '../drawings/vmlDrawing1.vml'], ['rIdHF', 'vmlDrawing', '../drawings/vmlDrawing2.vml'], ['rIdBack', 'image', '../media/image3.png'], ['rIdCtrl', 'ctrlProp', '../ctrlProps/ctrlProp1.xml'], ['rIdTable', 'table', '../tables/table1.xml'], ['rIdSlicer', `${MS}/2007/relationships/slicer`, '../slicers/slicer1.xml'], ['rIdComments', 'comments', '../comments1.xml'], ['rIdThreads', `${MS}/2017/10/relationships/threadedComment`, '../threadedComments/threadedComment1.xml']]),
    'xl/worksheets/sheet2.xml': LISTS,
    'xl/worksheets/sheet3.xml': REPORT,
    'xl/worksheets/_rels/sheet3.xml.rels': rels([['rId1', 'pivotTable', '../pivotTables/pivotTable1.xml']]),
    'xl/chartsheets/sheet1.xml': `${H}<chartsheet xmlns="${M}" xmlns:r="${R}"><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
    'xl/chartsheets/_rels/sheet1.xml.rels': rels([['rId1', 'drawing', '../drawings/drawing2.xml']]),
    'xl/drawings/drawing1.xml': DRAWING,
    'xl/drawings/_rels/drawing1.xml.rels': rels([['rId1', 'image', '../media/image1.png'], ['rId2', 'chart', '../charts/chart1.xml'], ['rId3', 'diagramData', '../diagrams/data1.xml'], ['rId4', `${MS}/2014/relationships/chartEx`, '../charts/chartEx1.xml'], ['rId5', 'image', '../media/image2.emf']]),
    'xl/drawings/drawing2.xml': `${H}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/>${frame(2, 'Chart 1', C, `<c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rId1"/>`)}<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
    'xl/drawings/_rels/drawing2.xml.rels': rels([['rId1', 'chart', '../charts/chart2.xml']]),
    'xl/drawings/vmlDrawing1.vml': VML,
    'xl/drawings/vmlDrawing2.vml': VML.replace(/_x0000_s10/g, '_x0000_s20').replace('data="1"', 'data="2"').replace(/<v:shape id="_x0000_s2026"[\s\S]*<\/v:shape>/, '').replace(/id="(_x0000_s\d+)"/, 'id="LG" o:spid="$1"'),
    'xl/charts/chart1.xml': CHART,
    'xl/charts/_rels/chart1.xml.rels': rels([['rId1', `${MS}/2011/relationships/chartStyle`, 'style1.xml']]),
    'xl/charts/style1.xml': `<cs:chartStyle xmlns:cs="${MS}/drawing/2012/chartStyle" id="201"/>`,
    'xl/charts/chart2.xml': CHART,
    'xl/charts/chartEx1.xml': `${H}<cx:chartSpace xmlns:cx="${MS}/drawing/2014/chartex"><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f>Data!$B$2:$B$6</cx:f></cx:numDim></cx:data></cx:chartData></cx:chartSpace>`,
    'xl/diagrams/data1.xml': '<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"/>',
    'xl/media/image1.png': Uint8Array.from(atob(PNG), (c) => c.charCodeAt(0)),
    'xl/media/image2.emf': new Uint8Array([1, 0, 0, 0, 9]),
    'xl/media/image3.png': Uint8Array.from(atob(PNG), (c) => c.charCodeAt(0)),
    'xl/ctrlProps/ctrlProp1.xml': `${H}<formControlPr xmlns="${X14}" objectType="CheckBox" fmlaLink="$A$5" fmlaMacro="[0]!Button1_Click" lockText="1"/>`,
    'xl/printerSettings/printerSettings1.bin': PRINTER_BYTES,
    'xl/customProperty1.bin': new Uint8Array([65, 0, 66, 0]),
    'xl/tables/table1.xml': `${H}<table xmlns="${M}" id="4" name="Sales" displayName="Sales" ref="E1:F3" tableType="queryTable" totalsRowShown="0" headerRowDxfId="2"><autoFilter ref="E1:F3"/><tableColumns count="2"><tableColumn id="1" name="K" queryTableFieldId="1" dataDxfId="1"/><tableColumn id="3" name="V" queryTableFieldId="2"/></tableColumns><tableStyleInfo name="House" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`,
    'xl/tables/_rels/table1.xml.rels': rels([['rId1', 'queryTable', '../queryTables/queryTable1.xml']]),
    'xl/queryTables/queryTable1.xml': `${H}<queryTable xmlns="${M}" name="ExternalData_1" connectionId="1"/>`,
    'xl/slicers/slicer1.xml': `${H}<slicers xmlns="${X14}"><slicer name="Region" cache="Slicer_Region" caption="Region" rowHeight="241300"/></slicers>`,
    'xl/slicerCaches/slicerCache1.xml': `${H}<slicerCacheDefinition xmlns="${X14}" name="Slicer_Region" sourceName="Region"><pivotTables><pivotTable tabId="9" name="PivotTable1"/></pivotTables><data><tabular pivotCacheId="13"><items count="1"><i x="0" s="1"/></items></tabular></data></slicerCacheDefinition>`,
    'xl/pivotTables/pivotTable1.xml': H + pivotDef,
    'xl/pivotTables/_rels/pivotTable1.xml.rels': rels([['rId1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml']]),
    'xl/pivotCache/pivotCacheDefinition1.xml': `${H}<pivotCacheDefinition xmlns="${M}" xmlns:r="${R}" r:id="rId1" refreshedBy="x" recordCount="5"><cacheSource type="worksheet"><worksheetSource ref="A1:B6" sheet="Data"/></cacheSource><cacheFields count="2"><cacheField name="Region" numFmtId="0"><sharedItems/></cacheField><cacheField name="Amount" numFmtId="0"><sharedItems/></cacheField></cacheFields></pivotCacheDefinition>`,
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': rels([['rId1', 'pivotCacheRecords', 'pivotCacheRecords1.xml']]),
    'xl/pivotCache/pivotCacheRecords1.xml': `${H}<pivotCacheRecords xmlns="${M}" count="0"/>`,
    'xl/comments1.xml': `${H}<comments xmlns="${M}" xmlns:mc="${MC}" mc:Ignorable="xr" xmlns:xr="${MS}/spreadsheetml/2014/revision"><authors><author>Ann</author><author>tc=${THREAD}</author></authors><commentList><comment ref="C3" authorId="0"><text><r><rPr><b/><sz val="9"/><rFont val="Tahoma"/></rPr><t>Ann:</t></r><r><rPr><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve"> look</t></r></text></comment><comment ref="C4" authorId="1" xr:uid="${THREAD}"><text><t>[Threaded comment] hello</t></text></comment></commentList></comments>`,
    'xl/threadedComments/threadedComment1.xml': `${H}<ThreadedComments xmlns="${MS}/spreadsheetml/2018/threadedcomments"><threadedComment ref="C4" dT="2024-01-01T00:00:00.00" personId="${PERSON}" id="${THREAD}"><text>hello</text></threadedComment><threadedComment ref="C4" dT="2024-01-02T00:00:00.00" personId="${PERSON}" id="{11111111-2222-3333-4444-666666666666}" parentId="${THREAD}"><text>reply</text></threadedComment></ThreadedComments>`,
    'xl/persons/person.xml': `${H}<personList xmlns="${MS}/spreadsheetml/2018/threadedcomments"><person displayName="Ann" id="${PERSON}" userId="ann" providerId="None"/></personList>`,
    'xl/externalLinks/externalLink1.xml': `${H}<externalLink xmlns="${M}"><externalBook xmlns:r="${R}" r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>42</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`,
    'xl/externalLinks/_rels/externalLink1.xml.rels': rels([['rId1', 'externalLinkPath', 'file:///C:\\data\\other.xlsx', true]]),
    'xl/connections.xml': `${H}<connections xmlns="${M}"><connection id="1" name="Query" type="5" refreshedVersion="6"/></connections>`,
    'customXml/item1.xml': '<DataMashup xmlns="http://schemas.microsoft.com/DataMashup">AAAA</DataMashup>',
    'customXml/_rels/item1.xml.rels': rels([['rId1', 'customXmlProps', 'itemProps1.xml']]),
    'customXml/itemProps1.xml': `<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{0}"/>`
  }
  if (opts.macros) files['xl/vbaProject.bin'] = VBA_BYTES
  opts.edit?.(files)
  const main = opts.template ? (opts.macros ? 'application/vnd.ms-excel.template.macroEnabled.main+xml' : `${SS}.template.main+xml`) : opts.macros ? 'application/vnd.ms-excel.sheet.macroEnabled.main+xml' : `${SS}.sheet.main+xml`
  const over: [RegExp, string][] = [
    [/^xl\/workbook\.xml$/, main], [/^xl\/worksheets\/sheet/, `${SS}.worksheet+xml`], [/^xl\/chartsheets\/sheet/, `${SS}.chartsheet+xml`], [/^xl\/styles/, `${SS}.styles+xml`], [/^xl\/sharedStrings/, `${SS}.sharedStrings+xml`],
    [/^xl\/theme/, 'application/vnd.openxmlformats-officedocument.theme+xml'], [/^xl\/drawings\/drawing/, 'application/vnd.openxmlformats-officedocument.drawing+xml'], [/^xl\/charts\/chart\d/, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'], [/^xl\/charts\/chartEx/, 'application/vnd.ms-office.chartex+xml'], [/^xl\/charts\/style/, 'application/vnd.ms-office.chartstyle+xml'],
    [/^xl\/tables\//, `${SS}.table+xml`], [/^xl\/queryTables\//, `${SS}.queryTable+xml`], [/^xl\/pivotTables\//, `${SS}.pivotTable+xml`], [/^xl\/pivotCache\/pivotCacheDef/, `${SS}.pivotCacheDefinition+xml`], [/^xl\/pivotCache\/pivotCacheRec/, `${SS}.pivotCacheRecords+xml`],
    [/^xl\/slicers\//, 'application/vnd.ms-excel.slicer+xml'], [/^xl\/slicerCaches\//, 'application/vnd.ms-excel.slicerCache+xml'], [/^xl\/comments/, `${SS}.comments+xml`], [/^xl\/threadedComments/, 'application/vnd.ms-excel.threadedcomments+xml'], [/^xl\/persons/, 'application/vnd.ms-excel.person+xml'],
    [/^xl\/externalLinks/, `${SS}.externalLink+xml`], [/^xl\/connections/, `${SS}.connections+xml`], [/^xl\/ctrlProps/, 'application/vnd.ms-excel.controlproperties+xml'], [/^xl\/diagrams\/data/, 'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml'],
    [/^docProps\/core/, 'application/vnd.openxmlformats-package.core-properties+xml'], [/^docProps\/app/, 'application/vnd.openxmlformats-officedocument.extended-properties+xml'], [/^docProps\/custom/, 'application/vnd.openxmlformats-officedocument.custom-properties+xml'], [/^customXml\/itemProps/, 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml']
  ]
  files['[Content_Types].xml'] = `${H}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="emf" ContentType="image/x-emf"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>${opts.macros ? '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>' : ''}${Object.keys(files).filter((n) => !n.endsWith('.rels')).flatMap((n) => { const t = over.find(([re]) => re.test(n)); return t ? [`<Override PartName="/${n}" ContentType="${t[1]}"/>`] : [] }).join('')}</Types>`
  return zipFiles(files)
}

export async function zipFiles(files: Record<string, string | Uint8Array>): Promise<Uint8Array> {
  const zip = new JSZip()
  for (const [n, d] of Object.entries(files)) zip.file(n, d)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

/** A saved package, opened for inspection. */
/** The file in the "Strict Open XML" format, as Excel writes that. */
export async function toStrict(data: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data)
  for (const [name, f] of Object.entries(zip.files)) if (/\.(xml|rels|vml)$/.test(name)) zip.file(name, (await f.async('string'))
    .replace(/(=")http:\/\/schemas\.openxmlformats\.org\/(spreadsheetml|officeDocument|drawingml)\/2006\/([^"]*)/g, (_m, q: string, area: string, rest: string) => `${q}http://purl.oclc.org/ooxml/${area}/${rest.replace('extended-properties', 'extendedProperties').replace('custom-properties', 'customProperties')}`)
    .replace(/(<a:(?:tint|shade|lumMod|lumOff|satMod|alpha) val=")(\d+)"/g, (_m, a: string, n: string) => `${a}${Number(n) / 1000}%"`)
    .replace(/(<c:gapWidth val=")(\d+)"/g, '$1$2%"')
    .replace('<workbook ', '<workbook conformance="strict" '))
  return zip.generateAsync({ type: 'uint8array' })
}

export class Package {
  constructor(readonly text: Map<string, string>, readonly bytes: Map<string, Uint8Array>) {}
  static async open(data: Uint8Array): Promise<Package> {
    const zip = await JSZip.loadAsync(data)
    const text = new Map<string, string>(), bytes = new Map<string, Uint8Array>()
    for (const f of Object.values(zip.files)) if (!f.dir) {
      const b = await f.async('uint8array')
      bytes.set(f.name, b)
      if (/\.(xml|rels|vml)$/.test(f.name)) text.set(f.name, new TextDecoder().decode(b))
    }
    return new Package(text, bytes)
  }
  rels(part: string): { id: string; type: string; target: string; part?: string }[] {
    const xml = this.text.get(part.replace(/([^/]*)$/, '_rels/$1.rels'))
    if (!xml) return []
    return elementsOf(parseEl(xml)).map((r) => ({ id: r.attrs.Id, type: r.attrs.Type.slice(r.attrs.Type.lastIndexOf('/') + 1), target: r.attrs.Target, part: r.attrs.TargetMode === 'External' ? undefined : resolve(part, r.attrs.Target) }))
  }
  /** The parts related to `part` by a relationship of the kind. */
  related(part: string, type: string): string[] { return this.rels(part).filter((r) => r.type === type && r.part).map((r) => r.part!) }
  /** Worksheet part of a tab. */
  sheetPart(name: string): string {
    const el = elementsOf(elementsOf(parseEl(this.text.get('xl/workbook.xml')!)).find((e) => e.name === 'sheets')).find((s) => s.attrs.name === name)
    return this.rels('xl/workbook.xml').find((r) => r.id === el?.attrs['r:id'])?.part ?? ''
  }
  sheet(name: string): string { return this.text.get(this.sheetPart(name)) ?? '' }
  /** Text of the first part whose name matches. */
  find(re: RegExp): string | undefined { return [...this.text].find(([n]) => re.test(n))?.[1] }
  names(re: RegExp): string[] { return [...this.bytes.keys()].filter((n) => re.test(n)) }

  /** Everything Excel would complain about that can be checked without Excel. */
  problems(): string[] {
    const out: string[] = []
    const types = sliceKids(this.text.get('[Content_Types].xml')!).kids.map((k) => ({ tag: k.tag, a: parseEl(k.xml).attrs }))
    const overrides = types.filter((t) => t.tag === 'Override').map((t) => t.a.PartName.slice(1))
    if (new Set(overrides.map((o) => o.toLowerCase())).size !== overrides.length) out.push('duplicate content type override')
    const defaults = new Set(types.filter((t) => t.tag === 'Default').map((t) => t.a.Extension))
    for (const o of overrides) if (!this.bytes.has(o)) out.push(`content type for missing part ${o}`)
    const reachable = new Set<string>(['[Content_Types].xml', '_rels/.rels'])
    const visit = (part: string) => { for (const r of this.rels(part)) if (r.part && !reachable.has(r.part)) { reachable.add(r.part); reachable.add(r.part.replace(/([^/]*)$/, '_rels/$1.rels')); visit(r.part) } }
    visit('')
    for (const n of this.bytes.keys()) {
      if (n === '[Content_Types].xml') continue
      if (!overrides.includes(n) && !defaults.has(n.split('.').pop()!)) out.push(`no content type for ${n}`)
      if (/\.xml$/.test(n) && !overrides.includes(n) && !/^(customXml\/item\d|customUI|xl\/diagrams)/.test(n)) out.push(`generic content type for ${n}`)
      if (!reachable.has(n)) out.push(`unreferenced part ${n}`)
      if (!n.endsWith('.rels')) continue
      const owner = n.replace(/_rels\/([^/]*)\.rels$/, '$1')
      if (owner !== '' && !this.bytes.has(owner)) out.push(`relationships of missing part ${owner}`)
      const list = this.rels(owner)
      if (new Set(list.map((r) => r.id)).size !== list.length) out.push(`duplicate relationship id in ${n}`)
      for (const r of list) if (r.part !== undefined && !this.bytes.has(r.part)) out.push(`${n}: ${r.id} points at missing ${r.part}`)
      const text = this.text.get(owner)
      if (text && !/^docProps|^$/.test(owner)) for (const m of text.matchAll(/\br:(?:id|embed|link|pict|dm|lo|qs|cs)="([^"]+)"|\bo:relid="([^"]+)"/g)) if (!list.some((r) => r.id === (m[1] ?? m[2]))) out.push(`${owner}: no relationship ${m[1] ?? m[2]}`)
    }
    for (const [n, xml] of this.text) {
      if (n.endsWith('.vml')) continue
      try { checkPrefixes(xml, (p) => out.push(`${n}: prefix ${p} is not declared`)) } catch (e) { out.push(`${n}: ${String(e)}`) }
      if (!this.bytes.has(n.replace(/([^/]*)$/, '_rels/$1.rels')) && /\sr:(?:id|embed)="[^"]+"/.test(xml)) out.push(`${n}: relationship id without relationships`)
      if (/^xl\/worksheets\/sheet/.test(n)) {
        out.push(...ordered(n, xml, SHEET_ORDER))
        for (const m of xml.matchAll(/<(x14:(?:conditionalFormattings|slicerList|dataValidations|sparklineGroups)|x15:timelineRefs)\b[^>]*\/>/g)) out.push(`${n}: empty <${m[1]}>`)
        if (/<xm:f>[^<]*#REF!/.test(xml)) out.push(`${n}: extension refers to deleted cells`)
        for (const m of xml.matchAll(/<c\b[^>]*t="e"[^>]*>(?:<f\b[^>]*>[^<]*<\/f>)?<v>([^<]*)/g)) if (fileError(m[1], true) === null) out.push(`${n}: error value ${m[1]}`)
      }
      if (n === 'xl/workbook.xml') {
        out.push(...ordered(n, xml, WORKBOOK_ORDER))
        const sheets = [...xml.matchAll(/<sheet [^>]*>/g)].map((m) => parseEl(m[0]).attrs)
        for (const key of ['name', 'sheetId', 'r:id']) if (new Set(sheets.map((s) => s[key].toLowerCase())).size !== sheets.length) out.push(`duplicate ${key} of sheets`)
        for (const m of xml.matchAll(/localSheetId="(\d+)"/g)) if (!sheets[Number(m[1])]) out.push('localSheetId out of range')
      }
      if (/^xl\/drawings\/drawing/.test(n)) {
        const ids = [...xml.replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, '').matchAll(/<xdr:cNvPr\b[^>]*?\bid="(\d+)"/g)].map((m) => m[1])
        if (new Set(ids).size !== ids.length) out.push(`${n}: duplicate drawing object ids ${ids}`)
      }
    }
    // Two selected tabs open as a group: whatever is typed goes into both.
    // In a second window another one may be selected.
    const windows = Math.max(1, (this.text.get('xl/workbook.xml') ?? '').match(/<workbookView[ />]/g)?.length ?? 0), tabs = [...this.text].filter(([n]) => /^xl\/(?:work|chart)sheets\/sheet/.test(n)).map(([, x]) => x)
    const selected = (w: number) => tabs.filter((x) => [...x.matchAll(/<sheetView\b[^>]*>/g)].some(([v]) => v.includes('tabSelected="1"') && (v.match(/workbookViewId="(\d+)"/)?.[1] ?? '0') === String(w))).length
    if (selected(0) !== 1 || Array.from({ length: windows }, (_, w) => selected(w)).some((k) => k > 1)) out.push('not exactly one selected tab')
    const legacy = [...this.text].filter(([n]) => n.endsWith('.vml')).flatMap(([, x]) => [...x.matchAll(/<v:shape\b[^>]*?\bid="_x0000_s(\d+)"/g)].map((k) => k[1]))
    if (new Set(legacy).size !== legacy.length) out.push(`duplicate control or note ids ${legacy}`)
    const tables = [...this.text].filter(([n]) => /^xl\/tables\/table/.test(n)).map(([, x]) => sliceKids(x).open.attrs)
    for (const key of ['id', 'displayName']) if (new Set(tables.map((t) => t[key])).size !== tables.length) out.push(`duplicate table ${key}`)
    out.push(...this.styleProblems())
    return out
  }

  private styleProblems(): string[] {
    const xml = this.text.get('xl/styles.xml')!, out: string[] = []
    const lists = new Map(sliceKids(xml).kids.map((k) => [k.tag, sliceKids(k.xml)]))
    const n = (t: string) => lists.get(t)?.kids.length ?? 0
    for (const [t, l] of lists) if (l.open.attrs.count !== undefined && t !== 'tableStyles' && Number(l.open.attrs.count) !== l.kids.length) out.push(`styles: wrong count of ${t}`)
    for (const t of ['cellXfs', 'cellStyleXfs']) for (const k of lists.get(t)!.kids) {
      const a = parseEl(k.xml).attrs
      if (Number(a.fontId) >= n('fonts') || Number(a.fillId) >= n('fills') || Number(a.borderId) >= n('borders') || Number(a.xfId ?? 0) >= n('cellStyleXfs')) out.push(`styles: ${t} entry out of range`)
    }
    const dxfs = n('dxfs')
    for (const [name, text] of this.text) if (/^xl\/(worksheets|tables|pivotTables|styles)/.test(name)) for (const m of text.matchAll(/(?<!x14:[^<>]*)\b(?:dxfId|\w+DxfId)="(\d+)"/g)) if (Number(m[1]) >= dxfs) out.push(`${name}: format ${m[1]} of ${dxfs}`)
    for (const [name, text] of this.text) if (/^xl\/worksheets\//.test(name)) for (const m of text.matchAll(/<c [^>]*\bs="(\d+)"/g)) if (Number(m[1]) >= n('cellXfs')) { out.push(`${name}: cell format out of range`); break }
    return out
  }
}

function resolve(from: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const parts = from.split('/').slice(0, -1)
  for (const s of target.split('/')) { if (s === '..') parts.pop(); else if (s !== '.') parts.push(s) }
  return parts.join('/')
}
/** Lists that must have an entry. */
const LISTS_WITH_ENTRIES = new Set(['protectedRanges', 'scenarios', 'customSheetViews', 'mergeCells', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'oleObjects', 'controls', 'tableParts', 'extLst', 'externalReferences', 'definedNames', 'customWorkbookViews', 'pivotCaches'])
function ordered(name: string, xml: string, order: string[]): string[] {
  const cut = xml.replace(/<sheetData>[\s\S]*<\/sheetData>/, '<sheetData/>')
  const kids = sliceKids(cut).kids
  const tags = kids.map((k) => (k.tag === 'AlternateContent' ? local(elementsOf(elementsOf(parseEl(k.xml))[0])[0].name) : k.tag))
  const out: string[] = []
  tags.forEach((t, i) => {
    if (LISTS_WITH_ENTRIES.has(t) && !elementsOf(parseEl(kids[i].xml)).length) out.push(`${name}: empty <${t}>`)
    if (!order.includes(t)) out.push(`${name}: unexpected <${t}>`)
    if (i && order.indexOf(tags[i - 1]) > order.indexOf(t)) out.push(`${name}: <${t}> after <${tags[i - 1]}>`)
    if (i && tags[i - 1] === t && t !== 'conditionalFormatting') out.push(`${name}: <${t}> twice`)
  })
  return out
}
function checkPrefixes(xml: string, report: (p: string) => void): void {
  const seen = new Set<string>()
  const visit = (el: ReturnType<typeof parseEl>, scope: Set<string>) => {
    const own = Object.keys(el.attrs).filter((a) => a.startsWith('xmlns:')).map((a) => a.slice(6))
    if (own.length) scope = new Set([...scope, ...own])
    const need = [el.name, ...Object.keys(el.attrs).filter((a) => !a.startsWith('xmlns'))].filter((x) => x.includes(':')).map((x) => x.split(':')[0])
    if (el.attrs['mc:Ignorable']) need.push(...el.attrs['mc:Ignorable'].split(' '))
    if (el.attrs.Requires) need.push(...el.attrs.Requires.split(' '))
    for (const p of need) if (p !== 'xml' && !scope.has(p) && !seen.has(p)) { seen.add(p); report(p) }
    for (const k of elementsOf(el)) visit(k, scope)
  }
  visit(parseEl(xml), new Set())
  void walk
}
