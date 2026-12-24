/** Test helper: a workbook with linked data types (two stocks and a field of one) as Excel stores them. Not part of the app. */
import JSZip from 'jszip'

const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const RD = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
const RICH = 'http://schemas.microsoft.com/office/2017/06/relationships'
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PICTURE = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

/** A1: Contoso, A2: Fabrikam, B1: =A1.Price, C1: its result as a number, D1: a picture in the cell. `base`: any saved workbook with one sheet and no pictures. */
export async function dataTypesFile(base: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(base)
  const change = async (name: string, fn: (xml: string) => string) => zip.file(name, fn(await zip.file(name)!.async('string')))
  const cell = (ref: string, vm: number, more = '') => `<c r="${ref}" t="e" vm="${vm}">${more}<v>#VALUE!</v></c>`
  await change('xl/worksheets/sheet1.xml', (x) => x.replace(/<sheetData\s*\/>|<sheetData>[\s\S]*<\/sheetData>/, `<sheetData><row r="1">${cell('A1', 1)}<c r="B1" vm="3"><f>_FV(A1,"Price")</f><v>42.5</v></c><c r="C1"><v>7</v></c>${cell('D1', 4)}</row><row r="2">${cell('A2', 2)}</row></sheetData>`))
  const stock = (id: string, name: string, price: number, staff: number) => `<rv s="1"><v>en-US</v><v>${id}</v><v>268435456</v><v>1</v><v>${name}</v><v>${price}</v><v>${staff}</v><v>Software &amp; services</v></rv>`
  const parts: Record<string, string> = {
    'richData/rdrichvalue.xml': `${H}<rvData xmlns="${RD}" count="7"><rv s="0"><fb>42.5</fb></rv>${stock('a1', 'Contoso Ltd (XTST:CTSO)', 0, 1200)}<rv s="2"><v>1</v></rv><rv s="0"><fb>8.25</fb></rv>${stock('b2', 'Fabrikam Inc (XTST:FBKM)', 3, 90)}<rv s="2"><v>4</v></rv><rv s="3"><v>0</v><v>5</v></rv></rvData>`,
    'richData/rdrichvaluestructure.xml': `${H}<rvStructures xmlns="${RD}" count="4"><s t="_formattednumber"/><s t="_linkedentitycore"><k n="%EntityCulture" t="s"/><k n="%EntityId" t="s"/><k n="%EntityServiceId" t="i"/><k n="%IsRefreshable" t="b"/><k n="_DisplayString" t="s"/><k n="Price" t="r"/><k n="Employees" t="i"/><k n="Industry" t="s"/></s><s t="_linkedentity"><k n="%cvi" t="r"/></s><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>`,
    'richData/rdRichValueTypes.xml': `${H}<rvTypesInfo xmlns="${RD}2"><global><keyFlags><key name="_Self"><flag name="ExcludeFromFile" value="1"/></key></keyFlags></global></rvTypesInfo>`,
    'richData/richValueRel.xml': `${H}<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="${OFFICE}"><rel r:id="rId1"/></richValueRels>`,
    'metadata.xml': `${H}<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="${RD}"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="4">${[2, 5, 0, 6].map((i) => `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`).join('')}</futureMetadata><valueMetadata count="4">${[0, 1, 2, 3].map((i) => `<bk><rc t="1" v="${i}"/></bk>`).join('')}</valueMetadata></metadata>`
  }
  for (const [n, xml] of Object.entries(parts)) zip.file(`xl/${n}`, xml)
  zip.file('xl/media/stock1.png', PICTURE, { base64: true })
  zip.file('xl/richData/_rels/richValueRel.xml.rels', `${H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE}/image" Target="../media/stock1.png"/></Relationships>`)
  const list: [string, string, string][] = [['rdRichValue', RICH, 'rdrichvalue'], ['rdRichValueStructure', RICH, 'rdrichvaluestructure'], ['rdRichValueTypes', RICH, 'rdRichValueTypes'], ['richValueRel', 'http://schemas.microsoft.com/office/2022/10/relationships', 'richValueRel']]
  await change('xl/_rels/workbook.xml.rels', (x) => x.replace('</Relationships>', `${list.map(([kind, at, file], i) => `<Relationship Id="rIdData${i}" Type="${at}/${kind}" Target="richData/${file}.xml"/>`).join('')}<Relationship Id="rIdData9" Type="${OFFICE}/sheetMetadata" Target="metadata.xml"/></Relationships>`))
  await change('[Content_Types].xml', (x) => x.replace(/<Default Extension="png"[^>]*>/, '').replace('</Types>', `<Default Extension="png" ContentType="image/png"/>${list.map(([, , file]) => `<Override PartName="/xl/richData/${file}.xml" ContentType="application/vnd.ms-excel.${file.toLowerCase()}+xml"/>`).join('')}<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>`))
  return zip.generateAsync({ type: 'uint8array' })
}
