// A workbook with everything Sheetly keeps but cannot edit. Shared by the file safety tests and the random tester.
import { strToU8, zipSync } from 'fflate';

export const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const rels = (...list: [string, string, string, string?][]) =>
  `<Relationships xmlns="${PR}">${list.map(([id, type, target, mode]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`).join('')}</Relationships>`;
export const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]);

const HASH = 'A'.repeat(86) + '=='; // Excel refuses a file whose hash is not real base64 of the right length
const SALT = 'A'.repeat(22) + '==';

/** A workbook as Excel writes it, with everything Sheetly has no editor for. */
export function excelFile(extra: Record<string, string | Uint8Array> = {}): Uint8Array {
  const files: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
    '_rels/.rels': rels(['rId1', 'officeDocument', 'xl/workbook.xml']),
    'xl/workbook.xml': `<workbook xmlns="${NS}" xmlns:r="${R}"><workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="${HASH}" workbookSaltValue="${SALT}" workbookSpinCount="100000" lockStructure="1"/><sheets><sheet name="Pay" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets><externalReferences><externalReference r:id="rId5"/></externalReferences><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">Pay!$A$1:$C$5</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">Pay!$1:$1</definedName><definedName name="Secret" hidden="1">Pay!$B$2</definedName></definedNames><calcPr calcId="1" iterate="1"/></workbook>`,
    'xl/_rels/workbook.xml.rels': rels(['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'worksheet', 'worksheets/sheet2.xml'], ['rId3', 'styles', 'styles.xml'], ['rId4', 'sharedStrings', 'sharedStrings.xml'], ['rId5', 'externalLink', 'externalLinks/externalLink1.xml']),
    'xl/externalLinks/externalLink1.xml': `<externalLink xmlns="${NS}"><externalBook xmlns:r="${R}" r:id="rId1"><sheetNames><sheetName val="Rates"/></sheetNames></externalBook></externalLink>`,
    'xl/externalLinks/_rels/externalLink1.xml.rels': rels(['rId1', 'externalLinkPath', 'rates.xlsx', 'External']),
    'xl/styles.xml': `<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><gradientFill degree="90"><stop position="0"><color rgb="FFFFFFFF"/></stop><stop position="1"><color rgb="FF00FF00"/></stop></gradientFill></fill></fills><borders count="1"><border/></borders><cellXfs count="3"><xf/><xf applyProtection="1" applyAlignment="1"><alignment textRotation="45"/><protection locked="0" hidden="1"/></xf><xf fillId="2" applyFill="1"/></cellXfs></styleSheet>`,
    'xl/sharedStrings.xml': `<sst xmlns="${NS}"><si><t>Name</t></si><si><t>Pay</t></si><si><t>Twice</t></si><si><r><rPr><b/><sz val="11"/><rFont val="Calibri"/></rPr><t>Bold</t></r><r><t xml:space="preserve"> plain</t></r></si><si><t>Total</t></si></sst>`,
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${NS}" xmlns:r="${R}"><sheetPr><outlinePr summaryBelow="0"/><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView zoomScale="80" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15" outlineLevelRow="1"/><cols><col min="3" max="4" width="12" style="2" outlineLevel="1" customWidth="1"/></cols><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>
<row r="2" outlineLevel="1"><c r="A2" t="s"><v>3</v></c><c r="B2" s="1"><v>10</v></c><c r="C2"><f>Table1[[#This Row],[Pay]]*2</f><v>20</v></c><c r="E2"><f>SUM(Table1[Pay])</f><v>30</v></c></row>
<row r="3" outlineLevel="1"><c r="B3"><v>20</v></c><c r="C3"><f>Table1[[#This Row],[Pay]]*2</f><v>40</v></c><c r="E3"><f>[1]Rates!$A$1*2</f><v>7</v></c></row>
<row r="4"><c r="A4" t="s"><v>4</v></c><c r="B4"><f>SUBTOTAL(109,Table1[Pay])</f><v>30</v></c></row></sheetData>
<sheetProtection algorithmName="SHA-512" hashValue="${HASH}" saltValue="${SALT}" spinCount="100000" sheet="1" objects="1"/><protectedRanges><protectedRange sqref="B2:B3" name="Edit"/></protectedRanges><printOptions gridLines="1"/><pageMargins left="1" right="1" top="1" bottom="1" header="0.5" footer="0.5"/><pageSetup orientation="landscape" r:id="rId9"/><headerFooter><oddHeader>&amp;CPayroll</oddHeader></headerFooter><rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks><drawing r:id="rId1"/><tableParts count="1"><tablePart r:id="rId2"/></tableParts>
<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Pay!B2:B3</xm:f><xm:sqref>F2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>`,
    'xl/worksheets/_rels/sheet1.xml.rels': rels(['rId1', 'drawing', '../drawings/drawing1.xml'], ['rId2', 'table', '../tables/table1.xml']),
    'xl/worksheets/sheet2.xml': `<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1"><f>SUM(Table1[[#All],[Pay]:[Twice]])</f><v>0</v></c></row></sheetData></worksheet>`,
    'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Table1" displayName="Table1" ref="A1:C4" totalsRowCount="1"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Name" totalsRowLabel="Total"/><tableColumn id="2" name="Pay" totalsRowFunction="sum"/><tableColumn id="3" name="Twice"><calculatedColumnFormula>Table1[[#This Row],[Pay]]*2</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`,
    'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>7</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${R}" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
    'xl/drawings/_rels/drawing1.xml.rels': rels(['rId1', 'image', '../media/image1.png']),
    'xl/media/image1.png': PNG,
    ...extra,
  };
  return zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, typeof v === 'string' ? strToU8(v) : v])));
}
