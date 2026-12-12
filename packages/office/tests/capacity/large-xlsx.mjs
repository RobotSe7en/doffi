import { Zip, ZipDeflate, strToU8 } from "fflate";

// Independent Transitional OOXML producer. Rows are never materialized as a
// worksheet string or a second ten-million-cell object model.
export function largeWorkbook(rowCount = 500_000) {
  const chunks = [];
  const zip = new Zip((error, chunk) => {
    if (error) throw error;
    chunks.push(chunk);
  });
  const part = (name, text) => {
    const file = new ZipDeflate(name, {level: 1});
    file.mtime = new Date(2000, 0, 1);
    zip.add(file);
    if (text) file.push(strToU8(text), true);
    return file;
  };
  const ss = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
  const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  part("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  part("_rels/.rels", '<Relationships xmlns="'+rels+'"><Relationship Id="rId1" Type="'+office+'/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  part("xl/workbook.xml", '<workbook xmlns="'+ss+'" xmlns:r="'+office+'"><sheets><sheet name="Capacity" sheetId="1" r:id="rId1"/></sheets></workbook>');
  part("xl/_rels/workbook.xml.rels", '<Relationships xmlns="'+rels+'"><Relationship Id="rId1" Type="'+office+'/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
  const sheet = part("xl/worksheets/sheet1.xml");
  let xml = '<worksheet xmlns="'+ss+'"><dimension ref="A1:T'+rowCount+'"/><sheetData>';
  for (let row=1;row<=rowCount;row++) {
    xml+='<row r="'+row+'">';
    for (let col=0;col<20;col++) {
      const formula = row<=5000 && col === 19;
      xml+='<c r="'+String.fromCharCode(65+col)+row+'">'+(formula?'<f>A'+row+'+1</f>':'')+'<v>'+(formula ? row+1 : row+col)+'</v></c>';
    }
    xml+='</row>';
    if (row%128===0) { sheet.push(strToU8(xml)); xml=""; }
  }
  sheet.push(strToU8(xml+'</sheetData></worksheet>'),true);
  zip.end();
  const bytes = new Uint8Array(chunks.reduce((n,chunk)=>n+chunk.byteLength,0));
  let offset = 0;
  for (const chunk of chunks) { bytes.set(chunk,offset); offset+=chunk.byteLength; }
  return bytes;
}
