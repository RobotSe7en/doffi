import { Zip, ZipDeflate, strToU8 } from "fflate";

// Independent Transitional OOXML producer. Rows are never materialized as a
// worksheet string or a second ten-million-cell object model.
export function largeWorkbook(rowCount = 500_000) {
  return workbook(rowCount, false);
}

// The first column repeats each key 500 times at full size. The second
// column determines the true order within every group.
export function complexWorkbook(rowCount = 500_000) {
  return workbook(rowCount, true);
}

function workbook(rowCount, complex) {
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
  part("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    (complex ? '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' : '') + '</Types>');
  part("_rels/.rels", '<Relationships xmlns="'+rels+'"><Relationship Id="rId1" Type="'+office+'/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  part("xl/workbook.xml", '<workbook xmlns="'+ss+'" xmlns:r="'+office+'"><sheets><sheet name="Capacity" sheetId="1" r:id="rId1"/></sheets></workbook>');
  part("xl/_rels/workbook.xml.rels", '<Relationships xmlns="'+rels+'"><Relationship Id="rId1" Type="'+office+'/worksheet" Target="worksheets/sheet1.xml"/>' +
    (complex ? '<Relationship Id="rId2" Type="'+office+'/styles" Target="styles.xml"/><Relationship Id="rId3" Type="'+office+'/sharedStrings" Target="sharedStrings.xml"/>' : '') + '</Relationships>');
  if (complex) {
    part("xl/styles.xml", '<styleSheet xmlns="'+ss+'"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf xfId="0" numFmtId="0"/><xf xfId="0" numFmtId="2" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
    part("xl/sharedStrings.xml", '<sst xmlns="'+ss+'" count="'+rowCount+'" uniqueCount="32">'+Array.from({length:32},(_,i)=>'<si><t>地区'+i+'</t></si>').join('')+'</sst>');
  }
  const ids = complex ? permutation(rowCount) : undefined;
  const sheet = part("xl/worksheets/sheet1.xml");
  let xml = '<worksheet xmlns="'+ss+'"><dimension ref="A1:T'+rowCount+'"/><sheetData>';
  for (let row=1;row<=rowCount;row++) {
    const id = ids ? ids[row - 1] : row, first = complex ? id % 1000 : row;
    xml += '<row r="' + row + '"' + (complex ? ' spans="1:20"' : '') + '>';
    for (let col=0;col<20;col++) {
      const formula = row<=5000 && col === 19;
      const attribute = !complex ? "" : col === 2 ? ' t="s"' : col === 3 ? ' s="1"' : "";
      const value = formula ? first + 1 : !complex ? row + col : col === 0 ? first : col === 1 ? id : col === 2 ? id % 32 : row + col;
      xml += '<c r="' + String.fromCharCode(65+col) + row + '"' + attribute + '>' +
        (formula ? '<f>A' + row + '+1</f>' : '') + '<v>' + value + '</v></c>';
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

export function permutation(rows) {
  let state=0x5eed1234;
  const ids=Uint32Array.from({length:rows},(_,i)=>i);
  for(let i=rows-1;i>0;i--){
    state=(Math.imul(state,1664525)+1013904223)>>>0;
    const j=Math.floor(state/4294967296*(i+1));
    [ids[i],ids[j]]=[ids[j],ids[i]];
  }
  return ids;
}
