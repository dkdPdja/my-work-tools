'use strict';

// Excel의 .xlsx 파일은 XML 문서 여러 개를 ZIP으로 묶은 파일이다.
window.StudyWorkbook = (() => {
  const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const SHEET = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PACKAGE = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const LIMIT = 16 * 1024 * 1024;
  const encoder = new TextEncoder();
  const decoder = new TextDecoder();
  const subjectHeaders = ['과목 ID', '과목명', '시험 날짜'];
  const unitHeaders = ['과목 ID', '단원명', '예상 공부 시간(분)', '공부 완료', '이해도'];
  const levels = { '': '미응답', mastered: '완벽히 이해', unsure: '조금 애매함', retry: '다시 공부 필요' };
  const xmlHeader = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

  function xmlText(value) {
    return String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/[&<>"']/g,
      char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' })[char]);
  }

  function worksheet(rows, widths) {
    const cols = widths.map((width, ix) => `<col min="${ix + 1}" max="${ix + 1}" width="${width}" customWidth="1"/>`);
    const data = rows.map((row, y) => `<row r="${y + 1}">${row.map((value, x) => {
      const ref = String.fromCharCode(65 + x) + (y + 1);
      return typeof value === 'number'
        ? `<c r="${ref}"><v>${value}</v></c>`
        : `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xmlText(value)}</t></is></c>`;
    }).join('')}</row>`).join('');
    return xmlHeader + `<worksheet xmlns="${SHEET}"><cols>${cols.join('')}</cols><sheetData>${data}</sheetData></worksheet>`;
  }

  function write(subjects) {
    const subjectRows = [subjectHeaders, ...subjects.map(({ id, name, date }) => [id, name, date])];
    const unitRows = [unitHeaders, ...subjects.flatMap(({ id, units }) => units.map(unit =>
      [id, unit.name, unit.minutes, unit.done ? '완료' : '미완료', levels[unit.level] ?? levels['']]))];
    const files = {
      '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
        <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
        <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
      </Types>`,
      '_rels/.rels': `<Relationships xmlns="${PACKAGE}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      'xl/workbook.xml': `<workbook xmlns="${SHEET}" xmlns:r="${REL}"><sheets>
        <sheet name="과목" sheetId="1" r:id="rId1"/><sheet name="단원" sheetId="2" r:id="rId2"/>
      </sheets></workbook>`,
      'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PACKAGE}">
        <Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>
        <Relationship Id="rId2" Type="${REL}/worksheet" Target="worksheets/sheet2.xml"/>
      </Relationships>`,
      'xl/worksheets/sheet1.xml': worksheet(subjectRows, [41, 26, 16]),
      'xl/worksheets/sheet2.xml': worksheet(unitRows, [41, 33, 24, 15, 20])
    };
    return new Blob(zip(files), { type: MIME });
  }

  // ZIP의 파일별 검사값과 위치를 기록한다. 내보내는 작은 XML 파일은 무압축으로 담는다.
  function crc32(bytes) {
    let crc = -1;
    for (const byte of bytes) {
      crc ^= byte;
      for (let bit = 0; bit < 8; bit += 1) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
    }
    return (crc ^ -1) >>> 0;
  }

  function zip(files) {
    const local = [];
    const directory = [];
    let offset = 0;
    let directorySize = 0;
    for (const [name, contents] of Object.entries(files)) {
      const path = encoder.encode(name);
      const data = encoder.encode(contents);
      const checksum = crc32(data);
      const header = new DataView(new ArrayBuffer(30));
      header.setUint32(0, 0x04034b50, true);
      header.setUint16(4, 20, true);
      header.setUint16(12, 33, true);
      header.setUint32(14, checksum, true);
      header.setUint32(18, data.length, true);
      header.setUint32(22, data.length, true);
      header.setUint16(26, path.length, true);
      local.push(header.buffer, path, data);
      const entry = new DataView(new ArrayBuffer(46));
      entry.setUint32(0, 0x02014b50, true);
      entry.setUint16(4, 20, true);
      entry.setUint16(6, 20, true);
      entry.setUint16(14, 33, true);
      entry.setUint32(16, checksum, true);
      entry.setUint32(20, data.length, true);
      entry.setUint32(24, data.length, true);
      entry.setUint16(28, path.length, true);
      entry.setUint32(42, offset, true);
      directory.push(entry.buffer, path);
      offset += 30 + path.length + data.length;
      directorySize += 46 + path.length;
    }
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, directory.length / 2, true);
    end.setUint16(10, directory.length / 2, true);
    end.setUint32(12, directorySize, true);
    end.setUint32(16, offset, true);
    return [...local, ...directory, end.buffer];
  }

  // Excel에서 다시 저장하면 파일이 압축되는 경우가 있어 DEFLATE 방식도 읽는다.
  function zipReader(buffer) {
    const data = new DataView(buffer);
    let end = data.byteLength - 22;
    const minimum = Math.max(0, end - 65535);
    while (end >= minimum && (data.getUint32(end, true) !== 0x06054b50 ||
      end + 22 + data.getUint16(end + 20, true) !== data.byteLength)) end -= 1;
    if (end < minimum || data.getUint32(end + 4, true) !== 0) throw new Error('Invalid ZIP');
    const entries = new Map();
    const count = data.getUint16(end + 10, true);
    let offset = data.getUint32(end + 16, true);
    for (let i = 0; i < count; i += 1) {
      if (data.getUint32(offset, true) !== 0x02014b50) throw new Error('Invalid directory');
      const nameSize = data.getUint16(offset + 28, true);
      const name = decoder.decode(new Uint8Array(buffer, offset + 46, nameSize));
      entries.set(name, {
        flags: data.getUint16(offset + 8, true), method: data.getUint16(offset + 10, true),
        checksum: data.getUint32(offset + 16, true), packed: data.getUint32(offset + 20, true),
        size: data.getUint32(offset + 24, true), start: data.getUint32(offset + 42, true)
      });
      offset += 46 + nameSize + data.getUint16(offset + 30, true) + data.getUint16(offset + 32, true);
    }
    return async name => {
      const record = entries.get(name);
      if (!record) return null;
      const { method, flags, checksum, packed, size, start } = record;
      if (flags & 1 || size > LIMIT || data.getUint32(start, true) !== 0x04034b50) throw new Error('Invalid entry');
      const body = start + 30 + data.getUint16(start + 26, true) + data.getUint16(start + 28, true);
      let bytes = new Uint8Array(buffer, body, packed);
      if (method === 8) {
        const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
        const reader = stream.getReader();
        const output = new Uint8Array(size);
        let index = 0;
        try {
          while (true) {
            const { done, value } = await reader.read();
            if (done) break;
            if (value.length + index > size) throw new Error('Invalid decompressed size');
            output.set(value, index);
            index += value.length;
          }
        } finally {
          await reader.cancel();
        }
        if (index !== size) throw new Error('Invalid decompressed size');
        bytes = output;
      } else if (method !== 0) throw new Error('Unsupported compression');
      if (bytes.length !== size || crc32(bytes) !== checksum) throw new Error('Invalid checksum');
      return decoder.decode(bytes);
    };
  }

  function parseXml(text) {
    if (!text || /<!\s*(?:DOCTYPE|ENTITY)/i.test(text)) throw new Error('Invalid workbook XML');
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.querySelector('parsererror')) throw new Error('Invalid workbook XML');
    return doc;
  }

  function elements(doc, name) {
    return [...doc.getElementsByTagNameNS('*', name)];
  }

  function cellRows(doc, strings, headers) {
    const rows = elements(doc, 'row').map(row => {
      const fields = Array(headers.length).fill('');
      for (const cell of elements(row, 'c')) {
        const col = /^([A-Z])\d+$/.exec(cell.getAttribute('r') ?? '');
        if (!col) continue;
        const index = col[1].charCodeAt(0) - 65;
        if (index >= fields.length) continue;
        const type = cell.getAttribute('t');
        const raw = elements(cell, 'v')[0]?.textContent ?? '';
        if (type === 'inlineStr') fields[index] = elements(cell, 't').map(t => t.textContent).join('');
        else if (type === 's') fields[index] = strings[Number(raw)] ?? '';
        else fields[index] = raw;
      }
      return fields;
    }).filter(row => row.some(Boolean));
    if (!rows.length || headers.some((header, i) => rows[0][i] !== header)) throw new Error('Invalid sheet headers');
    return rows.slice(1);
  }

  function isoDate(value, date1904) {
    // 시험 일정을 삭제한 과목은 시험 날짜 셀을 비워 둔다.
    if (!value) return '';
    if (/^\d+(?:\.0+)?$/.test(value)) {
      const serial = Number(value);
      const base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, serial < 60 ? 31 : 30);
      value = new Date(base + serial * 86400000).toISOString().split('T')[0];
    } else if (/^\d{4}-\d{2}-\d{2}T/.test(value)) value = value.slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(value) || value < '1900-01-01' ||
      new Date(value).toISOString().slice(0, 10) !== value) throw new Error('Invalid date');
    return value;
  }

  async function read(file, makeId) {
    if (file.size > LIMIT) throw new Error('Workbook too large');
    const fetchEntry = zipReader(await file.arrayBuffer());
    const workbook = parseXml(await fetchEntry('xl/workbook.xml'));
    const date1904 = ['1', 'true'].includes(elements(workbook, 'workbookPr')[0]?.getAttribute('date1904'));
    const relations = elements(parseXml(await fetchEntry('xl/_rels/workbook.xml.rels')), 'Relationship');
    const shared = await fetchEntry('xl/sharedStrings.xml');
    const strings = shared ? elements(parseXml(shared), 'si').map(si => elements(si, 't').map(t => t.textContent).join('')) : [];

    async function sheet(name, headers) {
      const id = elements(workbook, 'sheet').find(entry => entry.getAttribute('name') === name)?.getAttributeNS(REL, 'id');
      const relation = relations.find(entry => entry.getAttribute('Id') === id && entry.getAttribute('Type')?.endsWith('/worksheet'));
      const target = relation?.getAttribute('Target') ?? '';
      const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
      return cellRows(parseXml(await fetchEntry(path)), strings, headers);
    }

    // 과목 ID로 두 시트를 연결한 뒤 웹에서 쓰는 과목 객체와 단원 배열을 다시 만든다.
    const subjects = new Map();
    for (const [id, name, date] of await sheet('과목', subjectHeaders)) {
      if (!id || subjects.has(id) || !name.trim() || name.trim().length > 40) throw new Error('Invalid subject');
      subjects.set(id, { id: makeId(), name: name.trim(), date: isoDate(date.trim(), date1904), units: [] });
    }
    for (const [id, name, minutes, status, understanding] of await sheet('단원', unitHeaders)) {
      const subject = subjects.get(id);
      const level = Object.keys(levels).find(key => levels[key] === understanding || (key === '' && !understanding));
      if (!subject || !name.trim() || name.trim().length > 60 || !/^\d+$/.test(minutes) ||
        Number(minutes) < 1 || Number(minutes) > 1440 || !['완료', '미완료'].includes(status) ||
        level === undefined) throw new Error('Invalid unit');
      subject.units.push({ id: makeId(), name: name.trim(), minutes: Number(minutes), done: status === '완료', level });
    }
    return [...subjects.values()];
  }

  return { write, read, MIME };
})();
