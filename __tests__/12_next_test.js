/**
 * What this version repairs. The .docx files are made here, so that every test shows its input.
 */
const zlib = require('zlib');
const WordExtractor = require('../lib/word');
const AllocationTable = require('../lib/ole-allocation-table');
const StorageStream = require('../lib/ole-storage-stream');
const { binaryToUnicode, clean } = require('../lib/filters');

const crcTable = Array.from({length: 256}, (_, n) => {
  for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1;
  return n >>> 0;
});
const crc32 = (data) => {
  let c = 0xffffffff;
  for (const byte of data) c = crcTable[(c ^ byte) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
};

const zip = (files) => {
  const parts = [], directory = [];
  let offset = 0;
  for (const [name, content] of Object.entries(files)) {
    const raw = Buffer.from(content), data = zlib.deflateRawSync(raw), fields = Buffer.alloc(26);
    fields.writeUInt16LE(20, 0);
    fields.writeUInt16LE(8, 4);
    fields.writeUInt32LE(crc32(raw), 10);
    fields.writeUInt32LE(data.length, 14);
    fields.writeUInt32LE(raw.length, 18);
    fields.writeUInt16LE(name.length, 22);
    const position = Buffer.alloc(14);
    position.writeUInt32LE(offset, 10);
    directory.push(Buffer.from('504b01021400', 'hex'), fields, position, Buffer.from(name));
    parts.push(Buffer.from('504b0304', 'hex'), fields, Buffer.from(name), data);
    offset += 30 + name.length + data.length;
  }
  const end = Buffer.alloc(22), central = Buffer.concat(directory), count = Object.keys(files).length;
  end.writeUInt32BE(0x504b0506, 0);
  end.writeUInt16LE(count, 8);
  end.writeUInt16LE(count, 10);
  end.writeUInt32LE(central.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...parts, central, end]);
};

const MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const docx = (body, {type = MAIN, encode = (xml) => Buffer.from(xml)} = {}) => zip({
  '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${type}"/></Types>`,
  'word/document.xml': encode(`<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`)
});
const run = (text) => `<w:r><w:t>${text}</w:t></w:r>`;
const body = (source) => new WordExtractor().extract(source).then((doc) => doc.getBody({filterUnicode: false}));

describe('.docx files', () => {

  it.each([
    ['Japanese', '吾輩は猫である。名前はまだ無い。'],
    ['Korean', '이 문서는 계약 금액을 설명합니다.'],
    ['Russian', 'Этот документ содержит сумму.'],
    ['emoji', 'a😀b👩‍👩‍👧c']
  ])('keeps every character of a long text: %s', (_, text) => {
    const line = text.repeat(5);
    return expect(body(docx(`<w:p>${run(line)}</w:p>`.repeat(500)))).resolves.toBe(`${line}\n`.repeat(500));
  });

  it.each([
    ['.docm', 'application/vnd.ms-word.document.macroEnabled.main+xml'],
    ['.dotx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml'],
    ['.dotm', 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml']
  ])('reads %s', (_, type) => expect(body(docx(`<w:p>${run('text')}</w:p>`, {type}))).resolves.toBe('text\n'));

  it('reads UTF-16', () => expect(body(docx(`<w:p>${run('日本語')}</w:p>`, {encode: (xml) => Buffer.from('\ufeff' + xml, 'utf16le')}))).resolves.toBe('日本語\n'));

  it('leaves out the reading aid above a word', () =>
    expect(body(docx(`<w:p>${run('今日は')}<w:r><w:ruby><w:rt>${run('かんじ')}</w:rt><w:rubyBase>${run('漢字')}</w:rubyBase></w:ruby></w:r></w:p>`))).resolves.toBe('今日は漢字\n'));

  it('reads moved text once', () =>
    expect(body(docx(`<w:p><w:moveFrom>${run('one ')}</w:moveFrom>${run('two ')}<w:moveTo>${run('one ')}</w:moveTo></w:p>`))).resolves.toBe('two one \n'));

  it('keeps hyphens and line breaks', () =>
    expect(body(docx('<w:p><w:r><w:t>555</w:t><w:noBreakHyphen/><w:t>1234</w:t><w:cr/><w:t>x</w:t></w:r></w:p>'))).resolves.toBe('555\u20111234\nx\n'));

  it('keeps tabs and line breaks inside a table', () =>
    expect(body(docx('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>a</w:t><w:br/><w:t>b</w:t><w:tab/><w:t>c</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'))).resolves.toBe('a\nb\tc\t\n'));

  it('leaves out the data of a field, and reads CDATA', () =>
    expect(body(docx(`<w:p><w:r><w:fldChar><w:fldData>AAAA</w:fldData></w:fldChar></w:r>${run('<![CDATA[a<b]]>')}</w:p>`))).resolves.toBe('a<b\n'));

  it('gives an error when there is no document inside', () =>
    expect(body(docx('', {type: 'application/xml'}))).rejects.toThrow('no Word document inside'));

  it('accepts a Uint8Array and an ArrayBuffer', async () => {
    const bytes = Uint8Array.from(docx(`<w:p>${run('text')}</w:p>`));
    await expect(body(bytes)).resolves.toBe('text\n');
    await expect(body(bytes.buffer)).resolves.toBe('text\n');
    await expect(body(5)).rejects.toThrow(TypeError);
  });
});

describe('.doc files', () => {

  it('never writes "undefined"', () => {
    const all = Array.from({length: 256}, (_, i) => String.fromCharCode(i)).join('');
    expect(clean(binaryToUnicode(all))).not.toContain('undefined');
    expect(binaryToUnicode('5\x80')).toBe('5€');
    expect(clean('co\x1fop 1\x1e2')).toBe('coop 1\u20112');
  });

  it('replaces fields by their results', () => {
    expect(clean('a\x13 PAGE \x142\x15b')).toBe('a2b');
    expect(clean('a\x13 IF \x13 X \x141\x15 \x14yes \x13 Y \x14no\x15\x15b')).toBe('ayes nob');
    expect(clean('a\x13 TOC \x15b')).toBe('ab');
    expect(clean('\x13 EQ \\* jc2 \\* "Font:MS" \\* hps10 \\o\\ad(\\s\\up 9(とう),東京)\x15都')).toBe('東京都');
    expect(clean('a\x13b' + 'x'.repeat(200000))).toHaveLength(200003);
    expect(clean('\x13'.repeat(100000) + 'a' + '\x14b\x15'.repeat(100000))).toBe('b');
  });

  it('stops when a chain of sectors never ends', () => {
    const table = new AllocationTable({});
    table._table = [1, 2, 0];
    expect(() => table.getSecIdChain(0)).toThrow('never ends');
    expect(table.getSecIdChain(0, 2)).toEqual([0, 1]);
    table._table = [1, 2, -2];
    expect(table.getSecIdChain(0)).toEqual([0, 1, 2]);
    table._table = [1, 1];
    expect(table.getSecIdChain(0)).toEqual([0, 1]);
  });

  it('refuses a small file that says it is huge', () => {
    const file = Buffer.alloc(1024);
    file.write('d0cf11e0a1b11ae1', 'hex');
    file.writeInt16LE(9, 30);
    file.writeInt16LE(6, 32);
    file.writeInt32LE(5000000, 44);
    return expect(body(file)).rejects.toThrow('bad allocation table');
  });

  it('reports a read error instead of waiting for ever', () => {
    const doc = {_header: {shortStreamMax: 0}, _SAT: {getSecIdChain: () => [0]}, _readSector: () => Promise.reject(new Error('disk'))};
    const stream = new StorageStream(doc, {size: 10, secId: 0});
    return expect(new Promise((resolve, reject) => stream.on('data', resolve).on('error', reject))).rejects.toThrow('disk');
  });
});
