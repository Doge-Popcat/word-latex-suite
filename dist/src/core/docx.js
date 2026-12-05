/**
 * Minimal .docx writer.
 *
 * Some Word builds reject `insertOoxml` for equation packages but accept
 * `insertFileFromBase64`. A .docx with a single equation is small enough to
 * build in the pane with a stored-only ZIP (no compression).
 */
const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
        let c = i;
        for (let k = 0; k < 8; k++)
            c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        table[i] = c >>> 0;
    }
    return table;
})();
function crc32(bytes) {
    let crc = 0xffffffff;
    for (const byte of bytes)
        crc = CRC_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
}
function encode(text) {
    return new TextEncoder().encode(text);
}
function buildZip(entries) {
    const chunks = [];
    const central = [];
    let offset = 0;
    const write16 = (view, pos, value) => view.setUint16(pos, value, true);
    const write32 = (view, pos, value) => view.setUint32(pos, value >>> 0, true);
    for (const entry of entries) {
        const name = encode(entry.name);
        const crc = crc32(entry.data);
        const local = new Uint8Array(30 + name.length);
        const lv = new DataView(local.buffer);
        write32(lv, 0, 0x04034b50);
        write16(lv, 4, 20);
        write16(lv, 6, 0);
        write16(lv, 8, 0);
        write16(lv, 10, 0);
        write16(lv, 12, 0);
        write32(lv, 14, crc);
        write32(lv, 18, entry.data.length);
        write32(lv, 22, entry.data.length);
        write16(lv, 26, name.length);
        write16(lv, 28, 0);
        local.set(name, 30);
        chunks.push(local, entry.data);
        const cd = new Uint8Array(46 + name.length);
        const cv = new DataView(cd.buffer);
        write32(cv, 0, 0x02014b50);
        write16(cv, 4, 20);
        write16(cv, 6, 20);
        write16(cv, 8, 0);
        write16(cv, 10, 0);
        write16(cv, 12, 0);
        write16(cv, 14, 0);
        write32(cv, 16, crc);
        write32(cv, 20, entry.data.length);
        write32(cv, 24, entry.data.length);
        write16(cv, 28, name.length);
        write16(cv, 30, 0);
        write16(cv, 32, 0);
        write16(cv, 34, 0);
        write16(cv, 36, 0);
        write32(cv, 38, 0);
        write32(cv, 42, offset);
        cd.set(name, 46);
        central.push(cd);
        offset += local.length + entry.data.length;
    }
    const centralSize = central.reduce((sum, c) => sum + c.length, 0);
    const end = new Uint8Array(22);
    const ev = new DataView(end.buffer);
    write32(ev, 0, 0x06054b50);
    write16(ev, 4, 0);
    write16(ev, 6, 0);
    write16(ev, 8, entries.length);
    write16(ev, 10, entries.length);
    write32(ev, 12, centralSize);
    write32(ev, 16, offset);
    write16(ev, 20, 0);
    const parts = [...chunks, ...central, end];
    const total = parts.reduce((sum, part) => sum + part.length, 0);
    const out = new Uint8Array(total);
    let pos = 0;
    for (const part of parts) {
        out.set(part, pos);
        pos += part.length;
    }
    return out;
}
/** Build a .docx containing one equation paragraph. */
export function equationDocx(paragraphXml, display = false) {
    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;
    const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;
    let body = paragraphXml.replace(/^<w:p[^>]*>/, "<w:p>");
    if (display) {
        body = body.replace("<w:p>", '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>');
        // Force the equation onto a fresh paragraph so centering does not drag the
        // preceding text along with it.
        body = "<w:p/>" + body;
    }
    // An empty trailing paragraph gives the caret a place outside the math zone
    // (and puts a display equation on its own line).
    body += "<w:p/>";
    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`;
    return buildZip([
        { name: "[Content_Types].xml", data: encode(contentTypes) },
        { name: "_rels/.rels", data: encode(rels) },
        { name: "word/document.xml", data: encode(documentXml) },
    ]);
}
export function bytesToBase64(bytes) {
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
        binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
}
