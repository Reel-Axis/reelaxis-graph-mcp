import { test } from "node:test";
import assert from "node:assert/strict";
import { deflateRawSync } from "node:zlib";
import { docxToText, htmlToText, vttToText } from "../src/lib/textract.ts";

test("vttToText merges consecutive speaker cues", () => {
  const vtt = "WEBVTT\n\n00:00:01.000 --> 00:00:02.000\n<v A>Hi.</v>\n\n00:00:02.000 --> 00:00:03.000\n<v A>There.</v>\n\n00:00:03.000 --> 00:00:04.000\n<v B>Yo.</v>\n";
  assert.equal(vttToText(vtt), "A: Hi. There.\nB: Yo.");
  assert.equal(vttToText(vtt, true), "[00:00:01] A: Hi. There.\n[00:00:03] B: Yo.");
});

test("htmlToText", () => {
  assert.equal(htmlToText("<p>Hello&nbsp;<b>there</b></p><p>A &amp; B</p>"), "Hello there\nA & B");
});

function zip(files: Record<string, string>): Buffer {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;
  for (const [name, content] of Object.entries(files)) {
    const data = deflateRawSync(Buffer.from(content));
    const n = Buffer.from(name);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(8, 8); lh.writeUInt32LE(data.length, 18); lh.writeUInt16LE(n.length, 26);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(8, 10); ch.writeUInt32LE(data.length, 20); ch.writeUInt16LE(n.length, 28); ch.writeUInt32LE(offset, 42);
    locals.push(lh, n, data);
    centrals.push(ch, n);
    offset += 30 + n.length + data.length;
  }
  const cd = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(Object.keys(files).length, 10); end.writeUInt32LE(cd.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, cd, end]);
}

test("docxToText", () => {
  const xml = '<w:document><w:body><w:p><w:r><w:t>Hello</w:t></w:r><w:r><w:t xml:space="preserve"> world &amp; co</w:t></w:r></w:p><w:p><w:r><w:t>Line 2</w:t></w:r></w:p></w:body></w:document>';
  assert.equal(docxToText(zip({ "word/document.xml": xml })), "Hello world & co\nLine 2");
});
