import { describe, expect, it } from 'vitest';
import { parsePackageXml, serializeXmlDoc } from '../packageXml';

describe('Office package XML source preservation', () => {
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="no"?>\r\n';
  for (const tag of ['hp:t', 'w:t', 'a:t', 't', 'v', 'f']) {
    it('preserves untouched XML bytes in ' + tag, () => {
      const input = head + "<part xmlns:hp='urn:h' xmlns:w='urn:w' xmlns:a='urn:a' >\r\n" +
        '<' + tag + '>&#x41;&#38;B</' + tag + ">\r\n <empty />\r\n" +
        '<' + tag + " flag='1' >대기</" + tag + '></part>\r\n';
      const doc = parsePackageXml(input);
      doc.getElementsByTagName(tag)[1].textContent = '완료 & <확인';
      expect(serializeXmlDoc(doc)).toBe(input.replace('대기', '완료 &amp; &lt;확인'));
    });
  }
  it('retains the original declaration but never drops structural or attribute changes', () => {
    const doc = parsePackageXml(head + "<p><t>same</t><t>same</t></p>");
    doc.documentElement.lastElementChild!.textContent = 'changed';
    doc.documentElement.setAttribute('mark', '1');
    const saved = serializeXmlDoc(doc);
    expect(saved.startsWith(head)).toBe(true);
    const restored = parsePackageXml(saved);
    expect(restored.documentElement.getAttribute('mark')).toEqual('1');
    expect(restored.documentElement.textContent).toEqual('samechanged');
  });
  it('does not invent a declaration or change a lookalike field in a comment', () => {
    const doc = parsePackageXml('<p><!-- <t>same</t> --><t>same</t></p>');
    doc.documentElement.lastElementChild!.textContent = 'ok';
    expect(serializeXmlDoc(doc)).toEqual('<p><!-- <t>same</t> --><t>ok</t></p>');
  });
});
