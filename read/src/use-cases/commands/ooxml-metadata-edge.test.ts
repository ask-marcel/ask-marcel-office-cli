import { describe, expect, it } from 'bun:test';
import type { OoxmlZip } from '../ports/converters.ts';
import { extractAppProps, extractCoreProps, extractCustomProps, extractExternalRels } from './ooxml-metadata.ts';

// A package as its parts, by path.
const zipOf = (parts: Readonly<Record<string, string>>): OoxmlZip => ({ read: (path) => parts[path], list: () => Object.keys(parts) });

const core = (children: string): OoxmlZip => zipOf({ 'docProps/core.xml': `<cp:coreProperties xmlns:cp="c" xmlns:dc="d">${children}</cp:coreProperties>` });
const custom = (properties: string): OoxmlZip => zipOf({ 'docProps/custom.xml': `<Properties>${properties}</Properties>` });
const relation = (type: string): string => `<Relationship Id="r1" Type="${type}" Target="https://example.com/x" TargetMode="External"/>`;

describe('the properties of a file', () => {
  it('are only the properties, also when the XML has line breaks between them', () => {
    expect(extractCoreProps(core('\n  <dc:creator>Jordan</dc:creator>\n  <dc:title>Q4</dc:title>\n'))).toEqual({ creator: 'Jordan', title: 'Q4' });
  });

  it('leave out a property with no value', () => {
    expect(extractCoreProps(core('<dc:creator></dc:creator><dc:title>Q4</dc:title>'))).toEqual({ title: 'Q4' });
  });

  it('have their name with no prefix, whatever prefix the writer of the file chose', () => {
    expect(extractCoreProps(core('<d:title>Q4</d:title><keywords>offer</keywords>'))).toEqual({ title: 'Q4', keywords: 'offer' });
  });

  it('hold the text of a value that is in a vt:variant with no text type', () => {
    expect(extractAppProps(zipOf({ 'docProps/app.xml': '<Properties><HeadingPairs><vt:vector><vt:variant>Sheets</vt:variant></vt:vector></HeadingPairs></Properties>' }))).toEqual({
      HeadingPairs: 'Sheets',
    });
  });
});

describe('the custom properties of a file', () => {
  it('have an empty value when the file gives none: never an attribute, a line break or another text', () => {
    const empty = '<property fmtid="{x}" pid="2" name="Client">\n  <vt:lpwstr></vt:lpwstr>\n</property>';

    expect(extractCustomProps(custom(empty))).toEqual([{ name: 'Client', value: '' }]);
    expect(extractCustomProps(custom('<property fmtid="{x}" pid="2" name="Client"></property>'))).toEqual([{ name: 'Client', value: '' }]);
  });

  it('have the first value that is there', () => {
    const several = '<property name="Client"><vt:empty></vt:empty><vt:lpwstr>ACME</vt:lpwstr><vt:bool>true</vt:bool></property>';

    expect(extractCustomProps(custom(several))).toEqual([{ name: 'Client', value: 'ACME' }]);
  });

  it('are left out with no name', () => {
    expect(extractCustomProps(custom('<property pid="2"><vt:lpwstr>ACME</vt:lpwstr></property><property name="Client"><vt:lpwstr>ACME</vt:lpwstr></property>'))).toEqual([
      { name: 'Client', value: 'ACME' },
    ]);
  });
});

describe('the outside addresses of a file', () => {
  it('have the last part of their type, also for a short type or one with no slash', () => {
    const zip = zipOf({ '_rels/.rels': `<Relationships>${relation('x/hyperlink')}${relation('image')}</Relationships>` });

    expect(extractExternalRels(zip).map((one) => one.type)).toEqual(['hyperlink', 'image']);
  });

  it('come only from the parts that hold relations', () => {
    const text = `<Relationships>${relation('a/hyperlink')}</Relationships>`;

    expect(extractExternalRels(zipOf({ 'customXml/item1.xml': text, 'word/_rels/document.xml.rels': text })).map((one) => one.source)).toEqual(['word/_rels/document.xml.rels']);
  });
});
