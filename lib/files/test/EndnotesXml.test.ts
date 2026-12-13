import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../classes/src/Archive.ts';
import { Hyperlink } from '../../components/document/src/Hyperlink.ts';
import type { Paragraph } from '../../components/document/src/Paragraph.ts';
import { parse, serialize } from '../../utilities/src/dom.ts';
import { ContentTypesXml } from '../src/ContentTypesXml.ts';
import { EndnotesXml } from '../src/EndnotesXml.ts';

const ENDNOTES = `<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote><w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote><w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> See </w:t></w:r><w:hyperlink r:id="rId1"><w:r><w:t>the site</w:t></w:r></w:hyperlink></w:p></w:endnote></w:endnotes>`;

function loadEndnotes(): Promise<EndnotesXml> {
	return EndnotesXml.fromArchive(
		new Archive()
			.addTextFile('word/endnotes.xml', ENDNOTES)
			.addTextFile(
				'word/_rels/endnotes.xml.rels',
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`
			),
		new ContentTypesXml('[Content_Types].xml'),
		'word/endnotes.xml'
	);
}

describe('Endnotes read from a DOCX archive', () => {
	it('loads each note under its id, resolving relationships through endnotes.xml.rels', async () => {
		const endnotes = await loadEndnotes();

		const [paragraph] = (endnotes.get(1)?.content ?? []) as Paragraph[];
		const hyperlink = paragraph?.children.find(
			(child) => child instanceof Hyperlink
		);
		expect(hyperlink?.props.url).toBe('https://example.com/');
	});

	it('leaves out the separator notes', async () => {
		const endnotes = await loadEndnotes();

		expect(endnotes.get(-1)).toBeUndefined();
		expect(endnotes.get(0)).toBeUndefined();
	});

	it('writes the part back as it was read', async () => {
		const endnotes = await loadEndnotes();

		expect(serialize(await endnotes.$$$toNode())).toBe(
			serialize(parse(ENDNOTES))
		);
	});

	it('writes the relationships of its notes back with the part', async () => {
		const endnotes = await loadEndnotes();

		const archive = new Archive();
		await endnotes.addToArchive(archive);

		expect(archive.hasFile('word/endnotes.xml')).toBe(true);
		expect(archive.hasFile('word/_rels/endnotes.xml.rels')).toBe(true);
		const relationships = await archive.readText(
			'word/_rels/endnotes.xml.rels'
		);
		expect(relationships).toContain('Id="rId1"');
		expect(relationships).toContain('Target="https://example.com/"');
		expect(relationships).toContain('TargetMode="External"');
	});
});
