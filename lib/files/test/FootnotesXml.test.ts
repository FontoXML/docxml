import { expect } from 'std/expect';
import { beforeAll, describe, it } from 'std/testing/bdd';
import { Archive } from '../../classes/src/Archive.ts';
import { Cell } from '../../components/document/src/Cell.ts';
import { Hyperlink } from '../../components/document/src/Hyperlink.ts';
import { Image } from '../../components/document/src/Image.ts';
import { Paragraph } from '../../components/document/src/Paragraph.ts';
import { Row } from '../../components/document/src/Row.ts';
import { Table } from '../../components/document/src/Table.ts';
import { Text } from '../../components/document/src/Text.ts';
import { serialize } from '../../utilities/src/dom.ts';
import { cm, pt } from '../../utilities/src/length.ts';
import { archive, normalizeXml } from '../../utilities/src/tests.ts';
import { ContentTypesXml } from '../src/ContentTypesXml.ts';
import { FootnotesXml } from '../src/FootnotesXml.ts';

describe('Footnotes', () => {
	let contentTypes: ContentTypesXml;
	let footnotes: FootnotesXml;

	beforeAll(async () => {
		const arch = await archive('../assets/simple.docx');
		contentTypes = await ContentTypesXml.fromArchive(
			arch,
			'[Content_Types].xml'
		);
		footnotes = await FootnotesXml.fromArchive(
			arch,
			contentTypes,
			'word/footnotes.xml'
		);
	});

	it('Newly created footnotes are empty', () => {
		expect(footnotes.isEmpty()).toBe(true);
	});

	it('serializes correctly if there are no footnotes (the two default ones must be there)', async () => {
		expect(serialize(await footnotes.$$$toNode())).toBe(
			normalizeXml(`<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:footnote w:id="-1" w:type="separator">
					<w:p>
						<w:r>
							<w:separator/>
						</w:r>
					</w:p>
				</w:footnote>
				<w:footnote w:id="0" w:type="continuationSeparator">
					<w:p>
						<w:r>
							<w:continuationSeparator/>
						</w:r>
					</w:p>
				</w:footnote>
			</w:footnotes>`)
		);
	});

	it('can add a footnote with minimum information', async () => {
		footnotes.$$$clearFootnotes();
		const footnoteId = await footnotes.add([], 'MyStyle');
		const expectedFootnote = `<w:footnote w:id="${footnoteId}"><w:p><w:r><w:rPr><w:rStyle w:val="MyStyle"/></w:rPr><w:footnoteRef/></w:r></w:p></w:footnote>`;

		expect(serialize(await footnotes.$$$toNode())).toBe(
			normalizeXml(`<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:footnote w:id="-1" w:type="separator">
					<w:p>
						<w:r>
							<w:separator/>
						</w:r>
					</w:p>
				</w:footnote>
				<w:footnote w:id="0" w:type="continuationSeparator">
					<w:p>
						<w:r>
							<w:continuationSeparator/>
						</w:r>
					</w:p>
				</w:footnote>
				${expectedFootnote}
			</w:footnotes>	
			`)
		);
	});

	it('can add a footnote with paragraphs', async () => {
		footnotes.$$$clearFootnotes();
		const footnoteId = await footnotes.add(
			[new Paragraph({}, new Text({}, 'Hello, this is a footnote.'))],
			'MyStyle'
		);
		const expectedFootnote = `
			<w:footnote w:id="${footnoteId}">
				<w:p>
					<w:r>
						<w:rPr>
							<w:rStyle w:val="MyStyle"/>
						</w:rPr>
						<w:footnoteRef/>
					</w:r>
					<w:r>
						<w:t xml:space="preserve"> Hello, this is a footnote.</w:t>
					</w:r>
				</w:p>
			</w:footnote>`;

		expect(serialize(await footnotes.$$$toNode())).toBe(
			normalizeXml(`<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:footnote w:id="-1" w:type="separator">
					<w:p>
						<w:r>
							<w:separator/>
						</w:r>
					</w:p>
				</w:footnote>
				<w:footnote w:id="0" w:type="continuationSeparator">
					<w:p>
						<w:r>
							<w:continuationSeparator/>
						</w:r>
					</w:p>
				</w:footnote>
				${expectedFootnote}
			</w:footnotes>	
			`)
		);
	});

	it('can add a footnote with multiple paragraphs', async () => {
		footnotes.$$$clearFootnotes();

		const footnoteId = await footnotes.add(
			[
				new Paragraph({}, new Text({}, 'Hello, this is a footnote 1.')),
				new Paragraph({}, new Text({}, 'Hello, this is a footnote 2.')),
			],
			'MyStyle'
		);
		const expectedFootnote = `
			<w:footnote w:id="${footnoteId}">
				<w:p>
					<w:r>
						<w:rPr>
							<w:rStyle w:val="MyStyle"/>
						</w:rPr>
						<w:footnoteRef/>
					</w:r>
					<w:r>
						<w:t xml:space="preserve"> Hello, this is a footnote 1.</w:t>
					</w:r>
				</w:p>
				<w:p>
					<w:r>
						<w:t xml:space="preserve">Hello, this is a footnote 2.</w:t>
					</w:r>
				</w:p>
			</w:footnote>`;

		expect(serialize(await footnotes.$$$toNode())).toBe(
			normalizeXml(`<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:footnote w:id="-1" w:type="separator">
					<w:p>
						<w:r>
							<w:separator/>
						</w:r>
					</w:p>
				</w:footnote>
				<w:footnote w:id="0" w:type="continuationSeparator">
					<w:p>
						<w:r>
							<w:continuationSeparator/>
						</w:r>
					</w:p>
				</w:footnote>
				${expectedFootnote}
			</w:footnotes>	
			`)
		);
	});

	it('can add a footnote with tables', async () => {
		footnotes.$$$clearFootnotes();

		const footnoteId = await footnotes.add(
			[
				new Table(
					{
						columnWidths: [cm(3)],
						cellPadding: {
							top: pt(6),
							bottom: pt(6),
							start: pt(6),
							end: pt(6),
						},
						borders: {
							bottom: {
								color: '666666',
								width: pt(1),
								type: 'single',
							},
							start: {
								color: '666666',
								width: pt(1),
								type: 'single',
							},
							top: {
								color: '666666',
								width: pt(1),
								type: 'single',
							},
							end: {
								color: '666666',
								width: pt(1),
								type: 'single',
							},
							insideH: {
								color: 'CCCCCC',
								width: pt(1),
								type: 'dashed',
							},
							insideV: {
								color: 'CCCCCC',
								width: pt(1),
								type: 'dashed',
							},
						},
					},
					new Row(
						{},
						new Cell(
							{},
							new Paragraph(
								{},
								new Text(
									{ style: 'Text' },
									'This is a table cell'
								)
							)
						)
					)
				),
			],
			'MyStyle'
		);
		const expectedFootnote = `
			<w:footnote w:id="${footnoteId}">
				<w:p>
					<w:r>
						<w:rPr>
							<w:rStyle w:val="MyStyle"/>
						</w:rPr>
						<w:footnoteRef/>
					</w:r>
				</w:p>
				<w:tbl><w:tblPr><w:tblCellMar><w:top w:w="120" w:type="dxa"/><w:bottom w:w="120" w:type="dxa"/><w:start w:w="120" w:type="dxa"/><w:end w:w="120" w:type="dxa"/></w:tblCellMar><w:tblBorders><w:top w:val="single" w:sz="8" w:color="666666"/><w:start w:val="single" w:sz="8" w:color="666666"/><w:bottom w:val="single" w:sz="8" w:color="666666"/><w:end w:val="single" w:sz="8" w:color="666666"/><w:insideH w:val="dashed" w:sz="8" w:color="CCCCCC"/><w:insideV w:val="dashed" w:sz="8" w:color="CCCCCC"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="1701"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1701" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:rStyle w:val="Text"/></w:rPr><w:t xml:space="preserve">This is a table cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
			</w:footnote>`;

		expect(serialize(await footnotes.$$$toNode())).toBe(
			normalizeXml(`<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:footnote w:id="-1" w:type="separator">
					<w:p>
						<w:r>
							<w:separator/>
						</w:r>
					</w:p>
				</w:footnote>
				<w:footnote w:id="0" w:type="continuationSeparator">
					<w:p>
						<w:r>
							<w:continuationSeparator/>
						</w:r>
					</w:p>
				</w:footnote>
				${expectedFootnote}
			</w:footnotes>	
			`)
		);
	});

	it('Images are added with correct relationships', async () => {
		const image = new Image({
			data: Deno.readFile('assets/spacekees.jpeg'),
			width: cm(2.54),
			height: cm(2.54),
			title: 'Title',
			alt: 'Alt',
		});
		await footnotes.add(new Paragraph({}, new Text({}, image)), 'MyStyle');

		// A _rels file is created for our footnotes.
		expect(footnotes.relationships.location).toBe(
			'word/_rels/footnotes.xml.rels'
		);

		// That _rels file contains a reference to our image.
		// This should be our only RelationshipsXml file at this point, so we can use meta[0].
		expect(footnotes.relationships.meta[0].id).toBe(
			image.meta.relationshipId
		);

		expect(footnotes.relationships.meta[0].target).toBe(
			image.meta.location
		);
	});
});

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function footnotesArchive(footnotes: string, rels?: string): Archive {
	const archive = new Archive().addTextFile(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${W_NS}" xmlns:r="${R_NS}">
			<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
			<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
			${footnotes}
		</w:footnotes>`
	);
	return rels
		? archive.addTextFile(
				'word/_rels/footnotes.xml.rels',
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`
			)
		: archive;
}

function loadFootnotes(archive: Archive): Promise<FootnotesXml> {
	return FootnotesXml.fromArchive(
		archive,
		new ContentTypesXml('[Content_Types].xml'),
		'word/footnotes.xml'
	);
}

function textOf(component: Paragraph | Table): string[] {
	return component.children.flatMap((child) =>
		child instanceof Text
			? child.children.filter((c) => typeof c === 'string')
			: []
	);
}

describe('Footnotes read from a DOCX archive', () => {
	it('loads each note under the id the document references it by, without a footnotes.xml.rels', async () => {
		const footnotes = await loadFootnotes(
			footnotesArchive(`
				<w:footnote w:id="1"><w:p>
					<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>
					<w:r><w:t xml:space="preserve"> First note</w:t></w:r>
				</w:p></w:footnote>
				<w:footnote w:id="7">
					<w:p><w:r><w:t>Second note, first paragraph</w:t></w:r></w:p>
					<w:p><w:r><w:t>Second note, second paragraph</w:t></w:r></w:p>
				</w:footnote>
			`)
		);

		expect(footnotes.isEmpty()).toBe(false);

		const first = footnotes.get(1);
		expect(first?.style).toBe('FootnoteReference');
		expect(first?.content.map(textOf)).toEqual([[' First note']]);

		expect(footnotes.get(7)?.content.map(textOf)).toEqual([
			['Second note, first paragraph'],
			['Second note, second paragraph'],
		]);
	});

	it('leaves out the separator notes', async () => {
		const footnotes = await loadFootnotes(
			footnotesArchive(
				`<w:footnote w:id="1"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:footnote>`
			)
		);

		expect(footnotes.get(-1)).toBeUndefined();
		expect(footnotes.get(0)).toBeUndefined();
	});

	it('keeps a table in a note as a table', async () => {
		const footnotes = await loadFootnotes(
			footnotesArchive(`
				<w:footnote w:id="1">
					<w:p><w:r><w:t>Before</w:t></w:r></w:p>
					<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
				</w:footnote>
			`)
		);

		const content = footnotes.get(1)?.content ?? [];
		expect(content.map((child) => child.constructor.name)).toEqual([
			'Paragraph',
			'Table',
		]);
	});

	it('resolves relationships in a note through footnotes.xml.rels', async () => {
		const footnotes = await loadFootnotes(
			footnotesArchive(
				`<w:footnote w:id="1"><w:p>
					<w:hyperlink r:id="rId1"><w:r><w:t>Link</w:t></w:r></w:hyperlink>
				</w:p></w:footnote>`,
				`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>`
			)
		);

		const [paragraph] = footnotes.get(1)?.content ?? [];
		const [hyperlink] = paragraph?.children ?? [];
		expect(hyperlink).toBeInstanceOf(Hyperlink);
		expect((hyperlink as Hyperlink).props.url).toBe('https://example.com/');
	});

	it('writes a loaded note back as it was read', async () => {
		const footnotes = await loadFootnotes(
			footnotesArchive(`
				<w:footnote w:id="1"><w:p>
					<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>
					<w:r><w:t xml:space="preserve"> Numbered note</w:t></w:r>
				</w:p></w:footnote>
				<w:footnote w:id="2"><w:p>
					<w:r><w:t>*</w:t></w:r>
					<w:r><w:t xml:space="preserve"> Custom mark note</w:t></w:r>
				</w:p></w:footnote>
			`)
		);

		const first = serialize(await footnotes.$$$toNode());
		const second = serialize(await footnotes.$$$toNode());
		expect(second).toBe(first);

		const written = await loadFootnotes(
			new Archive().addTextFile('word/footnotes.xml', first)
		);
		expect(written.get(1)?.style).toBe('FootnoteReference');
		expect(written.get(1)?.content.map(textOf)).toEqual([
			[' Numbered note'],
		]);
		expect(written.get(2)?.content.map(textOf)).toEqual([
			['*', ' Custom mark note'],
		]);
		expect(written.get(2)?.style).toBeUndefined();
	});

	it('writes the same runs for a note each time it is loaded and saved again', async () => {
		let xml = serialize(
			await (
				await loadFootnotes(
					footnotesArchive(`
						<w:footnote w:id="1"><w:p>
							<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>
							<w:r><w:t xml:space="preserve"> Numbered note</w:t></w:r>
						</w:p></w:footnote>
					`)
				)
			).$$$toNode()
		);
		const firstSave = xml;
		expect(firstSave).toContain(
			'<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Numbered note</w:t></w:r></w:p>'
		);

		for (let round = 0; round < 3; round++) {
			const reloaded = await loadFootnotes(
				new Archive().addTextFile('word/footnotes.xml', xml)
			);
			xml = serialize(await reloaded.$$$toNode());
			expect(xml).toBe(firstSave);
		}
	});
});
