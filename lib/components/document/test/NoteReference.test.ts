import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../../classes/src/Archive.ts';
import { Docx } from '../../../Docx.ts';
import { serialize } from '../../../utilities/src/dom.ts';
import { normalizeXml } from '../../../utilities/src/tests.ts';
import { NoteReference } from '../src/NoteReference.ts';
import type { Paragraph } from '../src/Paragraph.ts';
import type { Table } from '../src/Table.ts';
import { Text } from '../src/Text.ts';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function docxArchive(body: string, footnotes: string, endnotes = ''): Archive {
	return new Archive()
		.addTextFile(
			'[Content_Types].xml',
			`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
				<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
				<Default Extension="xml" ContentType="application/xml"/>
				<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
				<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
				<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>
			</Types>`
		)
		.addTextFile(
			'_rels/.rels',
			`<Relationships xmlns="${RELS_NS}">
				<Relationship Id="rId1" Type="${REL_TYPE}/officeDocument" Target="word/document.xml"/>
			</Relationships>`
		)
		.addTextFile(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="${RELS_NS}">
				<Relationship Id="rId1" Type="${REL_TYPE}/footnotes" Target="footnotes.xml"/>
				<Relationship Id="rId2" Type="${REL_TYPE}/endnotes" Target="endnotes.xml"/>
			</Relationships>`
		)
		.addTextFile(
			'word/document.xml',
			`<w:document xmlns:w="${W_NS}"><w:body>${body}</w:body></w:document>`
		)
		.addTextFile(
			'word/footnotes.xml',
			`<w:footnotes xmlns:w="${W_NS}">
				<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
				<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
				${footnotes}
			</w:footnotes>`
		)
		.addTextFile(
			'word/endnotes.xml',
			`<w:endnotes xmlns:w="${W_NS}">
				<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>
				<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>
				${endnotes}
			</w:endnotes>`
		);
}

async function firstParagraphRuns(docx: Docx): Promise<Text[]> {
	const [paragraph] = await docx.document.children;
	return (paragraph as Paragraph).children.filter(
		(child): child is Text => child instanceof Text
	);
}

async function readRuns(
	body: string,
	footnotes = '',
	endnotes = ''
): Promise<Text[]> {
	return firstParagraphRuns(
		await Docx.fromArchive(docxArchive(body, footnotes, endnotes))
	);
}

function noteReferenceIn(run: Text): NoteReference {
	const reference = run.children.find(
		(child): child is NoteReference => child instanceof NoteReference
	);
	if (!reference) {
		throw new Error('The run holds no note reference');
	}
	return reference;
}

function textOf(block: Paragraph | Table): string {
	return block.children
		.flatMap((child) => (child instanceof Text ? child.children : []))
		.filter((child) => typeof child === 'string')
		.join('');
}

describe('NoteReference', () => {
	it('reads a footnote reference with the blocks of its note', async () => {
		const [host, referenceRun] = await readRuns(
			`<w:p>
				<w:r><w:t>Host</w:t></w:r>
				<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>
			</w:p>`,
			`<w:footnote w:id="1"><w:p>
				<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>
				<w:r><w:t xml:space="preserve"> The note</w:t></w:r>
			</w:p></w:footnote>`
		);

		expect(host.children).toEqual(['Host']);
		expect(referenceRun.props.style).toBe('FootnoteReference');

		const reference = noteReferenceIn(referenceRun);
		expect(reference.props).toEqual({
			type: 'footnote',
			id: 1,
			customMarkFollows: false,
			customMark: null,
		});
		expect(reference.content.map(textOf)).toEqual([' The note']);
	});

	it('takes a custom mark into the reference, not into the run', async () => {
		const [referenceRun] = await readRuns(
			`<w:p>
				<w:r>
					<w:footnoteReference w:customMarkFollows="1" w:id="1"/>
					<w:t>*</w:t>
					<w:t xml:space="preserve"> after</w:t>
				</w:r>
			</w:p>`,
			`<w:footnote w:id="1"><w:p><w:r><w:t>*</w:t></w:r><w:r><w:t xml:space="preserve"> The note</w:t></w:r></w:p></w:footnote>`
		);

		const reference = noteReferenceIn(referenceRun);
		expect(reference.props.customMarkFollows).toBe(true);
		expect(reference.props.customMark).toBe('*');
		expect(referenceRun.children).toEqual([reference, ' after']);
	});

	it('gives the blocks of a note holding a list in document order', async () => {
		const [referenceRun] = await readRuns(
			`<w:p><w:r><w:footnoteReference w:id="2"/></w:r></w:p>`,
			`<w:footnote w:id="2">
				<w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Intro</w:t></w:r></w:p>
				<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="91"/></w:numPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>
				<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="91"/></w:numPr></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>
			</w:footnote>`
		);

		const content = noteReferenceIn(referenceRun).content as Paragraph[];
		expect(content.map(textOf)).toEqual([' Intro', 'First', 'Second']);
		expect(content.map((block) => block.props.listItem ?? null)).toEqual([
			null,
			{ numbering: 91, depth: 0 },
			{ numbering: 91, depth: 0 },
		]);
	});

	it('reads an endnote reference with the blocks of its endnote', async () => {
		const [referenceRun] = await readRuns(
			`<w:p><w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="1"/></w:r></w:p>`,
			`<w:footnote w:id="1"><w:p><w:r><w:t>Not this footnote</w:t></w:r></w:p></w:footnote>`,
			`<w:endnote w:id="1"><w:p>
				<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteRef/></w:r>
				<w:r><w:t xml:space="preserve"> The endnote</w:t></w:r>
			</w:p></w:endnote>`
		);

		const reference = noteReferenceIn(referenceRun);
		expect(reference.props.type).toBe('endnote');
		expect(reference.content.map(textOf)).toEqual([' The endnote']);
	});

	it('has no content when the package has no such note', async () => {
		const [referenceRun] = await readRuns(
			`<w:p><w:r><w:footnoteReference w:id="9"/></w:r></w:p>`
		);

		expect(noteReferenceIn(referenceRun).content).toEqual([]);
	});

	it('serializes back to the reference and its custom mark', async () => {
		const run = new Text(
			{},
			new NoteReference({
				type: 'footnote',
				id: 3,
				customMarkFollows: true,
				customMark: '†',
			}),
			new NoteReference({ type: 'endnote', id: 4 })
		);

		expect(serialize(await run.toNode([]))).toBe(
			normalizeXml(`
				<r xmlns="${W_NS}">
					<footnoteReference xmlns:ns1="${W_NS}" ns1:customMarkFollows="1" ns1:id="3"/>
					<t xml:space="preserve">†</t>
					<endnoteReference xmlns:ns2="${W_NS}" ns2:id="4"/>
				</r>
			`)
		);
	});

	it('keeps the reference and its note when the document is written again', async () => {
		const loaded = await Docx.fromArchive(
			docxArchive(
				`<w:p><w:r><w:footnoteReference w:customMarkFollows="1" w:id="1"/><w:t>*</w:t></w:r></w:p>`,
				`<w:footnote w:id="1"><w:p><w:r><w:t xml:space="preserve"> The note</w:t></w:r></w:p></w:footnote>`
			)
		);
		const [referenceRun] = await firstParagraphRuns(
			await Docx.fromArchive(await loaded.toArchive())
		);

		const reference = noteReferenceIn(referenceRun);
		expect(reference.props).toEqual({
			type: 'footnote',
			id: 1,
			customMarkFollows: true,
			customMark: '*',
		});
		expect(reference.content.map(textOf)).toEqual([' The note']);
	});
});
