import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../../classes/src/Archive.ts';
import type { ComponentContext } from '../../../classes/src/Component.ts';
import type { FileMime, RelationshipType } from '../../../enums.ts';
import { ContentTypesXml } from '../../../files/src/ContentTypesXml.ts';
import { RelationshipsXml } from '../../../files/src/RelationshipsXml.ts';
import { create, serialize } from '../../../utilities/src/dom.ts';
import { NamespaceUri } from '../../../utilities/src/namespaces.ts';
import { DeletedText } from '../../track-changes/src/DeletedText.ts';
import { EmbeddedObject } from '../src/EmbeddedObject.ts';
import { Text } from '../src/Text.ts';

const OFFICE_RELATIONSHIPS =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument';

const NS = `xmlns:w="${NamespaceUri.w}" xmlns:r="${NamespaceUri.r}" xmlns:v="${NamespaceUri.v}" xmlns:o="${NamespaceUri.o}"`;

function oleObject(attributes: string) {
	return `
		<w:object ${NS} w:dxaOrig="1440" w:dyaOrig="1440">
			<v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:72pt;height:72pt" />
			<o:OLEObject Type="Embed" DrawAspect="Icon" ShapeID="_x0000_i1025" ${attributes} />
		</w:object>`;
}

const ole = oleObject('ProgID="Package" r:id="rId7"');
const embeddedPackage = oleObject('ProgID="Word.Document.12" r:id="rId8"');

function relationship(
	id: string,
	name: string,
	target: string,
	isExternal = false
) {
	return {
		id,
		type: `${OFFICE_RELATIONSHIPS}/${name}` as RelationshipType,
		target,
		isExternal,
		isBinary: false,
	};
}

function createContext({
	withContentTypes = true,
}: { withContentTypes?: boolean } = {}): ComponentContext {
	const contentTypes = new ContentTypesXml('[Content_Types].xml');
	contentTypes.addDefault(
		'bin',
		`${OFFICE_CONTENT_TYPE}.oleObject` as FileMime
	);
	contentTypes.addDefault(
		'docx',
		`${OFFICE_CONTENT_TYPE}.wordprocessingml.document` as FileMime
	);
	return {
		archive: new Archive(),
		relationships: new RelationshipsXml('word/_rels/document.xml.rels', [
			relationship('rId7', 'oleObject', 'word/embeddings/oleObject1.bin'),
			relationship(
				'rId8',
				'package',
				'word/embeddings/Microsoft_Word_Document1.docx'
			),
			relationship(
				'rId9',
				'oleObject',
				'file:///C:/linked/sheet.xlsx',
				true
			),
		]),
		contentTypes: withContentTypes ? contentTypes : undefined,
	};
}

function readObject(object: string, context = createContext()) {
	const text = Text.fromNode(
		create(`<w:r ${NS}><w:t>Before</w:t>${object}</w:r>`),
		context
	);
	return text.children.find(
		(child): child is EmbeddedObject => child instanceof EmbeddedObject
	);
}

describe('EmbeddedObject', () => {
	it('reads an OLE object with its binary part', () => {
		expect(readObject(ole)?.props).toEqual({
			kind: 'ole',
			progId: 'Package',
			part: {
				relationshipId: 'rId7',
				relationshipType: `${OFFICE_RELATIONSHIPS}/oleObject`,
				location: 'word/embeddings/oleObject1.bin',
				fileName: 'oleObject1.bin',
				extension: '.bin',
				contentType: `${OFFICE_CONTENT_TYPE}.oleObject`,
				isExternal: false,
			},
		});
	});

	it('reads an embedded package with its file name and extension', () => {
		expect(readObject(embeddedPackage)?.props).toEqual({
			kind: 'package',
			progId: 'Word.Document.12',
			part: {
				relationshipId: 'rId8',
				relationshipType: `${OFFICE_RELATIONSHIPS}/package`,
				location: 'word/embeddings/Microsoft_Word_Document1.docx',
				fileName: 'Microsoft_Word_Document1.docx',
				extension: '.docx',
				contentType: `${OFFICE_CONTENT_TYPE}.wordprocessingml.document`,
				isExternal: false,
			},
		});
	});

	it('keeps the text of the run next to the object', () => {
		const text = Text.fromNode(
			create(`<w:r ${NS}><w:t>Before</w:t>${ole}</w:r>`),
			createContext()
		);

		expect(text.children[0]).toBe('Before');
		expect(text.children[1]).toBeInstanceOf(EmbeddedObject);
	});

	it('reads an object in a deleted run', () => {
		const deleted = DeletedText.fromNode(
			create(`<w:r ${NS}><w:delText>Gone</w:delText>${ole}</w:r>`),
			createContext()
		);

		expect(deleted.children[1]).toBeInstanceOf(EmbeddedObject);
	});

	it('has no content type when the context has no content types', () => {
		const object = readObject(
			embeddedPackage,
			createContext({ withContentTypes: false })
		);

		expect(object?.props.part?.extension).toBe('.docx');
		expect(object?.props.part?.contentType).toBe(null);
	});

	it('has no content type for a linked object', () => {
		const object = readObject(
			oleObject('ProgID="Excel.Sheet.12" r:id="rId9"')
		);

		expect(object?.props.part).toEqual(
			expect.objectContaining({
				location: 'file:///C:/linked/sheet.xlsx',
				extension: '.xlsx',
				contentType: null,
				isExternal: true,
			})
		);
	});

	it('has no part when the document has no such relationship', () => {
		const object = readObject(oleObject('ProgID="Package" r:id="rId404"'));

		expect(object?.props.kind).toBe('ole');
		expect(object?.props.part).toBe(null);
	});

	it('has no part when the object has no relationship ID', () => {
		expect(readObject(oleObject('ProgID="Package"'))?.props.part).toBe(
			null
		);
	});

	it('has no extension when the file name has none', () => {
		const context = createContext();
		context.relationships?.meta.push(
			relationship('rId10', 'oleObject', 'word/embeddings/blob')
		);
		const object = readObject(oleObject('r:id="rId10"'), context);

		expect(object?.props.part?.fileName).toBe('blob');
		expect(object?.props.part?.extension).toBe(null);
		expect(object?.props.progId).toBe(null);
	});

	it('writes the object back as it was read', async () => {
		const text = Text.fromNode(
			create(`<w:r ${NS}>${embeddedPackage}</w:r>`),
			createContext()
		);
		const written = serialize(await text.toNode([]));

		expect(written).toContain('<object ');
		expect(written).toContain('ProgID="Word.Document.12"');
		expect(written).toContain('r:id="rId8"');
	});

	it('cannot be written when it was not read from a document', () => {
		const object = new EmbeddedObject({
			kind: 'ole',
			progId: null,
			part: null,
		});

		expect(() => object.toNode([])).toThrow();
	});
});
