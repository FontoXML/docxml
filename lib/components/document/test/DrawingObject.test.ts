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
import { Image } from '../src/Image.ts';
import { DrawingObject } from '../src/DrawingObject.ts';
import { Text } from '../src/Text.ts';

const OFFICE_RELATIONSHIPS =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml';

const NS = `xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:r="${NamespaceUri.r}"`;

const chart = `
	<w:drawing ${NS}>
		<wp:inline>
			<wp:extent cx="1270000" cy="762000" />
			<wp:docPr id="10" name="Chart 1" descr="Sales per quarter" />
			<a:graphic>
				<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
					<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId9" />
				</a:graphicData>
			</a:graphic>
		</wp:inline>
	</w:drawing>`;

const smartArt = `
	<w:drawing ${NS}>
		<wp:anchor>
			<wp:extent cx="2540000" cy="1270000" />
			<wp:docPr id="11" name="Diagram 1" />
			<a:graphic>
				<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
					<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId5" r:lo="rId6" r:qs="rId7" r:cs="rId8" />
				</a:graphicData>
			</a:graphic>
		</wp:anchor>
	</w:drawing>`;

function relationship(id: string, name: string, target: string) {
	return {
		id,
		type: `${OFFICE_RELATIONSHIPS}/${name}` as RelationshipType,
		target,
		isExternal: false,
		isBinary: false,
	};
}

function createContext({
	withContentTypes = true,
}: { withContentTypes?: boolean } = {}): ComponentContext {
	const contentTypes = new ContentTypesXml('[Content_Types].xml');
	contentTypes.addOverride(
		'word/charts/chart1.xml',
		`${CONTENT_TYPE}.chart+xml` as FileMime
	);
	contentTypes.addOverride(
		'word/diagrams/data1.xml',
		`${CONTENT_TYPE}.diagramData+xml` as FileMime
	);
	return {
		archive: new Archive(),
		relationships: new RelationshipsXml('word/_rels/document.xml.rels', [
			relationship('rId9', 'chart', 'word/charts/chart1.xml'),
			relationship('rId5', 'diagramData', 'word/diagrams/data1.xml'),
			relationship('rId6', 'diagramLayout', 'word/diagrams/layout1.xml'),
		]),
		contentTypes: withContentTypes ? contentTypes : undefined,
	};
}

function readDrawing(drawing: string, context = createContext()) {
	const text = Text.fromNode(
		create(`<w:r ${NS}><w:t>Before</w:t>${drawing}</w:r>`),
		context
	);
	return text.children.find(
		(child): child is DrawingObject => child instanceof DrawingObject
	);
}

describe('DrawingObject', () => {
	it('reads a chart with its part, size and texts', () => {
		const drawing = readDrawing(chart);

		expect(drawing?.props).toEqual({
			kind: 'chart',
			part: {
				relationshipId: 'rId9',
				relationshipType: `${OFFICE_RELATIONSHIPS}/chart`,
				location: 'word/charts/chart1.xml',
				contentType: `${CONTENT_TYPE}.chart+xml`,
				isExternal: false,
			},
			width: expect.objectContaining({ emu: 1270000 }),
			height: expect.objectContaining({ emu: 762000 }),
			title: 'Chart 1',
			alt: 'Sales per quarter',
		});
	});

	it('reads an anchored SmartArt diagram with the part of its data', () => {
		const drawing = readDrawing(smartArt);

		expect(drawing?.props.kind).toBe('diagram');
		expect(drawing?.props.part).toEqual({
			relationshipId: 'rId5',
			relationshipType: `${OFFICE_RELATIONSHIPS}/diagramData`,
			location: 'word/diagrams/data1.xml',
			contentType: `${CONTENT_TYPE}.diagramData+xml`,
			isExternal: false,
		});
		expect(drawing?.props.width.emu).toBe(2540000);
		expect(drawing?.props.alt).toBe(null);
	});

	it('keeps the text of the run next to the drawing', () => {
		const text = Text.fromNode(
			create(`<w:r ${NS}><w:t>Before</w:t>${chart}</w:r>`),
			createContext()
		);

		expect(text.children[0]).toBe('Before');
		expect(text.children[1]).toBeInstanceOf(DrawingObject);
	});

	it('reads a drawing in a deleted run', () => {
		const deleted = DeletedText.fromNode(
			create(`<w:r ${NS}><w:delText>Gone</w:delText>${chart}</w:r>`),
			createContext()
		);

		expect(deleted.children[1]).toBeInstanceOf(DrawingObject);
	});

	it('has no content type when the context has no content types', () => {
		const drawing = readDrawing(
			chart,
			createContext({ withContentTypes: false })
		);

		expect(drawing?.props.part?.location).toBe('word/charts/chart1.xml');
		expect(drawing?.props.part?.contentType).toBe(null);
	});

	it('has no part when the document has no such relationship', () => {
		const drawing = readDrawing(chart, {
			archive: new Archive(),
			relationships: new RelationshipsXml('word/_rels/document.xml.rels'),
		});

		expect(drawing?.props.kind).toBe('chart');
		expect(drawing?.props.part).toBe(null);
	});

	it('does not read a picture', () => {
		const picture = `
			<w:drawing ${NS} xmlns:pic="${NamespaceUri.pic}">
				<wp:inline>
					<wp:extent cx="360000" cy="360000" />
					<a:graphic>
						<a:graphicData uri="${NamespaceUri.pic}">
							<pic:pic><pic:blipFill><a:blip r:embed="rId9" /></pic:blipFill></pic:pic>
						</a:graphicData>
					</a:graphic>
				</wp:inline>
			</w:drawing>`;

		expect(DrawingObject.matchesNode(create(picture))).toBe(false);
		expect(Image.matchesNode(create(picture))).toBe(true);
		expect(DrawingObject.matchesNode(create(chart))).toBe(true);
	});

	it('writes the drawing back as it was read', async () => {
		const text = Text.fromNode(
			create(`<w:r ${NS}>${smartArt}</w:r>`),
			createContext()
		);
		const written = await text.toNode([]);

		expect(serialize(written)).toContain('<dgm:relIds');
		expect(serialize(written)).toContain('r:dm="rId5"');
		expect(serialize(written)).toContain('<wp:anchor ');
	});

	it('cannot be written when it was not read from a document', () => {
		const drawing = new DrawingObject({
			kind: 'chart',
			part: null,
			width: readDrawing(chart)?.props.width as never,
			height: readDrawing(chart)?.props.height as never,
		});

		expect(() => drawing.toNode([])).toThrow();
	});
});
