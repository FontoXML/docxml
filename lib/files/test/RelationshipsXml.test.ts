import { expect } from 'std/expect';
import { beforeAll, describe, it } from 'std/testing/bdd';

import { Docx } from '../../Docx.ts';
import { FileLocation } from '../../enums.ts';
import { serialize } from '../../utilities/src/dom.ts';
import { archive, normalizeXml } from '../../utilities/src/tests.ts';
import { ContentTypesXml } from '../src/ContentTypesXml.ts';
import { RelationshipsXml } from '../src/RelationshipsXml.ts';

describe('Relationships', () => {
	let relationships: RelationshipsXml;
	let contentTypes: ContentTypesXml;
	beforeAll(async () => {
		const arch = await archive('../assets/simple.docx');
		contentTypes = await ContentTypesXml.fromArchive(
			arch,
			'[Content_Types].xml'
		);
		relationships = await RelationshipsXml.fromArchive(
			arch,
			contentTypes,
			'_rels/.rels'
		);
	});

	it('serializes correctly', async () => {
		// @TODO include an "external" relationship
		expect(serialize(await relationships.$$$toNode())).toBe(
			normalizeXml(`
				<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
					<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
					<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
					<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
				</Relationships>
			`)
		);
	});
});

const OFFICE_DOCUMENT_RELATIONSHIPS =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MICROSOFT_RELATIONSHIPS = 'http://schemas.microsoft.com/office';

type OpaquePart = {
	name: string;
	relationshipType: string;
	/** The .rels file that holds the relationship */
	relationshipsLocation: string;
	/** The part's location, from the root of the package */
	location: string;
	contentType: string;
	/** Registered as a default for the extension instead of an override for the part */
	isDefaultContentType?: boolean;
};

const OPAQUE_PARTS: OpaquePart[] = [
	{
		name: 'chart',
		relationshipType: `${OFFICE_DOCUMENT_RELATIONSHIPS}/chart`,
		relationshipsLocation: 'word/_rels/document.xml.rels',
		location: 'word/charts/chart1.xml',
		contentType:
			'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
	},
	{
		name: 'SmartArt diagram data',
		relationshipType: `${OFFICE_DOCUMENT_RELATIONSHIPS}/diagramData`,
		relationshipsLocation: 'word/_rels/document.xml.rels',
		location: 'word/diagrams/data1.xml',
		contentType:
			'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml',
	},
	{
		name: 'OLE object',
		relationshipType: `${OFFICE_DOCUMENT_RELATIONSHIPS}/oleObject`,
		relationshipsLocation: 'word/_rels/document.xml.rels',
		location: 'word/embeddings/oleObject1.bin',
		contentType: 'application/vnd.openxmlformats-officedocument.oleObject',
		isDefaultContentType: true,
	},
	{
		name: 'embedded package',
		relationshipType: `${OFFICE_DOCUMENT_RELATIONSHIPS}/package`,
		relationshipsLocation: 'word/_rels/document.xml.rels',
		location: 'word/embeddings/Doc1.docx',
		contentType:
			'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		isDefaultContentType: true,
	},
	{
		name: 'web extension task panes',
		relationshipType: `${MICROSOFT_RELATIONSHIPS}/2011/relationships/webextensiontaskpanes`,
		relationshipsLocation: FileLocation.relationships,
		location: 'word/webextensions/taskpanes.xml',
		contentType: 'application/vnd.ms-office.webextensiontaskpanes+xml',
	},
	{
		name: 'intelligence',
		relationshipType: `${MICROSOFT_RELATIONSHIPS}/2020/10/relationships/intelligence`,
		relationshipsLocation: 'word/_rels/document.xml.rels',
		location: 'word/intelligence2.xml',
		contentType: 'application/vnd.ms-office.intelligence+xml',
	},
	{
		name: 'document tasks',
		relationshipType: `${MICROSOFT_RELATIONSHIPS}/2019/05/relationships/documenttasks`,
		relationshipsLocation: 'word/_rels/document.xml.rels',
		location: 'word/tasks.xml',
		contentType: 'application/vnd.ms-office.documenttasks+xml',
	},
	{
		name: 'extensible comments',
		relationshipType: `${MICROSOFT_RELATIONSHIPS}/2018/08/relationships/commentsExtensible`,
		relationshipsLocation: 'word/_rels/document.xml.rels',
		location: 'word/commentsExtensible.xml',
		contentType:
			'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml',
	},
	{
		name: 'arbitrary unknown type',
		relationshipType: 'https://example.com/relationships/made-up',
		relationshipsLocation: 'word/_rels/document.xml.rels',
		location: 'word/made-up/part.dat',
		contentType: 'application/octet-stream',
		isDefaultContentType: true,
	},
];

async function createArchiveWithOpaquePart(
	part: OpaquePart,
	bytes: Uint8Array
) {
	const archive = await Docx.fromNothing().toArchive();
	const insertBefore = async (
		location: string,
		closingTag: string,
		xml: string
	) =>
		archive.addTextFile(
			location,
			(await archive.readText(location)).replace(
				closingTag,
				`${xml}${closingTag}`
			)
		);

	// Relationship targets are relative to the folder that holds the `_rels` folder
	const sourceFolder = part.relationshipsLocation.replace(
		/_rels\/[^/]*$/,
		''
	);
	await insertBefore(
		part.relationshipsLocation,
		'</Relationships>',
		`<Relationship Id="rIdOpaque" Type="${part.relationshipType}" Target="${part.location.substring(sourceFolder.length)}"/>`
	);
	await insertBefore(
		FileLocation.contentTypes,
		'</Types>',
		part.isDefaultContentType
			? `<Default Extension="${part.location.split('.').pop()}" ContentType="${part.contentType}"/>`
			: `<Override PartName="/${part.location}" ContentType="${part.contentType}"/>`
	);
	archive.addBinaryFile(part.location, Promise.resolve(bytes));
	await archive.asUint8Array();
	return archive;
}

describe('Relationships of a type docxml does not know', () => {
	const bytes = new Uint8Array([0, 1, 2, 3, 250, 251, 252, 253]);

	for (const part of OPAQUE_PARTS) {
		describe(part.name, () => {
			it('opens the package', async () => {
				const archive = await createArchiveWithOpaquePart(part, bytes);
				await expect(Docx.fromArchive(archive)).resolves.toBeDefined();
			});

			it('writes the part and its relationship back unchanged', async () => {
				const docx = await Docx.fromArchive(
					await createArchiveWithOpaquePart(part, bytes)
				);
				const written = await docx.toArchive();
				await written.asUint8Array();

				expect(written.$$$fileNames[part.location]).toEqual(bytes);
				expect(
					new TextDecoder().decode(
						written.$$$fileNames[part.relationshipsLocation]
					)
				).toContain(`Type="${part.relationshipType}"`);
				expect(
					new TextDecoder().decode(
						written.$$$fileNames[FileLocation.contentTypes]
					)
				).toContain(
					`PartName="/${part.location}" ContentType="${part.contentType}"`
				);
			});
		});
	}
});

describe('Relationships of a part docxml keeps without understanding it', () => {
	const workbookBytes = new Uint8Array([80, 75, 3, 4, 9, 8, 7]);
	const styleBytes = new TextEncoder().encode('<cs:chartStyle/>');
	const chartRelationshipsLocation = 'word/charts/_rels/chart1.xml.rels';
	const chart = OPAQUE_PARTS[0];

	async function createArchiveWithChartThatHasRelationships() {
		const archive = await createArchiveWithOpaquePart(
			chart,
			new TextEncoder().encode('<c:chartSpace/>')
		);
		archive.addTextFile(
			chartRelationshipsLocation,
			`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
			<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
				<Relationship Id="rId1" Type="${OFFICE_DOCUMENT_RELATIONSHIPS}/package" Target="../embeddings/Microsoft_Excel_Sheet1.xlsx"/>
				<Relationship Id="rId2" Type="${MICROSOFT_RELATIONSHIPS}/2011/relationships/chartStyle" Target="style1.xml"/>
			</Relationships>`
		);
		archive.addBinaryFile(
			'word/embeddings/Microsoft_Excel_Sheet1.xlsx',
			Promise.resolve(workbookBytes)
		);
		archive.addBinaryFile(
			'word/charts/style1.xml',
			Promise.resolve(styleBytes)
		);
		archive.addTextFile(
			FileLocation.contentTypes,
			(await archive.readText(FileLocation.contentTypes)).replace(
				'</Types>',
				`<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/word/charts/style1.xml" ContentType="application/vnd.ms-office.chartstyle+xml"/></Types>`
			)
		);
		await archive.asUint8Array();
		return archive;
	}

	it('keeps the parts a chart points at when the package is written back', async () => {
		const docx = await Docx.fromArchive(
			await createArchiveWithChartThatHasRelationships()
		);
		const written = await docx.toArchive();
		await written.asUint8Array();

		expect(
			written.$$$fileNames['word/embeddings/Microsoft_Excel_Sheet1.xlsx']
		).toEqual(workbookBytes);
		expect(written.$$$fileNames['word/charts/style1.xml']).toEqual(
			styleBytes
		);
		const chartRelationships = new TextDecoder().decode(
			written.$$$fileNames[chartRelationshipsLocation]
		);
		expect(chartRelationships).toContain(
			`Type="${OFFICE_DOCUMENT_RELATIONSHIPS}/package" Target="../embeddings/Microsoft_Excel_Sheet1.xlsx"`
		);
		expect(chartRelationships).toContain('Target="style1.xml"');
	});

	it('registers the content types of the parts a chart points at', async () => {
		const docx = await Docx.fromArchive(
			await createArchiveWithChartThatHasRelationships()
		);
		const written = await docx.toArchive();
		await written.asUint8Array();

		const contentTypes = new TextDecoder().decode(
			written.$$$fileNames[FileLocation.contentTypes]
		);
		expect(contentTypes).toContain(
			'PartName="/word/charts/style1.xml" ContentType="application/vnd.ms-office.chartstyle+xml"'
		);
		expect(contentTypes).toContain(
			'PartName="/word/embeddings/Microsoft_Excel_Sheet1.xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"'
		);
	});

	const chartContentTypes = (location: string) =>
		`<Override PartName="/${location}" ContentType="${chart.contentType}"/>`;

	async function createArchiveWithChartRelationships(
		relationshipsXml: string,
		extraContentTypes = ''
	) {
		const archive = await createArchiveWithOpaquePart(
			chart,
			new TextEncoder().encode('<c:chartSpace/>')
		);
		archive.addTextFile(
			chartRelationshipsLocation,
			`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
			<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationshipsXml}</Relationships>`
		);
		archive.addTextFile(
			FileLocation.contentTypes,
			(await archive.readText(FileLocation.contentTypes)).replace(
				'</Types>',
				`${extraContentTypes}</Types>`
			)
		);
		await archive.asUint8Array();
		return archive;
	}

	const brokenTarget = `<Relationship Id="rId9" Type="${OFFICE_DOCUMENT_RELATIONSHIPS}/package" Target="../embeddings/broken.xlsx"/>`;
	const goodTarget = `<Relationship Id="rId2" Type="${MICROSOFT_RELATIONSHIPS}/2011/relationships/chartStyle" Target="style1.xml"/>`;

	async function expectPackageOpensAndKeepsOnlyReadableRelationship(
		archive: Awaited<ReturnType<typeof createArchiveWithChartRelationships>>
	) {
		archive.addBinaryFile(
			'word/charts/style1.xml',
			Promise.resolve(styleBytes)
		);
		archive.addTextFile(
			FileLocation.contentTypes,
			(await archive.readText(FileLocation.contentTypes)).replace(
				'</Types>',
				chartContentTypes('word/charts/style1.xml').replace(
					chart.contentType,
					'application/vnd.ms-office.chartstyle+xml'
				) + '</Types>'
			)
		);
		await archive.asUint8Array();

		const docx = await Docx.fromArchive(archive);
		const written = await docx.toArchive();
		await written.asUint8Array();

		const chartRelationships = new TextDecoder().decode(
			written.$$$fileNames[chartRelationshipsLocation]
		);
		expect(chartRelationships).toContain('Target="style1.xml"');
		expect(chartRelationships).not.toContain('broken.xlsx');
		expect(written.$$$fileNames['word/charts/style1.xml']).toEqual(
			styleBytes
		);
	}

	it('opens the package when a part a chart points at is missing, leaving that relationship out', async () => {
		await expectPackageOpensAndKeepsOnlyReadableRelationship(
			await createArchiveWithChartRelationships(
				brokenTarget + goodTarget,
				'<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
			)
		);
	});

	it('opens the package when a part a chart points at has no content type, leaving that relationship out', async () => {
		const archive = await createArchiveWithChartRelationships(
			brokenTarget + goodTarget
		);
		archive.addBinaryFile(
			'word/embeddings/broken.xlsx',
			Promise.resolve(workbookBytes)
		);
		await expectPackageOpensAndKeepsOnlyReadableRelationship(archive);
	});

	it('opens the package and writes both parts back when two kept parts point at each other', async () => {
		const archive = await createArchiveWithChartRelationships(
			`<Relationship Id="rId1" Type="${OFFICE_DOCUMENT_RELATIONSHIPS}/chart" Target="chart2.xml"/>`,
			chartContentTypes('word/charts/chart2.xml')
		);
		archive.addBinaryFile(
			'word/charts/chart2.xml',
			Promise.resolve(new TextEncoder().encode('<c:chartSpace/>'))
		);
		archive.addTextFile(
			'word/charts/_rels/chart2.xml.rels',
			`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
			<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
				<Relationship Id="rId1" Type="${OFFICE_DOCUMENT_RELATIONSHIPS}/chart" Target="chart1.xml"/>
			</Relationships>`
		);
		await archive.asUint8Array();

		const docx = await Docx.fromArchive(archive);
		const written = await docx.toArchive();
		await written.asUint8Array();

		expect(
			new TextDecoder().decode(
				written.$$$fileNames[chartRelationshipsLocation]
			)
		).toContain('Target="chart2.xml"');
		expect(
			new TextDecoder().decode(
				written.$$$fileNames['word/charts/_rels/chart2.xml.rels']
			)
		).toContain('Target="chart1.xml"');
		expect(written.$$$fileNames['word/charts/chart2.xml']).toBeDefined();
	});
});
