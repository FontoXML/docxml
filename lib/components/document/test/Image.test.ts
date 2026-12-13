import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../../classes/src/Archive.ts';
import { Bookmarks } from '../../../classes/src/Bookmarks.ts';
import type { ComponentContext } from '../../../classes/src/Component.ts';
import { RelationshipType } from '../../../enums.ts';
import { RelationshipsXml } from '../../../files/src/RelationshipsXml.ts';
import { create } from '../../../utilities/src/dom.ts';
import { cm, pt } from '../../../utilities/src/length.ts';
import { NamespaceUri, QNS } from '../../../utilities/src/namespaces.ts';
import {
	evaluateXPathToBoolean,
	evaluateXPathToNumber,
	evaluateXPathToString,
} from '../../../utilities/src/xquery.ts';
import { Image } from '../src/Image.ts';
import { FileMime, RelationshipType } from '../../../enums.ts';
import { Text } from '../src/Text.ts';

function createContext(): ComponentContext {
	return {
		archive: new Archive().addTextFile('word/media/image1.png', 'x'),
		relationships: new RelationshipsXml('word/_rels/document.xml.rels', [
			{
				id: 'rId1',
				type: RelationshipType.image,
				target: 'word/media/image1.png',
				isExternal: false,
				isBinary: true,
			},
		]),
		bookmarks: new Bookmarks(),
	};
}

describe('Image borders', () => {
	it('serializes all border options', () => {
		const node = new Image({
			data: Promise.resolve(new Uint8Array()),
			width: cm(1),
			height: cm(1),
			relationshipId: 'rId1',
			border: { width: pt(1), color: 'ff0000', type: 'dash' },
		}).toNode([]);

		expect(
			evaluateXPathToNumber(`descendant::${QNS.a}ln/@w/number()`, node)
		).toBe(12700);
		expect(
			evaluateXPathToString(
				`descendant::${QNS.a}ln/${QNS.a}solidFill/${QNS.a}srgbClr/@val/string()`,
				node
			)
		).toBe('ff0000');
		expect(
			evaluateXPathToString(
				`descendant::${QNS.a}ln/${QNS.a}prstDash/@val/string()`,
				node
			)
		).toBe('dash');
	});

	it('falls back to a visible line for border options that are not set', () => {
		const node = new Image({
			data: Promise.resolve(new Uint8Array()),
			width: cm(1),
			height: cm(1),
			relationshipId: 'rId1',
			border: { color: '00ff00' },
		}).toNode([]);

		expect(
			evaluateXPathToNumber(`descendant::${QNS.a}ln/@w/number()`, node)
		).toBe(9525);
		expect(
			evaluateXPathToBoolean(`exists(descendant::${QNS.a}prstDash)`, node)
		).toBe(false);
		expect(
			evaluateXPathToString(
				`descendant::${QNS.a}ln/${QNS.a}solidFill/${QNS.a}srgbClr/@val/string()`,
				node
			)
		).toBe('00ff00');
	});

	it('draws a black line when only a dash type is given', () => {
		const node = new Image({
			data: Promise.resolve(new Uint8Array()),
			width: cm(1),
			height: cm(1),
			relationshipId: 'rId1',
			border: { type: 'sysDot' },
		}).toNode([]);

		expect(
			evaluateXPathToString(
				`descendant::${QNS.a}ln/${QNS.a}solidFill/${QNS.a}srgbClr/@val/string()`,
				node
			)
		).toBe('000000');
	});

	it('reserves room for the border line so that it is not clipped', () => {
		const node = new Image({
			data: Promise.resolve(new Uint8Array()),
			width: cm(1),
			height: cm(1),
			relationshipId: 'rId1',
			border: { width: pt(3) },
		}).toNode([]);

		expect(
			evaluateXPathToNumber(
				`descendant::${QNS.wp}effectExtent/@t/number()`,
				node
			)
		).toBe(38100);
	});

	it('does not serialize a line when no border is given', () => {
		const node = new Image({
			data: Promise.resolve(new Uint8Array()),
			width: cm(1),
			height: cm(1),
			relationshipId: 'rId1',
		}).toNode([]);

		expect(
			evaluateXPathToBoolean(`exists(descendant::${QNS.a}ln)`, node)
		).toBe(false);
	});

	it('parses a border from an existing document', () => {
		const image = Image.fromNode(
			create(`
				<w:drawing xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:pic="${NamespaceUri.pic}" xmlns:r="${NamespaceUri.r}">
					<wp:inline>
						<wp:extent cx="360000" cy="360000" />
						<wp:docPr id="1" name="Title" descr="Description" />
						<a:graphic>
							<a:graphicData uri="${NamespaceUri.pic}">
								<pic:pic>
									<pic:blipFill>
										<a:blip r:embed="rId1" />
									</pic:blipFill>
									<pic:spPr>
										<a:ln w="19050">
											<a:solidFill>
												<a:srgbClr val="0000ff" />
											</a:solidFill>
											<a:prstDash val="sysDot" />
										</a:ln>
									</pic:spPr>
								</pic:pic>
							</a:graphicData>
						</a:graphic>
					</wp:inline>
				</w:drawing>`),
			createContext()
		);

		expect(image.props.border?.width?.pt).toBe(1.5);
		expect(image.props.border?.color).toBe('0000ff');
		expect(image.props.border?.type).toBe('sysDot');
	});

	it('parses no border when the image has none', () => {
		const image = Image.fromNode(
			create(`
				<w:drawing xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:pic="${NamespaceUri.pic}" xmlns:r="${NamespaceUri.r}">
					<wp:inline>
						<wp:extent cx="360000" cy="360000" />
						<a:graphic>
							<a:graphicData uri="${NamespaceUri.pic}">
								<pic:pic>
									<pic:blipFill>
										<a:blip r:embed="rId1" />
									</pic:blipFill>
								</pic:pic>
							</a:graphicData>
						</a:graphic>
					</wp:inline>
				</w:drawing>`),
			createContext()
		);

		expect(image.props.border).toBe(null);
	});
});

describe('Image alt text', () => {
	it('parses the alt text from wp:docPr/@descr', () => {
		const image = Image.fromNode(
			create(`
				<w:drawing xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:pic="${NamespaceUri.pic}" xmlns:r="${NamespaceUri.r}">
					<wp:inline>
						<wp:extent cx="360000" cy="360000" />
						<wp:docPr id="1" name="Title" descr="A red square" />
						<a:graphic>
							<a:graphicData uri="${NamespaceUri.pic}">
								<pic:pic>
									<pic:blipFill>
										<a:blip r:embed="rId1" />
									</pic:blipFill>
								</pic:pic>
							</a:graphicData>
						</a:graphic>
					</wp:inline>
				</w:drawing>`),
			createContext()
		);

		expect(image.props.title).toBe('Title');
		expect(image.props.alt).toBe('A red square');
	});
});

describe('Image in a floating drawing', () => {
	it('parses a picture inside a wp:anchor', () => {
		const image = Image.fromNode(
			create(`
				<w:drawing xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:pic="${NamespaceUri.pic}" xmlns:r="${NamespaceUri.r}">
					<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
						<wp:simplePos x="0" y="0" />
						<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
						<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
						<wp:extent cx="720000" cy="360000" />
						<wp:wrapSquare wrapText="bothSides" />
						<wp:docPr id="1" name="Title" />
						<a:graphic>
							<a:graphicData uri="${NamespaceUri.pic}">
								<pic:pic>
									<pic:blipFill>
										<a:blip r:embed="rId1" />
									</pic:blipFill>
								</pic:pic>
							</a:graphicData>
						</a:graphic>
					</wp:anchor>
				</w:drawing>`),
			createContext()
		);

		expect(image.meta.relationshipId).toBe('rId1');
		expect(image.props.width.emu).toBe(720000);
		expect(image.props.height.emu).toBe(360000);
		expect(image.props.title).toBe('Title');
	});
});

describe('Image hyperlink', () => {
	it('parses the hyperlink from wp:docPr/a:hlinkClick', () => {
		const context = createContext();
		context.relationships?.meta.push({
			id: 'rId2',
			type: RelationshipType.hyperlink,
			target: 'https://example.com/',
			isExternal: true,
			isBinary: false,
		});
		const image = Image.fromNode(
			create(`
				<w:drawing xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:pic="${NamespaceUri.pic}" xmlns:r="${NamespaceUri.r}">
					<wp:inline>
						<wp:extent cx="360000" cy="360000" />
						<wp:docPr id="1" name="Title">
							<a:hlinkClick r:id="rId2" />
						</wp:docPr>
						<a:graphic>
							<a:graphicData uri="${NamespaceUri.pic}">
								<pic:pic>
									<pic:blipFill>
										<a:blip r:embed="rId1" />
									</pic:blipFill>
								</pic:pic>
							</a:graphicData>
						</a:graphic>
					</wp:inline>
				</w:drawing>`),
			context
		);

		expect(image.props.url).toBe('https://example.com/');
	});

	it('parses no hyperlink when the image has none', () => {
		const image = Image.fromNode(
			create(`
				<w:drawing xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:pic="${NamespaceUri.pic}" xmlns:r="${NamespaceUri.r}">
					<wp:inline>
						<wp:extent cx="360000" cy="360000" />
						<wp:docPr id="1" name="Title" />
						<a:graphic>
							<a:graphicData uri="${NamespaceUri.pic}">
								<pic:pic>
									<pic:blipFill>
										<a:blip r:embed="rId1" />
									</pic:blipFill>
								</pic:pic>
							</a:graphicData>
						</a:graphic>
					</wp:inline>
				</w:drawing>`),
			createContext()
		);

		expect(image.props.url).toBe(null);
	});

	it('serializes the hyperlink as an external relationship', async () => {
		const relationships = new RelationshipsXml(
			'word/_rels/document.xml.rels'
		);
		const image = new Image({
			data: Promise.resolve(new Uint8Array([1])),
			mime: FileMime.png,
			width: cm(1),
			height: cm(1),
			url: 'https://example.com/',
		});
		await image.ensureRelationship(relationships);
		const node = image.toNode([]);

		const id = evaluateXPathToString(
			`descendant::${QNS.wp}docPr/${QNS.a}hlinkClick/@${QNS.r}id/string()`,
			node
		);
		expect(relationships.getTarget(id)).toBe('https://example.com/');
		expect(
			relationships.meta.find((meta) => meta.id === id)?.isExternal
		).toBe(true);
	});

	it('does not serialize a hyperlink when no url is given', () => {
		const node = new Image({
			data: Promise.resolve(new Uint8Array()),
			width: cm(1),
			height: cm(1),
			relationshipId: 'rId1',
		}).toNode([]);

		expect(
			evaluateXPathToBoolean(
				`exists(descendant::${QNS.a}hlinkClick)`,
				node
			)
		).toBe(false);
	});
});

describe('Image without data', () => {
	function createDrawing(blipAttributes: string) {
		return create(`
			<w:drawing xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:pic="${NamespaceUri.pic}" xmlns:r="${NamespaceUri.r}">
				<wp:inline>
					<wp:extent cx="360000" cy="360000" />
					<wp:docPr id="1" name="Title" descr="Description" />
					<a:graphic>
						<a:graphicData uri="${NamespaceUri.pic}">
							<pic:pic>
								<pic:blipFill>
									<a:blip ${blipAttributes} />
								</pic:blipFill>
							</pic:pic>
						</a:graphicData>
					</a:graphic>
				</wp:inline>
			</w:drawing>`);
	}

	function createContextWithExternalImage(): ComponentContext {
		const context = createContext();
		context.relationships?.meta.push({
			id: 'rIdExternal',
			type: RelationshipType.image,
			target: 'https://example.com/picture.png',
			isExternal: true,
			isBinary: true,
		});
		return context;
	}

	it('keeps the data of an embedded picture', async () => {
		const image = Image.fromNode(
			createDrawing('r:embed="rId1"'),
			createContext()
		);

		expect(await image.props.data).toEqual(new TextEncoder().encode('x'));
		expect(image.props.width.emu).toBe(360000);
	});

	it('has no data when r:embed points to a relationship that does not exist', () => {
		const image = Image.fromNode(
			createDrawing('r:embed="rIdNope"'),
			createContext()
		);

		expect(image.props.data).toBeUndefined();
		expect(image.props.width.emu).toBe(360000);
		expect(image.props.height.emu).toBe(360000);
		expect(image.props.title).toBe('Title');
	});

	it('has no data when r:embed points to an external target', () => {
		const image = Image.fromNode(
			createDrawing('r:embed="rIdExternal"'),
			createContextWithExternalImage()
		);

		expect(image.props.data).toBeUndefined();
	});

	it('has no data when the picture is only linked with r:link', () => {
		const image = Image.fromNode(
			createDrawing('r:link="rIdExternal"'),
			createContextWithExternalImage()
		);

		expect(image.props.data).toBeUndefined();
	});

	it('refuses to be written back to a document', async () => {
		const context = createContext();
		const image = Image.fromNode(
			createDrawing('r:embed="rIdNope"'),
			context
		);

		await expect(
			image.ensureRelationship(context.relationships as RelationshipsXml)
		).rejects.toThrow('no data');
	});
});

describe('Drawings that are not pictures', () => {
	const NS = `xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:r="${NamespaceUri.r}"`;
	const chart = `
		<w:drawing ${NS}>
			<wp:inline>
				<wp:extent cx="1270000" cy="762000" />
				<wp:docPr id="10" name="Chart 1" />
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
				<wp:extent cx="1270000" cy="762000" />
				<wp:docPr id="11" name="Diagram 1" />
				<a:graphic>
					<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
						<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId5" r:lo="rId6" r:qs="rId7" r:cs="rId8" />
					</a:graphicData>
				</a:graphic>
			</wp:anchor>
		</w:drawing>`;

	it('does not treat a chart as an image', () => {
		expect(Image.matchesNode(create(chart))).toBe(false);
	});

	it('does not treat SmartArt as an image', () => {
		expect(Image.matchesNode(create(smartArt))).toBe(false);
	});

	it('still treats a picture as an image', () => {
		expect(
			Image.matchesNode(
				create(`
					<w:drawing ${NS} xmlns:pic="${NamespaceUri.pic}">
						<wp:inline>
							<a:graphic>
								<a:graphicData uri="${NamespaceUri.pic}">
									<pic:pic />
								</a:graphicData>
							</a:graphic>
						</wp:inline>
					</w:drawing>`)
			)
		).toBe(true);
	});

	it('parses a run that holds a chart, keeping its text first', () => {
		const text = Text.fromNode(
			create(`
				<w:r ${NS}>
					<w:t>Before the chart</w:t>
					${chart}
				</w:r>`),
			createContext()
		);

		expect(text.children[0]).toBe('Before the chart');
	});
});

describe('Image source', () => {
	function createDrawing(blipAttributes: string) {
		return create(`
			<w:drawing xmlns:w="${NamespaceUri.w}" xmlns:wp="${NamespaceUri.wp}" xmlns:a="${NamespaceUri.a}" xmlns:pic="${NamespaceUri.pic}" xmlns:r="${NamespaceUri.r}">
				<wp:inline>
					<wp:extent cx="360000" cy="360000" />
					<wp:docPr id="1" name="Title" />
					<a:graphic>
						<a:graphicData uri="${NamespaceUri.pic}">
							<pic:pic>
								<pic:blipFill>
									<a:blip ${blipAttributes} />
								</pic:blipFill>
							</pic:pic>
						</a:graphicData>
					</a:graphic>
				</wp:inline>
			</w:drawing>`);
	}

	function createContextWithExternalImage(): ComponentContext {
		const context = createContext();
		context.relationships?.meta.push({
			id: 'rIdExternal',
			type: RelationshipType.image,
			target: 'https://example.com/picture.png',
			isExternal: true,
			isBinary: true,
		});
		return context;
	}

	it('is embedded for a picture with bytes in the package', () => {
		const { props } = Image.fromNode(
			createDrawing('r:embed="rId1"'),
			createContext()
		);

		expect(props.source).toBe('embedded');
		expect(props.externalUrl).toBeUndefined();
	});

	it('is missing for an r:embed that points to a relationship that does not exist', () => {
		const { props } = Image.fromNode(
			createDrawing('r:embed="rIdNope"'),
			createContext()
		);

		expect(props.source).toBe('missing');
		expect(props.externalUrl).toBeUndefined();
	});

	it('is missing for a blip without r:embed and r:link', () => {
		const { props } = Image.fromNode(createDrawing(''), createContext());

		expect(props.source).toBe('missing');
	});

	it('is external, with its target, for an r:embed that points to an external relationship', () => {
		const { props } = Image.fromNode(
			createDrawing('r:embed="rIdExternal"'),
			createContextWithExternalImage()
		);

		expect(props.source).toBe('external');
		expect(props.externalUrl).toBe('https://example.com/picture.png');
	});

	it('is external, with its target, for a picture that is only linked with r:link', () => {
		const { props } = Image.fromNode(
			createDrawing('r:link="rIdExternal"'),
			createContextWithExternalImage()
		);

		expect(props.source).toBe('external');
		expect(props.externalUrl).toBe('https://example.com/picture.png');
	});

	it('is missing for an r:link that points to a relationship that does not exist', () => {
		const { props } = Image.fromNode(
			createDrawing('r:link="rIdNope"'),
			createContextWithExternalImage()
		);

		expect(props.source).toBe('missing');
	});

	it('is external for a missing r:embed when r:link points to an external relationship', () => {
		const { props } = Image.fromNode(
			createDrawing('r:embed="rIdNope" r:link="rIdExternal"'),
			createContextWithExternalImage()
		);

		expect(props.source).toBe('external');
		expect(props.externalUrl).toBe('https://example.com/picture.png');
	});

	it('stays embedded when r:link is also present next to a good r:embed', async () => {
		const { props } = Image.fromNode(
			createDrawing('r:embed="rId1" r:link="rIdExternal"'),
			createContextWithExternalImage()
		);

		expect(props.source).toBe('embedded');
		expect(await props.data).toEqual(new TextEncoder().encode('x'));
	});
});

describe('VML pictures', () => {
	function createRun(shapeAttributes: string, imageDataAttributes: string) {
		return create(`
			<w:r xmlns:w="${NamespaceUri.w}" xmlns:v="${NamespaceUri.v}" xmlns:o="${NamespaceUri.o}" xmlns:r="${NamespaceUri.r}">
				<w:t>host</w:t>
				<w:pict>
					<v:shape id="_x0000_i1025" type="#_x0000_t75" ${shapeAttributes}>
						<v:imagedata ${imageDataAttributes} />
					</v:shape>
				</w:pict>
			</w:r>`);
	}

	it('reads a w:pict picture in a run as an image next to the run text', async () => {
		const text = Text.fromNode(
			createRun(
				'style="width:12pt;height:24pt"',
				'r:id="rId1" o:title=""'
			),
			createContext()
		);

		expect(text.children.map((child) => child.constructor.name)).toEqual([
			'String',
			'Image',
		]);
		const image = text.children[1] as Image;
		expect(await image.props.data).toEqual(new TextEncoder().encode('x'));
		expect(image.props.width.pt).toBe(12);
		expect(image.props.height.pt).toBe(24);
		expect(image.meta.relationshipId).toBe('rId1');
	});

	it('reads the size in inches and centimeters, ignoring other style properties', () => {
		const image = Image.fromNode(
			create(`
				<w:pict xmlns:w="${NamespaceUri.w}" xmlns:v="${NamespaceUri.v}" xmlns:r="${NamespaceUri.r}">
					<v:shape style="position:absolute;width: 1in; height:2.54cm">
						<v:imagedata r:id="rId1" />
					</v:shape>
				</w:pict>`),
			createContext()
		);

		expect(image.props.width.pt).toBeCloseTo(72);
		expect(image.props.height.pt).toBeCloseTo(72);
	});

	it('takes the alt text from the shape and the title from the image data', () => {
		const [image] = Text.fromNode(
			createRun(
				'alt="Alternative" style="width:12pt;height:12pt"',
				'r:id="rId1" o:title="Title"'
			),
			createContext()
		).children.filter((child): child is Image => child instanceof Image);

		expect(image.props.alt).toBe('Alternative');
		expect(image.props.title).toBe('Title');
	});

	it('falls back to the title as alt text and to zero size without a style', () => {
		const [image] = Text.fromNode(
			createRun('', 'r:id="rId1" o:title="Title"'),
			createContext()
		).children.filter((child): child is Image => child instanceof Image);

		expect(image.props.alt).toBe('Title');
		expect(image.props.width.emu).toBe(0);
		expect(image.props.height.emu).toBe(0);
	});

	it('does not read a w:pict without an image as an image', () => {
		const text = Text.fromNode(
			create(`
				<w:r xmlns:w="${NamespaceUri.w}" xmlns:v="${NamespaceUri.v}">
					<w:pict><v:rect style="width:12pt;height:12pt" /></w:pict>
				</w:r>`),
			createContext()
		);

		expect(text.children).toEqual([]);
	});

	it('reads a picture whose relationship is missing from the package without data', () => {
		const [image] = Text.fromNode(
			createRun('style="width:12pt;height:12pt"', 'r:id="rIdNope"'),
			createContext()
		).children.filter((child): child is Image => child instanceof Image);

		expect(image.props.source).toBe('missing');
		expect(image.props.data).toBeUndefined();
		expect(image.props.externalUrl).toBeUndefined();
	});

	it('reads a picture with an external relationship without data and with its URL', () => {
		const context = createContext();
		context.relationships?.meta.push({
			id: 'rIdExt',
			type: RelationshipType.image,
			target: 'https://example.com/picture.png',
			isExternal: true,
			isBinary: true,
		});
		const [image] = Text.fromNode(
			createRun('style="width:12pt;height:12pt"', 'r:id="rIdExt"'),
			context
		).children.filter((child): child is Image => child instanceof Image);

		expect(image.props.source).toBe('external');
		expect(image.props.externalUrl).toBe('https://example.com/picture.png');
		expect(image.props.data).toBeUndefined();
	});

	it('reads a picture with bytes as embedded', () => {
		const [image] = Text.fromNode(
			createRun('', 'r:id="rId1"'),
			createContext()
		).children.filter((child): child is Image => child instanceof Image);

		expect(image.props.source).toBe('embedded');
	});

	it('does not read a w:pict whose only image data is nested in a text box as an image', () => {
		const text = Text.fromNode(
			create(`
				<w:r xmlns:w="${NamespaceUri.w}" xmlns:v="${NamespaceUri.v}" xmlns:r="${NamespaceUri.r}">
					<w:pict>
						<v:shape style="width:12pt;height:12pt">
							<v:textbox>
								<v:shape><v:imagedata r:id="rId1" /></v:shape>
							</v:textbox>
						</v:shape>
					</w:pict>
				</w:r>`),
			createContext()
		);

		expect(text.children).toEqual([]);
	});
});
