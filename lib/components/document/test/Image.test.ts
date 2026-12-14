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
