import type { Archive } from '../../../classes/src/Archive.ts';
import { BinaryFile } from '../../../classes/src/BinaryFile.ts';
import {
	Component,
	type ComponentAncestor,
	type ComponentContext,
} from '../../../classes/src/Component.ts';
import { FileMime, RelationshipType } from '../../../enums.ts';
import type { RelationshipsXml } from '../../../files/src/RelationshipsXml.ts';
import { registerComponent } from '../../../utilities/src/components.ts';
import { create } from '../../../utilities/src/dom.ts';
import { extensionListUris } from '../../../utilities/src/drawingml-extensions.ts';
import {
	createRandomId,
	createUniqueNumericIdentifier,
} from '../../../utilities/src/identifiers.ts';
import {
	type Length,
	cm,
	emu,
	inch,
	pt,
} from '../../../utilities/src/length.ts';
import { getMimeTypeForUint8Array } from '../../../utilities/src/mime-types.ts';
import { NamespaceUri, QNS } from '../../../utilities/src/namespaces.ts';
import {
	evaluateXPathToBoolean,
	evaluateXPathToFirstNode,
	evaluateXPathToNodes,
	evaluateXPathToNumber,
	evaluateXPathToString,
} from '../../../utilities/src/xquery.ts';

/**
 * A type describing the components accepted as children of {@link Image}.
 */
export type ImageChild = never;

/**
 * The line width that word processors use when a border does not specify one.
 */
const DEFAULT_BORDER_WIDTH_EMU = 9525;

/**
 * The line color used when a border does not specify one.
 */
const DEFAULT_BORDER_COLOR = '000000';

export type DataExtensions = {
	svg?: Promise<string>;
};

/**
 * The dash style of an image border, as defined by DrawingML's `ST_PresetLineDashVal`.
 */
export type ImageBorderType =
	| 'solid'
	| 'dot'
	| 'dash'
	| 'lgDash'
	| 'dashDot'
	| 'lgDashDot'
	| 'lgDashDotDot'
	| 'sysDash'
	| 'sysDot'
	| 'sysDashDot'
	| 'sysDashDotDot';

/**
 * A type describing the border drawn around an {@link Image}.
 */
export type ImageBorder = {
	/**
	 * The thickness of the border line.
	 */
	width?: null | Length;
	/**
	 * The color of the border line, as a hexadecimal code without leading hash (`"ff0000"`).
	 */
	color?: null | string;
	/**
	 * The dash style of the border line.
	 */
	type?: null | ImageBorderType;
};

/**
 * Where the bytes of an image read from an existing DOCX file are, as seen from the picture's
 * `a:blip`:
 *
 * - `embedded`: inside the package, so `data` is set.
 * - `external`: in a file outside the package, referenced by `r:embed` or `r:link` to an external
 *   relationship. `externalUrl` holds its target.
 * - `missing`: the relationship it refers to does not exist, or it refers to none.
 */
export type ImageSource = 'embedded' | 'external' | 'missing';

/**
 * A type describing the props accepted by {@link Image}.
 */
export type ImageProps = {
	/**
	 * The bytes of the picture. Absent for a picture read from an existing DOCX file that has no
	 * bytes inside the package: its `r:embed` points to a relationship that does not exist or to an
	 * external file, or it is only linked with `r:link`. Such an image keeps its size and title,
	 * but cannot be written back to a DOCX file.
	 */
	data?: Promise<Uint8Array>;
	/**
	 * Where the bytes of this image are. Only set for an image read from an existing DOCX file.
	 */
	source?: ImageSource;
	/**
	 * The target of the external relationship of an image with source `external`: a URL or a file
	 * path, exactly as it is in the relationship.
	 */
	externalUrl?: string;
	mime?: FileMime;
	dataExtensions?: DataExtensions;
	title?: null | string;
	alt?: null | string;
	/**
	 * The external URL that this image links to, stored in `wp:docPr/a:hlinkClick`.
	 */
	url?: null | string;
	width: Length;
	height: Length;
	/**
	 * The border drawn around this image. Omitting this prop, or any of its options, means that
	 * the word processor default is used.
	 */
	border?: null | ImageBorder;
	/**
	 * RelationshipId when the image is imported from an existing DOCX file.
	 * This is used to preserve the relationship when re-serializing the file,
	 * and should not be set manually when creating new images.
	 */
	relationshipId?: string;
};

/**
 * A component that represents an image in your DOCX document. You can create a new image by
 * passing any promise to an `Uint8Array` into the `data` prop, eg. get it from your file system
 * or from a web request.
 */
export class Image extends Component<ImageProps, ImageChild> {
	public static override readonly children: string[] = [];

	public static override readonly mixed: boolean = false;

	#meta: {
		location: string;
		mime: Promise<FileMime> | null;
		relationshipId: string | null;

		extensions: {
			svg?: {
				location: string;
				relationshipId: string | null;
			};
		};
	};
	#hyperlinkRelationshipId: string | null = null;

	get meta(): {
		readonly location: string;
		readonly mime: Promise<FileMime>;
		readonly relationshipId: string | null;
		readonly extensions: {
			readonly svg:
				| {
						readonly location: string;
						readonly relationshipId: string | null;
				  }
				| undefined;
		};
	} {
		const embedMeta = this.#meta;
		const props = this.props;

		return {
			get location() {
				return embedMeta.location;
			},
			get mime() {
				if (embedMeta.mime === null) {
					const { data: promisedData } = props;
					if (!promisedData) {
						throw new Error(
							'An image without data has no mime type'
						);
					}
					embedMeta.mime = new Promise((resolve) => {
						promisedData.then((data) => {
							resolve(getMimeTypeForUint8Array(data));
						});
					});
				}
				return embedMeta.mime;
			},
			get relationshipId() {
				return embedMeta.relationshipId;
			},

			get extensions() {
				return {
					get svg() {
						const { svg } = embedMeta.extensions;
						if (!svg) {
							return undefined;
						}
						return {
							get location() {
								return svg.location;
							},
							get relationshipId() {
								return svg.relationshipId;
							},
						};
					},
				};
			},
		};
	}

	constructor(props: ImageProps, ...children: ImageChild[]) {
		super(props, ...children);

		this.#meta = {
			location: `word/media/${createRandomId('img')}`,
			mime: props.mime ? Promise.resolve(props.mime) : null,
			relationshipId: props.relationshipId || null,
			extensions: {},
		};

		if (props.dataExtensions) {
			const { svg } = props.dataExtensions;
			if (svg !== undefined) {
				this.#meta.extensions.svg = {
					location: `word/media/${createRandomId('svg')}`,
					relationshipId: null,
				};
			}
		}
	}

	/**
	 * An event hook with which this component can ensure that the correct relationship type is
	 * recorded to the relationship XML.
	 */
	public override async ensureRelationship(relationships: RelationshipsXml) {
		const { data } = this.props;
		if (!data) {
			throw new Error('Cannot serialize an image that has no data');
		}
		const { location, mime, extensions } = this.meta;

		this.#meta.relationshipId = relationships.add(
			RelationshipType.image,
			BinaryFile.fromData(data, location, await mime)
		);

		if (this.props.url) {
			this.#hyperlinkRelationshipId = relationships.add(
				RelationshipType.hyperlink,
				this.props.url
			);
		}

		const { svg } = extensions;
		if (
			this.#meta.extensions.svg &&
			svg &&
			this.props.dataExtensions?.svg
		) {
			this.#meta.extensions.svg.relationshipId = relationships.add(
				RelationshipType.image,
				BinaryFile.fromData(
					new TextEncoder().encode(
						await this.props.dataExtensions.svg
					),
					svg.location,
					FileMime.svg
				)
			);
		}
	}

	/**
	 * Creates an XML DOM node for this component instance.
	 */
	public override toNode(_ancestry: ComponentAncestor[]): Node {
		if (!this.#meta.relationshipId) {
			throw new Error(
				'Cannot serialize an image outside the context of an Document'
			);
		}

		let extensionList: Node | null = null;
		const { svg } = this.meta.extensions;
		if (svg) {
			extensionList = create(
				`
					element ${QNS.a}extLst {
						element ${QNS.a}ext {
							attribute uri { $extLstUseLocalDpi },
							element ${QNS.a14}useLocalDpi {
								attribute val { "0" }
							}
						},
						element ${QNS.a}ext {
							attribute uri { $extLstSvg },
							element ${QNS.asvg}svgBlip {
								attribute ${QNS.r}embed { $relationshipId }
							}
						}
					}
				`,
				{
					relationshipId: svg.relationshipId,
					extLstUseLocalDpi: extensionListUris.useLocalDpi,
					extLstSvg: extensionListUris.svg,
				}
			);
		}

		let borderNode: Node | null = null;
		const { border } = this.props;
		if (border) {
			borderNode = create(
				`
					element ${QNS.a}ln {
						attribute w { $borderWidth },
						attribute cap { "flat" },
						attribute cmpd { "sng" },
						attribute algn { "ctr" },
						element ${QNS.a}solidFill {
							element ${QNS.a}srgbClr {
								attribute val { $borderColor }
							}
						},
						if (exists($borderType)) then element ${QNS.a}prstDash {
							attribute val { $borderType }
						} else ()
					}
				`,
				{
					borderWidth: Math.round(
						border.width?.emu ?? DEFAULT_BORDER_WIDTH_EMU
					),
					// Without an explicit fill a word processor draws no line at all.
					borderColor: border.color || DEFAULT_BORDER_COLOR,
					borderType: border.type ?? null,
				}
			);
		}

		return create(
			`
				element ${QNS.w}drawing {
					element ${QNS.wp}inline {
						element ${QNS.wp}extent {
							attribute cx { $width },
							attribute cy { $height }
						},
						element ${QNS.wp}effectExtent {
							attribute l { $effectExtent },
							attribute t { $effectExtent },
							attribute r { $effectExtent },
							attribute b { $effectExtent }
						},
						element ${QNS.wp}docPr {
							attribute id { $identifier },
							attribute name { $name },
							attribute descr { $desc },
							if (exists($hyperlinkRelationshipId)) then element ${QNS.a}hlinkClick {
								attribute ${QNS.r}id { $hyperlinkRelationshipId }
							} else ()
						},
						element ${QNS.wp}cNvGraphicFramePr {
							element ${QNS.a}graphicFrameLocks {
								attribute noChangeAspect { "1" }
							}
						},

						(: nb: _Must_ be prefixed with "a" or MS Word will refuse to open :)
						element ${QNS.a}graphic {
							element ${QNS.a}graphicData {
								attribute uri { "${NamespaceUri.pic}"},
								element ${QNS.pic}pic {
									element ${QNS.pic}nvPicPr {
										element ${QNS.pic}cNvPr {
											attribute id { $identifier },
											attribute name { $name },
											attribute descr { $desc }
										},
										element ${QNS.pic}cNvPicPr {}
									},
									element ${QNS.pic}blipFill {
										element ${QNS.a}blip {
											attribute ${QNS.r}embed { $relationshipId },
											attribute cstate { "print" },
											$extensionList
										},
										element ${QNS.a}stretch {
											element ${QNS.a}fillRect {}
										}
									},
									element ${QNS.pic}spPr {
										element ${QNS.a}xfrm {
											element ${QNS.a}off {
												attribute x { "0" },
												attribute y { "0" }
											},
											element ${QNS.a}ext {
												attribute cx { $width },
												attribute cy { $height }
											}
										},
										element ${QNS.a}prstGeom {
											attribute prst { "rect" },
											element ${QNS.a}avLst {}
										},
										$borderNode
									}
								}
							}
						}
					}
				}
			`,
			{
				identifier: createUniqueNumericIdentifier(),
				relationshipId: this.#meta.relationshipId,
				width: Math.round(this.props.width.emu),
				height: Math.round(this.props.height.emu),
				name: this.props.title || '',
				desc: this.props.alt || '',
				hyperlinkRelationshipId: this.#hyperlinkRelationshipId,
				// A border line is drawn on the edge of the image, so it needs room outside the
				// extent or word processors will clip it.
				effectExtent: border
					? Math.round(border.width?.emu ?? DEFAULT_BORDER_WIDTH_EMU)
					: 0,
				extensionList,
				borderNode,
			}
		);
	}

	/**
	 * Asserts whether or not a given XML node correlates with this component. A drawing only
	 * holds an image if its graphic data holds a picture: charts, SmartArt and shapes are
	 * drawings too, but they have no blip to read.
	 */
	static override matchesNode(node: Node): boolean {
		return (
			(node.nodeName === 'w:drawing' &&
				evaluateXPathToBoolean(
					`exists(./*/${QNS.a}graphic/${QNS.a}graphicData/${QNS.pic}pic)`,
					node
				)) ||
			(node.nodeName === 'w:pict' &&
				evaluateXPathToBoolean(
					`exists(./${QNS.v}shape/${QNS.v}imagedata/@${QNS.r}id)`,
					node
				))
		);
	}

	/**
	 * Instantiate this component from the XML in an existing DOCX file.
	 */
	static override fromNode(
		node: Node,
		{ archive, relationships }: ComponentContext
	): Image {
		if (node.nodeName === 'w:pict') {
			return Image.fromVmlNode(node, { archive, relationships });
		}

		// Important nodes
		// A floating picture (`wp:anchor`) is read like an inline one: its position and text
		// wrapping are not kept.
		const inlineOrAnchorNode = evaluateXPathToFirstNode(
			`./(${QNS.wp}inline | ${QNS.wp}anchor)`,
			node
		);
		const picNode = evaluateXPathToFirstNode(
			`./${QNS.a}graphic/${QNS.a}graphicData/${QNS.pic}pic`,
			inlineOrAnchorNode
		);

		const title = evaluateXPathToString(
			`./${QNS.wp}docPr/@name/string()`,
			inlineOrAnchorNode
		);

		const alt = evaluateXPathToString(
			`./${QNS.wp}docPr/@descr/string()`,
			inlineOrAnchorNode
		);

		const hyperlinkRelationshipId = evaluateXPathToString(
			`./${QNS.wp}docPr/${QNS.a}hlinkClick/@${QNS.r}id/string()`,
			inlineOrAnchorNode
		);

		const width = emu(
			evaluateXPathToNumber(
				`./${QNS.wp}extent/@cx/number()`,
				inlineOrAnchorNode
			)
		);
		const height = emu(
			evaluateXPathToNumber(
				`./${QNS.wp}extent/@cy/number()`,
				inlineOrAnchorNode
			)
		);

		if (relationships === null) {
			// Our simplified images are always expected to reference a relationship ID
			throw new Error(
				'Failed to load image. The image is referencing a relationship ID but RelationhipsXml is null in the context.'
			);
		}

		const blipNode = evaluateXPathToFirstNode(
			`${QNS.pic}blipFill/${QNS.a}blip`,
			picNode
		);
		if (blipNode === null) {
			throw new Error(
				'Failed to load image. No blip found inside a blipFill.'
			);
		}
		const { main, svg, source, externalUrl } = extractDataFromBlipNode(
			archive,
			relationships,
			blipNode
		);

		const dataExtensions: DataExtensions = {};
		if (svg) {
			dataExtensions.svg = svg.data;
		}

		const image = new Image({
			data: main?.data,
			source,
			externalUrl,
			dataExtensions,
			title,
			alt,
			url: hyperlinkRelationshipId
				? relationships.getTarget(hyperlinkRelationshipId)
				: null,
			width,
			height,
			border: extractBorderFromPicNode(picNode),
			relationshipId: main?.relationshipId,
		});
		if (main) {
			image.#meta.location = main.location;
		}
		if (svg) {
			const { svg: svgMeta } = image.#meta.extensions;
			// We are certain that if we pass `dataExtensions` with `svg` in it
			// `Image` construtor makes it so image.#meta.extensions has `svg` too.
			// eslint-disable-next-line @typescript-eslint/no-non-null-assertion
			svgMeta!.location = svg.location;
		}
		return image;
	}

	/**
	 * Instantiate this component from a legacy VML picture (`w:pict`) in an existing DOCX file.
	 */
	private static fromVmlNode(
		node: Node,
		{
			archive,
			relationships,
		}: Pick<ComponentContext, 'archive' | 'relationships'>
	): Image {
		if (relationships === null) {
			throw new Error(
				'Failed to load image. The image is referencing a relationship ID but RelationhipsXml is null in the context.'
			);
		}
		const shapeNode = evaluateXPathToFirstNode(
			`./${QNS.v}shape[${QNS.v}imagedata/@${QNS.r}id]`,
			node
		);
		const imageDataNode = evaluateXPathToFirstNode(
			`./${QNS.v}imagedata[@${QNS.r}id]`,
			shapeNode
		);

		const { main, source, externalUrl } = readImageRelationship(
			archive,
			relationships,
			evaluateXPathToString(`@${QNS.r}id/string()`, imageDataNode)
		);
		const style = parseVmlStyle(
			evaluateXPathToString(`@style/string()`, shapeNode)
		);
		const title = evaluateXPathToString(
			`@${QNS.o}title/string()`,
			imageDataNode
		);
		const alt = evaluateXPathToString(`@alt/string()`, shapeNode);

		const image = new Image({
			data: main?.data,
			source,
			externalUrl,
			title: title || null,
			alt: alt || title || null,
			width: style.width ?? emu(0),
			height: style.height ?? emu(0),
			relationshipId: main?.relationshipId,
		});
		if (main) {
			image.#meta.location = main.location;
		}
		return image;
	}
}

registerComponent(Image);

const VML_LENGTH_UNITS: Record<string, (amount: number) => Length> = {
	pt,
	in: inch,
	cm,
	mm: (amount) => cm(amount / 10),
	px: (amount) => pt(amount * 0.75),
	pc: (amount) => pt(amount * 12),
};

/**
 * Reads the width and height out of the CSS-like `style` attribute of a VML shape. Lengths
 * without a known unit are left out.
 */
function parseVmlStyle(style: string): { width?: Length; height?: Length } {
	const lengths: { width?: Length; height?: Length } = {};
	for (const declaration of style.split(';')) {
		const [property, value] = declaration.split(':').map((s) => s.trim());
		if (property !== 'width' && property !== 'height') {
			continue;
		}
		const match = /^(-?\d*\.?\d+)(pt|in|cm|mm|px|pc)$/.exec(value ?? '');
		if (match) {
			lengths[property] = VML_LENGTH_UNITS[match[2]](Number(match[1]));
		}
	}
	return lengths;
}

function extractBorderFromPicNode(picNode: Node | null): ImageBorder | null {
	if (picNode === null) {
		return null;
	}
	const lineNode = evaluateXPathToFirstNode(
		`./${QNS.pic}spPr/${QNS.a}ln`,
		picNode
	);
	if (lineNode === null) {
		return null;
	}
	const width = evaluateXPathToString(`./@w/string()`, lineNode);
	const color = evaluateXPathToString(
		`./${QNS.a}solidFill/${QNS.a}srgbClr/@val/string()`,
		lineNode
	);
	const type = evaluateXPathToString(
		`./${QNS.a}prstDash/@val/string()`,
		lineNode
	);
	return {
		width: width ? emu(Number(width)) : null,
		color: color || null,
		type: (type as ImageBorderType) || null,
	};
}

type ExtractedBlipNodeData = {
	/**
	 * Null when the picture has no bytes inside the package.
	 */
	main: {
		data: Promise<Uint8Array>;
		location: string;
		relationshipId?: string;
	} | null;
	svg?: {
		data: Promise<string>;
		location: string;
	};
	source: ImageSource;
	externalUrl?: string;
};

/**
 * Resolves the relationships a picture points at to its bytes, or to the reason there are none:
 * the relationship is missing from the package, or the picture is linked from outside it.
 */
function readImageRelationship(
	archive: Archive,
	relationships: RelationshipsXml,
	embedRelationshipId: string,
	linkRelationshipId?: string
): ExtractedBlipNodeData {
	const embedMeta = relationships.meta.find(
		({ id }) => id === embedRelationshipId
	);
	if (!embedMeta || embedMeta.isExternal) {
		const linkMeta = relationships.meta.find(
			({ id }) => id === linkRelationshipId
		);
		const externalMeta = [embedMeta, linkMeta].find(
			(meta) => meta?.isExternal
		);
		return externalMeta
			? {
					main: null,
					source: 'external',
					externalUrl: externalMeta.target,
				}
			: { main: null, source: 'missing' };
	}
	const location = embedMeta.target;
	return {
		main: {
			data: archive.readBinary(location),
			location,
			relationshipId: embedRelationshipId,
		},
		source: 'embedded',
	};
}

function extractDataFromBlipNode(
	archive: Archive,
	relationships: RelationshipsXml,
	blipNode: Node
): ExtractedBlipNodeData {
	const blipEmbedRel = evaluateXPathToString(
		`@${QNS.r}embed/string()`,
		blipNode
	);
	const linkRel = evaluateXPathToString(`@${QNS.r}link/string()`, blipNode);
	const allLocationsAndData = readImageRelationship(
		archive,
		relationships,
		blipEmbedRel,
		linkRel
	);
	if (allLocationsAndData.source !== 'embedded') {
		return allLocationsAndData;
	}

	const blipextLst = evaluateXPathToNodes(`./extLst/*`, blipNode);
	blipextLst.forEach((node) => {
		if (node.nodeType !== 1) {
			return;
		}
		const element = node as Element;
		const extensionUri = element.getAttribute('uri');

		if (extensionUri === extensionListUris.svg) {
			const extensionRel = element.children[0].getAttributeNS(
				NamespaceUri.r,
				'embed'
			);
			if (extensionRel === null) {
				throw new Error(
					'Failed to load image SVG extension. SVG extension URI found in extLst but its node does not follow the known format.'
				);
			}
			const location = relationships.getTarget(extensionRel);
			const data = archive.readText(location);

			allLocationsAndData.svg = {
				location,
				data,
			};

			return;
		}

		// Implement other similar blip extensions here
		// if (extensionUri === "some other rui") { }
	});

	return allLocationsAndData;
}
