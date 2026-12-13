import {
	Component,
	type ComponentAncestor,
	type ComponentContext,
} from '../../../classes/src/Component.ts';
import { registerComponent } from '../../../utilities/src/components.ts';
import { type Length, emu } from '../../../utilities/src/length.ts';
import { QNS } from '../../../utilities/src/namespaces.ts';
import {
	type RelatedPart,
	readRelatedPart,
} from '../../../utilities/src/related-parts.ts';
import {
	evaluateXPathToBoolean,
	evaluateXPathToNumber,
	evaluateXPathToString,
} from '../../../utilities/src/xquery.ts';

const CHART = `${QNS.c}chart`;
const DIAGRAM_RELATIONSHIP_IDS = `${QNS.dgm}relIds`;

/**
 * A type describing the components accepted as children of {@link DrawingObject}.
 */
export type DrawingObjectChild = never;

/**
 * What a {@link DrawingObject} holds: a chart, or a SmartArt diagram.
 */
export type DrawingObjectKind = 'chart' | 'diagram';

/**
 * A type describing the props accepted by {@link DrawingObject}.
 */
export type DrawingObjectProps = {
	kind: DrawingObjectKind;
	/**
	 * The part with the chart, or for a diagram the part with its data. `null` when the document
	 * has no relationship by the ID that the drawing references.
	 */
	part: RelatedPart | null;
	width: Length;
	height: Length;
	title?: null | string;
	/**
	 * The alternative text of the drawing.
	 */
	alt?: null | string;
};

/**
 * A component that represents a drawing that is not a picture: a chart or a SmartArt diagram.
 * It is read-only. It tells what the drawing is and where its content is in the package, but it
 * does not read that content.
 */
export class DrawingObject extends Component<
	DrawingObjectProps,
	DrawingObjectChild
> {
	public static override readonly children: string[] = [];

	public static override readonly mixed: boolean = false;

	#source: Node | null = null;

	/**
	 * Creates an XML DOM node for this component instance. Only a drawing that was read from a
	 * document can be written, and it is written as it was read.
	 */
	public override toNode(_ancestry: ComponentAncestor[]): Node {
		if (!this.#source) {
			throw new Error(
				'Cannot serialize a drawing object that was not read from a document'
			);
		}
		return this.#source.cloneNode(true);
	}

	/**
	 * Asserts whether or not a given XML node correlates with this component. Only a drawing that
	 * holds a chart or a SmartArt diagram does. A picture is an {@link Image}.
	 */
	static override matchesNode(node: Node): boolean {
		return (
			node.nodeName === 'w:drawing' &&
			evaluateXPathToBoolean(
				`exists(./*/${QNS.a}graphic/${QNS.a}graphicData/(${CHART} | ${DIAGRAM_RELATIONSHIP_IDS}))`,
				node
			)
		);
	}

	/**
	 * Instantiate this component from the XML in an existing DOCX file.
	 */
	static override fromNode(
		node: Node,
		context: ComponentContext
	): DrawingObject {
		const isChart = evaluateXPathToBoolean(
			`exists(./*/${QNS.a}graphic/${QNS.a}graphicData/${CHART})`,
			node
		);
		const relationshipId = evaluateXPathToString(
			isChart
				? `./*/${QNS.a}graphic/${QNS.a}graphicData/${CHART}/@${QNS.r}id/string()`
				: `./*/${QNS.a}graphic/${QNS.a}graphicData/${DIAGRAM_RELATIONSHIP_IDS}/@${QNS.r}dm/string()`,
			node
		);

		const part = readRelatedPart(relationshipId, context);

		const extent = (name: string) =>
			emu(
				evaluateXPathToNumber(
					`(./*/${QNS.wp}extent/@${name}/number(), 0)[1]`,
					node
				)
			);

		const drawing = new DrawingObject({
			kind: isChart ? 'chart' : 'diagram',
			part,
			width: extent('cx'),
			height: extent('cy'),
			title:
				evaluateXPathToString(
					`./*/${QNS.wp}docPr/@name/string()`,
					node
				) || null,
			alt:
				evaluateXPathToString(
					`./*/${QNS.wp}docPr/@descr/string()`,
					node
				) || null,
		});
		drawing.#source = node;
		return drawing;
	}
}

registerComponent(DrawingObject);
