import './Field.ts';
import './Hyperlink.ts';
import './Text.ts';
import {
	Component,
	type ComponentAncestor,
	type ComponentContext,
} from '../../../classes/src/Component.ts';
import {
	createChildComponentsFromNodes,
	registerComponent,
} from '../../../utilities/src/components.ts';
import { create } from '../../../utilities/src/dom.ts';
import { QNS } from '../../../utilities/src/namespaces.ts';
import { evaluateXPathToMap } from '../../../utilities/src/xquery.ts';
import type { Deletion } from '../../track-changes/src/Deletion.ts';
import type { Insertion } from '../../track-changes/src/Insertion.ts';
import type { MoveFrom } from '../../track-changes/src/MoveFrom.ts';
import type { MoveFromRangeEnd } from '../../track-changes/src/MoveFromRangeEnd.ts';
import type { MoveFromRangeStart } from '../../track-changes/src/MoveFromRangeStart.ts';
import type { MoveTo } from '../../track-changes/src/MoveTo.ts';
import type { MoveToRangeEnd } from '../../track-changes/src/MoveToRangeEnd.ts';
import type { MoveToRangeStart } from '../../track-changes/src/MoveToRangeStart.ts';
import type { BookmarkRangeEnd } from './BookmarkRangeEnd.ts';
import type { BookmarkRangeStart } from './BookmarkRangeStart.ts';
import type { Field } from './Field.ts';
import type { Hyperlink } from './Hyperlink.ts';
import type { Paragraph } from './Paragraph.ts';
import type { Table } from './Table.ts';
import type { Text } from './Text.ts';

/**
 * A type describing the components accepted as children of {@link StructuredDocument}.
 *
 * A block-level content control (in the body, a cell or another content control) holds
 * block content such as {@link Paragraph} and {@link Table}. An inline content control (in a
 * {@link Paragraph}) holds inline content such as {@link Text}, {@link Hyperlink} and {@link Field}.
 */
export type StructuredDocumentChild =
	| Text
	| Hyperlink
	| Field
	| Paragraph
	| Table
	| BookmarkRangeStart
	| BookmarkRangeEnd
	| MoveTo
	| MoveFrom
	| MoveToRangeStart
	| MoveToRangeEnd
	| MoveFromRangeStart
	| MoveFromRangeEnd
	| Insertion
	| Deletion
	| StructuredDocument;

/**
 * A type describing the props accepted by {@link }.
 */
export type StructuredDocumentProps = {
	/**
	 * Controls how the structured document tag (content control) is rendered in Word.
	 *
	 * This maps to the `w15:appearance` element (Word 2013+ extension). Possible values:
	 * - `boundingBox` — the default; shows the control's blue bounding box with a title tab.
	 * - `tags` — shows start/end tag markers around the content.
	 * - `hidden` — shows no decoration at all (no box, no tags).
	 *
	 * @see https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2013.word.sdtappearance
	 */
	appearance?: 'boundingBox' | 'tags' | 'hidden' | null;
	/**
	 * Friendly name associated with the current structured document tag.
	 */
	alias?: string | null;
	/**
	 * Set of behaviors which shall be applied to the contents of the parent structured document tag
	 * when the contents of this documents are edited
	 *
	 * @see https://c-rex.net/samples/ooxml/e1/Part4/OOXML_P4_DOCX_lock_topic_ID0EN6PS.html#topic_ID0EN6PS
	 */
	lock?:
		// Contents Cannot Be Edited At Runtime
		| 'contentLocked'
		// Contents Cannot Be Edited At Runtime And SDT Cannot Be Deleted
		| 'sdtContentLocked'
		// SDT Cannot Be Deleted
		| 'sdtLocked'
		// No Locking.  Used by Word by default.
		| 'unlocked'
		| null;
	/**
	 * This element specifies a programmatic tag associated with the current structured document tag.
	 * A programmatic tag is an arbitrary string which applications may associate with a structured
	 * document tag in order to identify it without providing a visible friendly name.
	 */
	tag?: string | null;
};

/**
 * A component that represents a structured document tag (content control) in your DOCX
 * document, which is a container for other content.
 */
export class StructuredDocument extends Component<
	StructuredDocumentProps,
	StructuredDocumentChild
> {
	public static override readonly children: string[] = [
		'Text',
		'Hyperlink',
		'Field',
		'Paragraph',
		'Table',
		'BookmarkRangeEnd',
		'BookmarkRangeStart',
		'MoveTo',
		'MoveFrom',
		'MoveToRangeStart',
		'MoveToRangeEnd',
		'MoveFromRangeStart',
		'MoveFromRangeEnd',
		'Insertion',
		'Deletion',
		this.name,
	];
	public static override readonly mixed: boolean = false;

	/**
	 * Creates an XML DOM node for this component instance.
	 */
	public override async toNode(ancestry: ComponentAncestor[]): Promise<Node> {
		const properties = create(
			`
                element ${QNS.w}sdtPr {
                    if (exists($appearance)) then element ${QNS.w15}appearance {
                        attribute ${QNS.w15}val { $appearance }
                    } else (),
                    if (exists($alias)) then element ${QNS.w}alias {
                        attribute ${QNS.w}val { $alias }
                    } else (),
                    if (exists($lock)) then element ${QNS.w}lock {
                        attribute ${QNS.w}val { $lock }
                    } else (),
                    if (exists($tag)) then element ${QNS.w}tag {
                        attribute ${QNS.w}val { $tag }
                    } else ()
                }
            `,
			{
				appearance: this.props.appearance || null,
				alias: this.props.alias || null,
				lock: this.props.lock || null,
				tag: this.props.tag || null,
			}
		);
		return create(
			`
                element ${QNS.w}sdt {
                    $stdPr,
                    element ${QNS.w}sdtContent {
                        $children
                    }
                }
            `,
			{ stdPr: properties, children: await this.childrenToNode(ancestry) }
		);
	}

	/**
	 * Asserts whether or not a given XML node correlates with this component.
	 */
	static override matchesNode(node: Node): boolean {
		return node.nodeName === 'w:sdt';
	}

	/**
	 * Instantiate this component from the XML in an existing DOCX file.
	 */
	static override fromNode(
		node: Node,
		context: ComponentContext
	): StructuredDocument {
		const { stdPr, children } = evaluateXPathToMap<{
			stdPr: StructuredDocumentProps;
			children: Node[];
		}>(
			`map {
				"stdPr": ./${QNS.w}sdtPr/map {
					"appearance": ./${QNS.w15}appearance/@${QNS.w15}val/string(),
					"alias": ./${QNS.w}alias/@${QNS.w}val/string(),
					"lock": ./${QNS.w}lock/@${QNS.w}val/string(),
					"tag": ./${QNS.w}tag/@${QNS.w}val/string()
				},
				"children": array{ ./${QNS.w}sdtContent/(
					${QNS.w}r |
					${QNS.w}hyperlink |
					${QNS.w}fldSimple |
					${QNS.w}p |
					${QNS.w}tbl |
					${QNS.w}bookmarkStart |
					${QNS.w}bookmarkEnd | 
					${QNS.w}moveTo | 
					${QNS.w}moveFrom | 
					${QNS.w}moveToRangeStart | 
					${QNS.w}moveToRangeEnd | 
					${QNS.w}moveFromRangeStart | 
					${QNS.w}moveFromRangeEnd |
					${QNS.w}ins |
					${QNS.w}del |
					${QNS.w}sdt
				)}
			}`,
			node
		);

		return new StructuredDocument(
			stdPr,
			...createChildComponentsFromNodes<StructuredDocumentChild>(
				this.children,
				children,
				context
			)
		);
	}
}

registerComponent(StructuredDocument);
