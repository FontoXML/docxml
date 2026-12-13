import {
	type ComponentContext,
	Component,
} from '../../../classes/src/Component.ts';
import { RelationshipType } from '../../../enums.ts';
import type { EndnotesXml } from '../../../files/src/EndnotesXml.ts';
import type { FootnotesXml } from '../../../files/src/FootnotesXml.ts';
import type { NoteChild } from '../../../files/src/notes.ts';
import { registerComponent } from '../../../utilities/src/components.ts';
import { create } from '../../../utilities/src/dom.ts';
import { QNS } from '../../../utilities/src/namespaces.ts';
import { evaluateXPathToMap } from '../../../utilities/src/xquery.ts';

/**
 * Whether a {@link NoteReference} points to a footnote or to an endnote.
 */
export type NoteType = 'footnote' | 'endnote';

/**
 * A type describing the props accepted by {@link NoteReference}.
 */
export type NoteReferenceProps = {
	type: NoteType;

	/**
	 * The identifier of the note in the footnotes or endnotes part.
	 */
	id: number;

	/**
	 * Set when the reference shows a custom mark instead of the note's number
	 * (`w:customMarkFollows`).
	 */
	customMarkFollows?: boolean;

	/**
	 * The text of the custom mark, when it directly follows the reference in the same run. That
	 * text is part of the reference and is not another child of the run. Null when there is no
	 * custom mark, or when it is not plain text (such as a symbol).
	 */
	customMark?: string | null;
};

/**
 * The XPath predicate for a `w:t` that holds the custom mark of the note reference before it.
 * {@link Text} uses it to leave the mark to the reference.
 */
export const IS_CUSTOM_MARK_TEXT = `preceding-sibling::*[1][
	(self::${QNS.w}footnoteReference or self::${QNS.w}endnoteReference)
	and docxml:st-on-off(@${QNS.w}customMarkFollows)
]`;

/**
 * A reference, inside a run, to a footnote (`w:footnoteReference`) or an endnote
 * (`w:endnoteReference`).
 *
 * The note must exist in the footnotes or endnotes part; this component does not add it.
 */
export class NoteReference extends Component<NoteReferenceProps> {
	public static override readonly children: string[] = [];

	public static override readonly mixed: boolean = false;

	#content: NoteChild[] = [];

	/**
	 * The blocks of the note this reference points to, in document order. Empty when the reference
	 * was not read from a DOCX file, or when the package has no such note.
	 */
	public get content(): NoteChild[] {
		return this.#content;
	}

	/**
	 * Creates an XML DOM node for this component instance.
	 */
	public override toNode(): Node[] {
		const name =
			this.props.type === 'endnote'
				? 'endnoteReference'
				: 'footnoteReference';
		const reference = create(
			`element ${QNS.w}${name} {
				if ($customMarkFollows) then attribute ${QNS.w}customMarkFollows { "1" } else (),
				attribute ${QNS.w}id { $id }
			}`,
			{
				id: this.props.id,
				customMarkFollows: !!this.props.customMarkFollows,
			}
		);
		if (!this.props.customMark) {
			return [reference];
		}
		return [
			reference,
			create(
				`element ${QNS.w}t {
					attribute xml:space { "preserve" },
					$mark
				}`,
				{ mark: this.props.customMark }
			),
		];
	}

	/**
	 * Asserts whether or not a given XML node correlates with this component.
	 */
	static override matchesNode(node: Node): boolean {
		return (
			node.nodeName === 'w:footnoteReference' ||
			node.nodeName === 'w:endnoteReference'
		);
	}

	/**
	 * Instantiate this component from the XML in an existing DOCX file, with the content of the
	 * note it points to.
	 */
	static override fromNode(
		node: Node,
		context: ComponentContext
	): NoteReference {
		const props = evaluateXPathToMap<NoteReferenceProps>(
			`map {
				"type": if (self::${QNS.w}endnoteReference) then "endnote" else "footnote",
				"id": @${QNS.w}id/number(),
				"customMarkFollows": docxml:st-on-off(@${QNS.w}customMarkFollows),
				"customMark": following-sibling::${QNS.w}t[1][${IS_CUSTOM_MARK_TEXT}]/string()
			}`,
			node
		);
		const reference = new NoteReference({
			...props,
			customMark: props.customMark ?? null,
		});
		reference.#content = findNoteContent(reference.props, context);
		return reference;
	}
}

function findNoteContent(
	{ type, id }: NoteReferenceProps,
	{ relationships }: ComponentContext
): NoteChild[] {
	const notesType =
		type === 'endnote'
			? RelationshipType.endnotes
			: RelationshipType.footnotes;
	const notes = relationships?.findInstance<FootnotesXml | EndnotesXml>(
		(meta) => meta.type === notesType
	);
	return notes?.get(id)?.content ?? [];
}

registerComponent(NoteReference);
