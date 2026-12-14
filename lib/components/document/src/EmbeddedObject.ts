import {
	Component,
	type ComponentAncestor,
	type ComponentContext,
} from '../../../classes/src/Component.ts';
import { registerComponent } from '../../../utilities/src/components.ts';
import { QNS } from '../../../utilities/src/namespaces.ts';
import {
	type RelatedPart,
	readRelatedPart,
} from '../../../utilities/src/related-parts.ts';
import { evaluateXPathToString } from '../../../utilities/src/xquery.ts';

const OFFICE_RELATIONSHIPS =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * The relationship type of an embedded document (a `.docx`, `.xlsx`, ...) kept as a package.
 */
const PACKAGE_RELATIONSHIP_TYPE = `${OFFICE_RELATIONSHIPS}/package`;

/**
 * A type describing the components accepted as children of {@link EmbeddedObject}.
 */
export type EmbeddedObjectChild = never;

/**
 * What an {@link EmbeddedObject} holds: an OLE object stored as a binary (`ole`), or a document
 * stored as a package (`package`).
 */
export type EmbeddedObjectKind = 'ole' | 'package';

/**
 * The package part that holds the content of an {@link EmbeddedObject}.
 */
export type EmbeddedObjectPart = RelatedPart & {
	/**
	 * The file name of the part, with its extension (`Microsoft_Word_Document1.docx`).
	 */
	fileName: string;
	/**
	 * The extension of the file name, with its leading dot (`.docx`), or `null` if it has none.
	 */
	extension: string | null;
};

/**
 * A type describing the props accepted by {@link EmbeddedObject}.
 */
export type EmbeddedObjectProps = {
	kind: EmbeddedObjectKind;
	/**
	 * The program that created the object (`Word.Document.12`), or `null` if the object names none.
	 */
	progId: string | null;
	/**
	 * The part that holds the object. `null` when the object has no relationship, or the document
	 * has no relationship by the ID that the object references.
	 */
	part: EmbeddedObjectPart | null;
};

/**
 * A component that represents an object that is embedded in a document by OLE, such as a document
 * or a spreadsheet. It is read-only. It tells what the object is and where its content is in the
 * package, but it does not read that content.
 */
export class EmbeddedObject extends Component<
	EmbeddedObjectProps,
	EmbeddedObjectChild
> {
	public static override readonly children: string[] = [];

	public static override readonly mixed: boolean = false;

	#source: Node | null = null;

	/**
	 * Creates an XML DOM node for this component instance. Only an object that was read from a
	 * document can be written, and it is written as it was read.
	 */
	public override toNode(_ancestry: ComponentAncestor[]): Node {
		if (!this.#source) {
			throw new Error(
				'Cannot serialize an embedded object that was not read from a document'
			);
		}
		return this.#source.cloneNode(true);
	}

	/**
	 * Asserts whether or not a given XML node correlates with this component.
	 */
	static override matchesNode(node: Node): boolean {
		return node.nodeName === 'w:object';
	}

	/**
	 * Instantiate this component from the XML in an existing DOCX file.
	 */
	static override fromNode(
		node: Node,
		context: ComponentContext
	): EmbeddedObject {
		const relatedPart = readRelatedPart(
			evaluateXPathToString(
				`./${QNS.o}OLEObject/@${QNS.r}id/string()`,
				node
			),
			context
		);

		let part: EmbeddedObjectPart | null = null;
		if (relatedPart) {
			const fileName = relatedPart.location.split('/').pop() ?? '';
			const extensionStart = fileName.lastIndexOf('.');
			part = {
				...relatedPart,
				fileName,
				extension:
					extensionStart >= 0
						? fileName.substring(extensionStart)
						: null,
			};
		}

		const object = new EmbeddedObject({
			kind:
				(part?.relationshipType as string | undefined) ===
				PACKAGE_RELATIONSHIP_TYPE
					? 'package'
					: 'ole',
			progId:
				evaluateXPathToString(
					`./${QNS.o}OLEObject/@ProgID/string()`,
					node
				) || null,
			part,
		});
		object.#source = node;
		return object;
	}
}

registerComponent(EmbeddedObject);
