import type { Archive } from '../../classes/src/Archive.ts';
import { XmlFileWithContentTypes } from '../../classes/src/XmlFile.ts';
import { FileMime } from '../../enums.ts';
import { parse } from '../../utilities/src/dom.ts';
import type { ContentTypesXml } from './ContentTypesXml.ts';
import { type NoteChild, readNotesPart } from './notes.ts';
import type { File, RelationshipsXml } from './RelationshipsXml.ts';

/**
 * A type describing an endnote.
 */
export type Endnote = {
	id: number;
	content: NoteChild[];
};

/**
 * The endnotes part. Its notes are read so that a caller can reach their content; the part is
 * written back as it was read.
 */
export class EndnotesXml extends XmlFileWithContentTypes {
	public static override contentType = FileMime.endnotes;

	readonly #xml: string;

	readonly #endnotes: Map<number, Endnote>;

	public readonly relationships: RelationshipsXml;

	protected constructor(
		location: string,
		xml: string,
		endnotes: Map<number, Endnote>,
		relationships: RelationshipsXml
	) {
		super(location);
		this.#xml = xml;
		this.#endnotes = endnotes;
		this.relationships = relationships;
	}

	/**
	 * Get all XmlFile instances related to this one, including self, so that the parts the notes
	 * point to are written back with it. A part that had no relationships part gets none.
	 */
	public override getRelated(): File[] {
		return this.relationships.meta.length
			? [this, ...this.relationships.getRelated()]
			: [this];
	}

	/**
	 * Get the endnote with the given identifier, as it is referenced from the document.
	 */
	public get(id: number): Endnote | undefined {
		return this.#endnotes.get(id);
	}

	protected override toNode(): Document {
		return parse(this.#xml);
	}

	/**
	 * Instantiate this class by looking at the DOCX XML for it. The separator endnotes are left out.
	 */
	public static override async fromArchive(
		archive: Archive,
		contentTypes: ContentTypesXml,
		location: string
	): Promise<EndnotesXml> {
		const { relationships, notes } = await readNotesPart(
			archive,
			contentTypes,
			location,
			'endnote'
		);
		return new EndnotesXml(
			location,
			await archive.readText(location),
			new Map(notes.map(({ id, content }) => [id, { id, content }])),
			relationships
		);
	}
}
