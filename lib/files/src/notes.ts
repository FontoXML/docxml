import '../../components/document/src/Paragraph.ts';
import '../../components/document/src/Table.ts';

import { basename, dirname } from '@util-path';

import type { Archive } from '../../classes/src/Archive.ts';
import type { Paragraph } from '../../components/document/src/Paragraph.ts';
import type { Table } from '../../components/document/src/Table.ts';
import { createChildComponentsFromNodes } from '../../utilities/src/components.ts';
import { QNS } from '../../utilities/src/namespaces.ts';
import { evaluateXPathToArray } from '../../utilities/src/xquery.ts';
import type { ContentTypesXml } from './ContentTypesXml.ts';
import { RelationshipsXml } from './RelationshipsXml.ts';

/**
 * A block in a footnote or an endnote.
 */
export type NoteChild = Paragraph | Table;

/**
 * A footnote or an endnote as it is read from its part.
 */
export type ReadNote = {
	id: number;
	content: NoteChild[];

	/**
	 * Whether the note has its own number (`w:footnoteRef` or `w:endnoteRef`).
	 */
	hasNumber: boolean;

	/**
	 * The character style of the note's own number.
	 */
	style?: string;
};

/**
 * Reads the notes of a footnotes or endnotes part, leaving the separator notes out, and the
 * relationships that the notes resolve against.
 */
export async function readNotesPart(
	archive: Archive,
	contentTypes: ContentTypesXml,
	location: string,
	kind: 'footnote' | 'endnote'
): Promise<{ relationships: RelationshipsXml; notes: ReadNote[] }> {
	const relsLocation = `${dirname(location)}/_rels/${basename(location)}.rels`;
	const relationships = archive.hasFile(relsLocation)
		? await RelationshipsXml.fromArchive(
				archive,
				contentTypes,
				relsLocation
			)
		: new RelationshipsXml(relsLocation);
	const notes = evaluateXPathToArray(
		`array {
			/*/${QNS.w}${kind}[not(@${QNS.w}type = ("separator", "continuationSeparator", "continuationNotice"))]/map {
				"id": @${QNS.w}id/number(),
				"content": array { ./(${QNS.w}p | ${QNS.w}tbl) },
				"hasNumber": exists(.//${QNS.w}${kind}Ref),
				"style": (.//${QNS.w}r[${QNS.w}${kind}Ref]/${QNS.w}rPr/${QNS.w}rStyle/@${QNS.w}val/string())[1]
			}
		}`,
		await archive.readXml(location)
	).map(({ id, content, hasNumber, style }) => ({
		id,
		hasNumber,
		style: style || undefined,
		content: createChildComponentsFromNodes<NoteChild>(
			['Paragraph', 'Table'],
			content,
			{ archive, relationships }
		),
	}));
	return { relationships, notes };
}
