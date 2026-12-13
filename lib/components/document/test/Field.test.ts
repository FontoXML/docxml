import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../../classes/src/Archive.ts';
import { Bookmarks } from '../../../classes/src/Bookmarks.ts';
import type { ComponentContext } from '../../../classes/src/Component.ts';
import { create } from '../../../utilities/src/dom.ts';
import { NamespaceUri } from '../../../utilities/src/namespaces.ts';
import { BookmarkRangeEnd } from '../src/BookmarkRangeEnd.ts';
import { BookmarkRangeStart } from '../src/BookmarkRangeStart.ts';
import { Field } from '../src/Field.ts';
import { Paragraph } from '../src/Paragraph.ts';
import { Text } from '../src/Text.ts';

const emptyContext: ComponentContext = {
	archive: new Archive(),
	relationships: null,
};

const PAGE_FIELD = `
	<w:fldSimple xmlns:w="${NamespaceUri.w}" w:instr=" PAGE \\* MERGEFORMAT " w:dirty="1">
		<w:r><w:t>1</w:t></w:r>
	</w:fldSimple>
`;

describe('Field', () => {
	describe('fromNode', () => {
		it('reads the instruction from w:instr', () => {
			const field = Field.fromNode(create(PAGE_FIELD), emptyContext);
			expect(field.props.instruction).toBe(' PAGE \\* MERGEFORMAT ');
		});

		it('reads the dirty flag and the result runs', () => {
			const field = Field.fromNode(create(PAGE_FIELD), emptyContext);
			expect(field.props.isDirty).toBe(true);
			expect(field.children).toHaveLength(1);
			expect(field.children[0]).toBeInstanceOf(Text);
		});

		it('reads the instruction of a field in a paragraph', () => {
			const paragraph = Paragraph.fromNode(
				create(`
					<w:p xmlns:w="${NamespaceUri.w}">
						<w:fldSimple w:instr=" DATE \\@ &quot;d MMMM yyyy&quot; ">
							<w:r><w:t>13 December 2026</w:t></w:r>
						</w:fldSimple>
					</w:p>
				`),
				emptyContext
			);
			expect((paragraph.children[0] as Field).props.instruction).toBe(
				' DATE \\@ "d MMMM yyyy" '
			);
		});
	});

	describe('round trip', () => {
		it('writes the instruction it read back to w:instr', async () => {
			const field = Field.fromNode(create(PAGE_FIELD), emptyContext);
			const node = (await field.toNode([])) as Element;
			expect(node.getAttributeNS(NamespaceUri.w, 'instr')).toBe(
				' PAGE \\* MERGEFORMAT '
			);
			expect(Field.fromNode(node, emptyContext).props.instruction).toBe(
				' PAGE \\* MERGEFORMAT '
			);
		});
	});

	describe('with bookmarks', () => {
		const field = Field.fromNode(
			create(`
				<w:fldSimple xmlns:w="${NamespaceUri.w}" w:instr=" PAGE ">
					<w:bookmarkStart w:id="4" w:name="inside_field"/>
					<w:r><w:t>1</w:t></w:r>
					<w:bookmarkEnd w:id="4"/>
				</w:fldSimple>
			`),
			{ ...emptyContext, bookmarks: new Bookmarks() }
		);

		it('keeps the bookmark start and end next to the result runs', () => {
			expect(field.children).toHaveLength(3);
			expect(field.children[0]).toBeInstanceOf(BookmarkRangeStart);
			expect(field.children[1]).toBeInstanceOf(Text);
			expect(field.children[2]).toBeInstanceOf(BookmarkRangeEnd);
		});

		it('reads the bookmark id and name', () => {
			expect((field.children[0] as BookmarkRangeStart).props.name).toBe(
				'inside_field'
			);
			expect((field.children[2] as BookmarkRangeEnd).props.id).toBe(4);
		});
	});
});
