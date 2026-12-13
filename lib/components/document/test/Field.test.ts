import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../../classes/src/Archive.ts';
import type { ComponentContext } from '../../../classes/src/Component.ts';
import { create } from '../../../utilities/src/dom.ts';
import { NamespaceUri } from '../../../utilities/src/namespaces.ts';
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
});
