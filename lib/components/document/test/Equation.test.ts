import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../../classes/src/Archive.ts';
import type { ComponentContext } from '../../../classes/src/Component.ts';
import { create, serialize } from '../../../utilities/src/dom.ts';
import { NamespaceUri } from '../../../utilities/src/namespaces.ts';
import { evaluateXPathToNodes } from '../../../utilities/src/xquery.ts';
import { Equation } from '../src/Equation.ts';
import { Paragraph } from '../src/Paragraph.ts';
import { Text } from '../src/Text.ts';

const context: ComponentContext = {
	archive: new Archive(),
	relationships: null,
};

const NAMESPACES = `xmlns:w="${NamespaceUri.w}" xmlns:m="${NamespaceUri.m}"`;

describe('Equation in a Paragraph', () => {
	it('keeps an inline m:oMath between runs, as an inline equation', () => {
		const paragraph = Paragraph.fromNode(
			create(`
				<w:p ${NAMESPACES}>
					<w:r><w:t>before</w:t></w:r>
					<m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath>
					<w:r><w:t>after</w:t></w:r>
				</w:p>
			`),
			context
		);

		expect(paragraph.children).toHaveLength(3);
		expect(paragraph.children[0]).toBeInstanceOf(Text);
		const equation = paragraph.children[1] as Equation;
		expect(equation).toBeInstanceOf(Equation);
		expect(equation.props.display).toBe(false);
		expect(equation.props.node.nodeName).toBe('m:oMath');
		expect(equation.props.node.textContent).toBe('x+1');
		expect(paragraph.children[2]).toBeInstanceOf(Text);
	});

	it('keeps a display m:oMathPara as a display equation', () => {
		const paragraph = Paragraph.fromNode(
			create(`
				<w:p ${NAMESPACES}>
					<m:oMathPara>
						<m:oMath><m:r><m:t>a=b</m:t></m:r></m:oMath>
						<m:oMath><m:r><m:t>c=d</m:t></m:r></m:oMath>
					</m:oMathPara>
				</w:p>
			`),
			context
		);

		expect(paragraph.children).toHaveLength(1);
		const equation = paragraph.children[0] as Equation;
		expect(equation).toBeInstanceOf(Equation);
		expect(equation.props.display).toBe(true);
		expect(equation.props.node.nodeName).toBe('m:oMathPara');
		expect(equation.props.node.textContent).toBe('a=bc=d');
	});

	it('exposes the revision marks on the runs of the equation', () => {
		const paragraph = Paragraph.fromNode(
			create(`
				<w:p ${NAMESPACES}>
					<m:oMath>
						<m:r><m:t>kept</m:t></m:r>
						<m:r>
							<w:rPr><w:del w:id="1" w:author="A" w:date="2024-01-01T00:00:00Z"/></w:rPr>
							<m:t>deleted</m:t>
						</m:r>
						<m:r>
							<w:rPr><w:ins w:id="2" w:author="A" w:date="2024-01-01T00:00:00Z"/></w:rPr>
							<m:t>inserted</m:t>
						</m:r>
					</m:oMath>
				</w:p>
			`),
			context
		);

		const { node } = (paragraph.children[0] as Equation).props;
		const textOfRunsWith = (revision: 'del' | 'ins') =>
			evaluateXPathToNodes(
				`.//Q{${NamespaceUri.m}}r[Q{${NamespaceUri.w}}rPr/Q{${NamespaceUri.w}}${revision}]/Q{${NamespaceUri.m}}t`,
				node
			).map((text) => text.textContent);
		expect(textOfRunsWith('del')).toEqual(['deleted']);
		expect(textOfRunsWith('ins')).toEqual(['inserted']);
	});

	it('serializes the equation back into the paragraph', async () => {
		const paragraph = Paragraph.fromNode(
			create(`
				<w:p ${NAMESPACES}>
					<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>
					<m:oMathPara><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></m:oMathPara>
				</w:p>
			`),
			context
		);

		const output = serialize(await paragraph.toNode([]));
		expect(output).toContain('<m:oMath');
		expect(output).toContain('<m:t>x</m:t>');
		expect(output).toContain('<m:oMathPara');
		expect(output).toContain('<m:t>y</m:t>');
	});
});

describe('Equation', () => {
	it('only matches OMML equation elements', () => {
		const inline = create(`<m:oMath xmlns:m="${NamespaceUri.m}" />`);
		const display = create(`<m:oMathPara xmlns:m="${NamespaceUri.m}" />`);
		const other = create(`<m:r xmlns:m="${NamespaceUri.m}" />`);

		expect(Equation.matchesNode(inline)).toBe(true);
		expect(Equation.matchesNode(display)).toBe(true);
		expect(Equation.matchesNode(other)).toBe(false);
	});

	it('does not modify the source node when serializing', () => {
		const source = create(
			`<m:oMath xmlns:m="${NamespaceUri.m}"><m:r><m:t>x</m:t></m:r></m:oMath>`
		);
		const equation = new Equation({ node: source, display: false });

		const copy = equation.toNode([]);

		expect(copy).not.toBe(source);
		expect(serialize(copy)).toBe(serialize(source));
	});
});
