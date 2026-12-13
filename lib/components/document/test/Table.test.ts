/** @jsx jsx */
import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../../classes/src/Archive.ts';
import type { ComponentContext } from '../../../classes/src/Component.ts';
import { create, serialize } from '../../../utilities/src/dom.ts';
import { twip } from '../../../utilities/src/length.ts';
import { NamespaceUri, QNS } from '../../../utilities/src/namespaces.ts';
import { evaluateXPathToString } from '../../../utilities/src/xquery.ts';
import type { Cell } from '../src/Cell.ts';
import { Paragraph } from '../src/Paragraph.ts';
import type { Row } from '../src/Row.ts';
import { Table } from '../src/Table.ts';

const emptyContext: ComponentContext = {
	archive: new Archive(),
	relationships: null,
};

describe('Table', () => {
	//    +---------+----+
	//    |0        |1   |
	//    |         +----+
	//    |         |2   |
	//    +---------+    |
	//    |3        |    |
	//    +---------+----+
	const table = Table.fromNode(
		create(`
			<w:tbl xmlns:w="${NamespaceUri.w}">
				<w:tblGrid>
					<w:gridCol w:w="960"/>
					<w:gridCol w:w="960"/>
					<w:gridCol w:w="960"/>
					<w:gridCol w:w="960"/>
					<w:tblGridChange w:id="1">
						<w:tblGrid>
							<w:gridCol w:w="480"/>
							<w:gridCol w:w="480"/>
							<w:gridCol w:w="480"/>
							<w:gridCol w:w="480"/>
						</w:tblGrid>
					</w:tblGridChange>
				</w:tblGrid>
				<w:tr>
					<w:tc>
						<w:tcPr>
							<w:gridSpan w:val="2" />
							<w:vMerge w:val="restart" />
						</w:tcPr>
						<w:p>
							<w:pPr>
								<w:rPr />
							</w:pPr>
							<w:r>
								<w:rPr />
								<w:t xml:space="preserve">A1/B1/A2/B2</w:t>
							</w:r>
						</w:p>
					</w:tc>
					<w:tc>
						<w:p>
							<w:pPr>
								<w:rPr />
							</w:pPr>
							<w:r>
								<w:rPr />
								<w:t xml:space="preserve">C1</w:t>
							</w:r>
						</w:p>
					</w:tc>
				</w:tr>
				<w:tr>
					<w:tc>
						<w:tcPr>
							<w:gridSpan w:val="2" />
							<w:vMerge w:val="continue" />
						</w:tcPr>
						<w:p />
					</w:tc>
					<w:tc>
						<w:tcPr>
							<w:vMerge w:val="restart" />
						</w:tcPr>
						<w:p>
							<w:pPr>
								<w:rPr />
							</w:pPr>
							<w:r>
								<w:rPr />
								<w:t xml:space="preserve">C2/C3</w:t>
							</w:r>
						</w:p>
					</w:tc>
				</w:tr>
				<w:tr>
					<w:tc>
						<w:tcPr>
							<w:gridSpan w:val="2" />
						</w:tcPr>
						<w:p>
							<w:pPr>
								<w:rPr />
							</w:pPr>
							<w:r>
								<w:rPr />
								<w:t xml:space="preserve">A3/B3</w:t>
							</w:r>
						</w:p>
					</w:tc>
					<w:tc>
						<w:tcPr>
							<w:vMerge w:val="continue" />
						</w:tcPr>
						<w:p />
					</w:tc>
				</w:tr>
				<w:tr>
					<w:tc>
						<w:p>
							<w:pPr>
								<w:rPr />
							</w:pPr>
							<w:r>
								<w:rPr />
								<w:t xml:space="preserve">A4</w:t>
							</w:r>
						</w:p>
					</w:tc>
					<w:tc>
						<w:p>
							<w:pPr>
								<w:rPr />
							</w:pPr>
							<w:r>
								<w:rPr />
								<w:t xml:space="preserve">B4</w:t>
							</w:r>
						</w:p>
					</w:tc>
					<w:tc>
						<w:p>
							<w:pPr>
								<w:rPr />
							</w:pPr>
							<w:r>
								<w:rPr />
								<w:t xml:space="preserve">C4</w:t>
							</w:r>
						</w:p>
					</w:tc>
				</w:tr>
			</w:tbl>
		`),
		emptyContext
	);
	it('Table grid has been defined', () => {
		expect(table.props.columnWidths).toEqual([
			twip(960),
			twip(960),
			twip(960),
			twip(960),
		]);
	});

	it('Table grid has been changed', () => {
		expect(table.props.columnWidthChange?.cols).toEqual([
			twip(480),
			twip(480),
			twip(480),
			twip(480),
		]);
	});

	it('Row 0 has the correct amount of cells', () =>
		expect(table.children[0].children).toHaveLength(2));

	it('Row 1 has the correct amount of cells', () =>
		expect(table.children[1].children).toHaveLength(1));

	it('Row 2 has the correct amount of cells', () =>
		expect(table.children[2].children).toHaveLength(1));

	it('Cell 0 (rowspan and colspan) is parsed correctly', () => {
		const cell = table.children[0].children[0];
		expect(cell.props.colSpan).toBe(2);
		expect(cell.props.rowSpan).toBe(2);
		expect(cell.children).toHaveLength(1);
	});

	it('Cell 1 (no spans) is parsed correctly', () => {
		const cell = table.children[0].children[1];
		expect(cell.props.colSpan).toBe(1);
		expect(cell.props.rowSpan).toBe(1);
		expect(cell.children).toHaveLength(1);
	});

	it('Cell 2 (rowspan) is parsed correctly', () => {
		const cell = table.children[1].children[0];
		expect(cell.props.colSpan).toBe(1);
		expect(cell.props.rowSpan).toBe(2);
		expect(cell.children).toHaveLength(1);
	});

	it('Cell 3 (colspan) is parsed correctly', () => {
		const cell = table.children[2].children[0];
		expect(cell.props.colSpan).toBe(2);
		expect(cell.props.rowSpan).toBe(1);
		expect(cell.children).toHaveLength(1);
	});
});

describe('Table with a nested table in a cell', () => {
	const table = Table.fromNode(
		create(`
			<w:tbl xmlns:w="${NamespaceUri.w}">
				<w:tblGrid>
					<w:gridCol w:w="4320"/>
				</w:tblGrid>
				<w:tr>
					<w:tc>
						<w:p><w:r><w:t>Before</w:t></w:r></w:p>
						<w:tbl>
							<w:tblGrid>
								<w:gridCol w:w="2160"/>
							</w:tblGrid>
							<w:tr>
								<w:tc>
									<w:p><w:r><w:t>Inner</w:t></w:r></w:p>
								</w:tc>
							</w:tr>
						</w:tbl>
						<w:p><w:r><w:t>After</w:t></w:r></w:p>
					</w:tc>
				</w:tr>
			</w:tbl>
		`),
		emptyContext
	);
	const outerCell = (table.children[0] as Row).children[0] as Cell;

	it('parses the nested table as a child of the cell, between its paragraphs', () => {
		expect(outerCell.children).toHaveLength(3);
		expect(outerCell.children[0]).toBeInstanceOf(Paragraph);
		expect(outerCell.children[1]).toBeInstanceOf(Table);
		expect(outerCell.children[2]).toBeInstanceOf(Paragraph);
	});

	it('serializes the nested table in place', async () => {
		const node = await table.toNode([]);
		expect(serialize(node)).toContain('Inner');
		expect(
			evaluateXPathToString(
				`string-join(./${QNS.w}tr/${QNS.w}tc/*/local-name(), ' ')`,
				node
			)
		).toBe('tcPr p tbl p');
	});
});

describe('Table with a content control around a cell', () => {
	//    +---+-------+---+
	//    |A  |B      |C  |
	//    +---+       +---+
	//    |D  |       |F  |
	//    +---+-------+---+
	//    |G  |H      |I  |
	//    +---+-------+---+
	// B, E (merged away) and H are each wrapped in a w:sdt; B spans two columns and two rows.
	const table = Table.fromNode(
		create(`
			<w:tbl xmlns:w="${NamespaceUri.w}">
				<w:tblGrid>
					<w:gridCol w:w="1000"/>
					<w:gridCol w:w="1000"/>
					<w:gridCol w:w="1000"/>
					<w:gridCol w:w="1000"/>
				</w:tblGrid>
				<w:tr>
					<w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
					<w:sdt>
						<w:sdtPr><w:alias w:val="Cell control" /></w:sdtPr>
						<w:sdtContent>
							<w:tc>
								<w:tcPr>
									<w:gridSpan w:val="2" />
									<w:vMerge w:val="restart" />
								</w:tcPr>
								<w:p><w:r><w:t>B</w:t></w:r></w:p>
							</w:tc>
						</w:sdtContent>
					</w:sdt>
					<w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
				</w:tr>
				<w:tr>
					<w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
					<w:sdt>
						<w:sdtPr />
						<w:sdtContent>
							<w:tc>
								<w:tcPr>
									<w:gridSpan w:val="2" />
									<w:vMerge />
								</w:tcPr>
								<w:p><w:r><w:t>E</w:t></w:r></w:p>
							</w:tc>
						</w:sdtContent>
					</w:sdt>
					<w:tc><w:p><w:r><w:t>F</w:t></w:r></w:p></w:tc>
				</w:tr>
				<w:tr>
					<w:tc><w:p><w:r><w:t>G</w:t></w:r></w:p></w:tc>
					<w:sdt>
						<w:sdtPr />
						<w:sdtContent>
							<w:tc>
								<w:tcPr>
									<w:gridSpan w:val="2" />
								</w:tcPr>
								<w:p><w:r><w:t>H</w:t></w:r></w:p>
							</w:tc>
						</w:sdtContent>
					</w:sdt>
					<w:tc><w:p><w:r><w:t>I</w:t></w:r></w:p></w:tc>
				</w:tr>
			</w:tbl>
		`),
		emptyContext
	);
	const rows = table.children as Row[];

	it('reads the cell inside the content control once, in order', () => {
		expect(rows.map((row) => row.children.length)).toEqual([3, 2, 3]);
	});

	it('reads the colspan and rowspan of the wrapped cell', () => {
		const cell = rows[0].children[1] as Cell;
		expect(cell.props.colSpan).toBe(2);
		expect(cell.props.rowSpan).toBe(2);
		expect((rows[2].children[1] as Cell).props.colSpan).toBe(2);
		expect((rows[2].children[1] as Cell).props.rowSpan).toBe(1);
	});

	it('places the cells after the wrapped cell in the right column', () => {
		expect(table.model.getCellInfo(rows[0].children[2] as Cell).column).toBe(3);
		expect(table.model.getCellInfo(rows[1].children[1] as Cell).column).toBe(3);
		expect(table.model.getCellInfo(rows[2].children[2] as Cell).column).toBe(3);
	});

	it('serializes the text of every cell, in order', async () => {
		const node = await table.toNode([]);
		expect(
			evaluateXPathToString(
				`string-join(.//${QNS.w}t, '')`,
				create(serialize(node))
			)
		).toBe('ABCDFGHI');
	});
});
