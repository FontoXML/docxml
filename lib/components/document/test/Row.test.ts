import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../../classes/src/Archive.ts';
import type { ComponentContext } from '../../../classes/src/Component.ts';
import { create } from '../../../utilities/src/dom.ts';
import { NamespaceUri } from '../../../utilities/src/namespaces.ts';
import type { Row } from '../src/Row.ts';
import { Table } from '../src/Table.ts';

const emptyContext: ComponentContext = {
	archive: new Archive(),
	relationships: null,
};

describe('Row with tracked changes', () => {
	const table = Table.fromNode(
		create(`
			<w:tbl xmlns:w="${NamespaceUri.w}">
				<w:tblGrid>
					<w:gridCol w:w="1000"/>
					<w:gridCol w:w="1000"/>
				</w:tblGrid>
				<w:tr>
					<w:tc><w:p><w:r><w:t>Plain</w:t></w:r></w:p></w:tc>
					<w:tc><w:p><w:r><w:t>Plain</w:t></w:r></w:p></w:tc>
				</w:tr>
				<w:tr>
					<w:trPr>
						<w:ins w:id="7" w:author="Alice" w:date="2024-01-02T03:04:05Z"/>
					</w:trPr>
					<w:tc><w:p><w:r><w:t>Inserted</w:t></w:r></w:p></w:tc>
					<w:tc><w:p><w:r><w:t>Inserted</w:t></w:r></w:p></w:tc>
				</w:tr>
				<w:tr>
					<w:trPr>
						<w:del w:id="8" w:author="Bob" w:date="2024-02-03T04:05:06Z"/>
					</w:trPr>
					<w:tc><w:p><w:r><w:t>Deleted</w:t></w:r></w:p></w:tc>
					<w:tc><w:p><w:r><w:t>Deleted</w:t></w:r></w:p></w:tc>
				</w:tr>
			</w:tbl>
		`),
		emptyContext
	);
	const rows = table.children as Row[];

	it('keeps tracked-inserted and tracked-deleted rows in the table', () => {
		expect(rows).toHaveLength(3);
	});

	it('reads the insertion on an inserted row', () => {
		expect(rows[0].props.insertion).toBeUndefined();
		expect(rows[1].props.insertion).toEqual({
			id: 7,
			author: 'Alice',
			date: new Date('2024-01-02T03:04:05Z'),
		});
		expect(rows[1].children).toHaveLength(2);
	});

	it('reads the deletion on a deleted row', () => {
		expect(rows[2].props.deletion).toEqual({
			id: 8,
			author: 'Bob',
			date: new Date('2024-02-03T04:05:06Z'),
		});
		expect(rows[2].children).toHaveLength(2);
	});
});

describe('Vertical merge across a tracked row', () => {
	//    +---+---+
	//    |A  |B  |
	//    |   +---+
	//    |   |C  |  <- tracked insertion
	//    |   +---+
	//    |   |D  |
	//    +---+---+
	const table = Table.fromNode(
		create(`
			<w:tbl xmlns:w="${NamespaceUri.w}">
				<w:tblGrid>
					<w:gridCol w:w="1000"/>
					<w:gridCol w:w="1000"/>
				</w:tblGrid>
				<w:tr>
					<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
					<w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
				</w:tr>
				<w:tr>
					<w:trPr><w:ins w:id="1" w:author="Alice"/></w:trPr>
					<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
					<w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
				</w:tr>
				<w:tr>
					<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
					<w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
				</w:tr>
			</w:tbl>
		`),
		emptyContext
	);
	const rows = table.children as Row[];

	it('keeps the tracked row', () => {
		expect(rows).toHaveLength(3);
		expect(rows[1].props.insertion?.author).toBe('Alice');
	});

	it('counts the tracked row in the rowspan of the merged cell', () => {
		expect(rows[0].children).toHaveLength(2);
		expect(rows[0].children[0].props.rowSpan).toBe(3);
	});

	it('leaves the merged-away cell out of the tracked row', () => {
		expect(rows[1].children).toHaveLength(1);
	});
});
