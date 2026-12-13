import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import {
	type FieldNames,
	FieldDefinition,
	FieldRangeEnd,
	FieldRangeStart,
} from '../../../../mod.ts';
import { create, serialize } from '../../../utilities/src/dom.ts';
import { NamespaceUri, QNS } from '../../../utilities/src/namespaces.ts';
import {
	evaluateXPathToBoolean,
	evaluateXPathToString,
} from '../../../utilities/src/xquery.ts';

describe('FieldDefinition', () => {
	const newFieldDefNode = create(
		`<w:instrText xmlns:w="${NamespaceUri.w}">HYPERLINK http://www.github.com \\*</w:instrText>`
	);

	describe('FieldDefinition from node', () => {
		const newFieldDef = FieldDefinition.fromNode(newFieldDefNode);
		expect(newFieldDef.props.name).toBe('HYPERLINK');
	});

	describe('FieldDefinition to node', () => {
		const newFieldDef = new FieldDefinition({
			name: 'HYPERLINK' as FieldNames,
			value: 'http://wwww.google.com?',
		}).toNode();

		expect(serialize(newFieldDef)).toBe(
			'HYPERLINK http://wwww.google.com? \\*'
		);
	});
});

describe('FieldRangeStart', () => {
	const newFieldRangeNode = create(
		`<w:fldChar xmlns:w="${NamespaceUri.w}" w:fldCharType="begin" w:dirty="true" w:fldLock="true"/>`
	);

	describe('FieldRangeStart from node', () => {
		const newFieldRange = FieldRangeStart.fromNode(newFieldRangeNode);
		expect(newFieldRange.props.isDirty).toBe(true);
		expect(newFieldRange.props.isLocked).toBe(true);
	});

	describe('FieldRangeStart from object', () => {
		const newFieldRange = new FieldRangeStart({
			isDirty: false,
			isLocked: false,
		}).toNode([]);
		const fieldRangeType = evaluateXPathToString(
			`./@${QNS.w}fldCharType`,
			newFieldRange
		);
		expect(fieldRangeType).toBe('begin');
	});
});

describe('FieldRangeStart form checkbox', () => {
	const parse = (checkBox: string) =>
		FieldRangeStart.fromNode(
			create(
				`<w:fldChar xmlns:w="${NamespaceUri.w}" w:fldCharType="begin">
					<w:ffData>
						<w:checkBox>${checkBox}</w:checkBox>
					</w:ffData>
				</w:fldChar>`
			)
		);

	it('parses the default and checked state', () => {
		const { checkBox } = parse(
			'<w:sizeAuto/><w:default w:val="1"/><w:checked w:val="0"/>'
		).props;
		expect(checkBox).toEqual({ default: true, checked: false });
	});

	it('treats w:checked without w:val as checked', () => {
		const { checkBox } = parse('<w:default w:val="0"/><w:checked/>').props;
		expect(checkBox).toEqual({ default: false, checked: true });
	});

	it('leaves checked empty when there is no w:checked', () => {
		const { checkBox } = parse('<w:default w:val="1"/>').props;
		expect(checkBox).toEqual({ default: true, checked: null });
	});

	it('parses no checkbox when there is no w:ffData', () => {
		const { checkBox } = FieldRangeStart.fromNode(
			create(
				`<w:fldChar xmlns:w="${NamespaceUri.w}" w:fldCharType="begin"/>`
			)
		).props;
		expect(checkBox).toBe(null);
	});

	it('serializes the checkbox state', () => {
		const node = new FieldRangeStart({
			checkBox: { default: false, checked: true },
		}).toNode([]);
		const { checkBox } = FieldRangeStart.fromNode(node).props;
		expect(checkBox).toEqual({ default: false, checked: true });
	});

	it('does not serialize w:checked when checked is empty', () => {
		const node = new FieldRangeStart({
			checkBox: { default: true, checked: null },
		}).toNode([]);
		expect(
			evaluateXPathToBoolean(`exists(descendant::${QNS.w}checked)`, node)
		).toBe(false);
		expect(FieldRangeStart.fromNode(node).props.checkBox).toEqual({
			default: true,
			checked: null,
		});
	});

	it('does not serialize w:ffData without a checkbox', () => {
		const node = new FieldRangeStart({}).toNode([]);
		expect(evaluateXPathToBoolean(`exists(./${QNS.w}ffData)`, node)).toBe(
			false
		);
	});
});

describe('FieldRangeEnd', () => {
	describe('FieldRangeEnd from node', () => {
		const newFieldRange = FieldRangeEnd.fromNode();
		expect(newFieldRange).toEqual(new FieldRangeEnd({}));
	});

	describe('FieldRangeEnd from object', () => {
		const newFieldRange = new FieldRangeEnd({}).toNode([]);
		const fieldRangeType = evaluateXPathToString(
			`./@${QNS.w}fldCharType`,
			newFieldRange
		);
		expect(fieldRangeType).toBe('end');
	});
});
