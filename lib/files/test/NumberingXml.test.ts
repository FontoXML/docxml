import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { parse, serialize } from '../../utilities/src/dom.ts';
import { NumberingXml } from '../src/NumberingXml.ts';

describe('Numbering', () => {
	const numbering = NumberingXml.fromNode(
		parse(`
			<numbering xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main" />
		`),
		''
	);

	it('serializes correctly as an empty file', async () => {
		expect(serialize(await numbering.$$$toNode())).toBe(
			`<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`
		);
	});

	it('serializes correctly with an abstract numbering', async () => {
		numbering.addAbstract({
			id: 0,
			type: 'hybridMultilevel',
			levels: [
				{
					alignment: 'left',
					format: 'decimal',
					start: 3,
					affix: '%1.',
				},
			],
		});
		expect(serialize(await numbering.$$$toNode())).toBe(
			`<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:abstractNum w:abstractNumId="0">
					<w:multiLevelType w:val="hybridMultilevel"/>
					<w:lvl w:ilvl="0">
						<w:start w:val="3"/>
						<w:numFmt w:val="decimal"/>
						<w:lvlText w:val="%1."/>
						<w:lvlJc w:val="left"/>
					</w:lvl>
				</w:abstractNum>
			</w:numbering>`.replace(/\t|\n/g, '')
		);
	});

	it('serializes correctly with an concrete numbering', async () => {
		numbering.add(0);
		expect(serialize(await numbering.$$$toNode())).toBe(
			`<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:abstractNum w:abstractNumId="0">
					<w:multiLevelType w:val="hybridMultilevel"/>
					<w:lvl w:ilvl="0">
						<w:start w:val="3"/>
						<w:numFmt w:val="decimal"/>
						<w:lvlText w:val="%1."/>
						<w:lvlJc w:val="left"/>
					</w:lvl>
				</w:abstractNum>
				<w:num w:numId="1">
					<w:abstractNumId w:val="0"/>
				</w:num>
			</w:numbering>`.replace(/\t|\n/g, '')
		);
	});

	it('can parse', async () => {
		const xml1 = serialize(await numbering.$$$toNode());
		const num = NumberingXml.fromNode(parse(xml1), '');
		const xml2 = serialize(await num.$$$toNode());
		expect(xml1).toBe(xml2);
	});

	describe('level suffix', () => {
		const NUMBERING =
			`<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
			<w:abstractNum w:abstractNumId="0">
				<w:multiLevelType w:val="multilevel"/>
				<w:lvl w:ilvl="0">
					<w:start w:val="1"/>
					<w:numFmt w:val="decimal"/>
					<w:suff w:val="space"/>
					<w:lvlText w:val="%1."/>
					<w:lvlJc w:val="left"/>
				</w:lvl>
				<w:lvl w:ilvl="1">
					<w:start w:val="1"/>
					<w:numFmt w:val="decimal"/>
					<w:suff w:val="nothing"/>
					<w:lvlText w:val="%1.%2"/>
					<w:lvlJc w:val="left"/>
				</w:lvl>
				<w:lvl w:ilvl="2">
					<w:start w:val="1"/>
					<w:numFmt w:val="decimal"/>
					<w:suff w:val="tab"/>
					<w:lvlText w:val="%1.%2.%3"/>
					<w:lvlJc w:val="left"/>
				</w:lvl>
				<w:lvl w:ilvl="3">
					<w:start w:val="1"/>
					<w:numFmt w:val="decimal"/>
					<w:lvlText w:val="%1.%2.%3.%4"/>
					<w:lvlJc w:val="left"/>
				</w:lvl>
			</w:abstractNum>
			<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
		</w:numbering>`.replace(/\t|\n/g, '');

		it('reads the suffix of each level, and null when absent', () => {
			const [abstract] = NumberingXml.fromNode(
				parse(NUMBERING),
				''
			).getAbstracts();
			expect(abstract.levels.map((level) => level.suffix)).toEqual([
				'space',
				'nothing',
				'tab',
				null,
			]);
		});

		it('writes the suffix back so the numbering round-trips', async () => {
			const numbering = NumberingXml.fromNode(parse(NUMBERING), '');
			expect(serialize(await numbering.$$$toNode())).toBe(NUMBERING);
		});
	});

	describe('level style', () => {
		const NUMBERING =
			`<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
			<w:abstractNum w:abstractNumId="0">
				<w:multiLevelType w:val="multilevel"/>
				<w:lvl w:ilvl="0">
					<w:start w:val="1"/>
					<w:numFmt w:val="decimal"/>
					<w:pStyle w:val="Heading1"/>
					<w:lvlText w:val="%1"/>
					<w:lvlJc w:val="left"/>
				</w:lvl>
				<w:lvl w:ilvl="1">
					<w:start w:val="1"/>
					<w:numFmt w:val="decimal"/>
					<w:pStyle w:val="Heading2"/>
					<w:lvlText w:val="%1.%2"/>
					<w:lvlJc w:val="left"/>
				</w:lvl>
				<w:lvl w:ilvl="2">
					<w:start w:val="1"/>
					<w:numFmt w:val="decimal"/>
					<w:lvlText w:val="%1.%2.%3"/>
					<w:lvlJc w:val="left"/>
				</w:lvl>
			</w:abstractNum>
			<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
		</w:numbering>`.replace(/\t|\n/g, '');

		it('reads the linked paragraph style of each level, and null when absent', () => {
			const [abstract] = NumberingXml.fromNode(
				parse(NUMBERING),
				''
			).getAbstracts();
			expect(abstract.levels.map((level) => level.style)).toEqual([
				'Heading1',
				'Heading2',
				null,
			]);
		});

		it('writes the linked paragraph style back so the numbering round-trips', async () => {
			const numbering = NumberingXml.fromNode(parse(NUMBERING), '');
			expect(serialize(await numbering.$$$toNode())).toBe(NUMBERING);
		});
	});
});
