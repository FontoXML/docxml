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

	describe('level overrides', () => {
		const W =
			'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
		const xml = `<w:numbering ${W}>
			<w:abstractNum w:abstractNumId="0">
				<w:multiLevelType w:val="multilevel"/>
				<w:lvl w:ilvl="0">
					<w:start w:val="1"/>
					<w:numFmt w:val="decimal"/>
					<w:lvlText w:val="%1."/>
					<w:lvlJc w:val="left"/>
				</w:lvl>
				<w:lvl w:ilvl="1">
					<w:start w:val="1"/>
					<w:numFmt w:val="lowerLetter"/>
					<w:lvlText w:val="%2)"/>
					<w:lvlJc w:val="left"/>
				</w:lvl>
			</w:abstractNum>
			<w:num w:numId="1">
				<w:abstractNumId w:val="0"/>
			</w:num>
			<w:num w:numId="2">
				<w:abstractNumId w:val="0"/>
				<w:lvlOverride w:ilvl="0">
					<w:startOverride w:val="5"/>
				</w:lvlOverride>
				<w:lvlOverride w:ilvl="1">
					<w:lvl w:ilvl="1">
						<w:start w:val="3"/>
						<w:numFmt w:val="upperRoman"/>
						<w:lvlText w:val="(%2)"/>
						<w:lvlJc w:val="right"/>
					</w:lvl>
				</w:lvlOverride>
			</w:num>
			<w:num w:numId="3">
				<w:abstractNumId w:val="0"/>
				<w:lvlOverride w:ilvl="1">
					<w:startOverride w:val="9"/>
					<w:lvl w:ilvl="1">
						<w:start w:val="3"/>
						<w:numFmt w:val="upperRoman"/>
						<w:lvlText w:val="(%2)"/>
						<w:lvlJc w:val="right"/>
					</w:lvl>
				</w:lvlOverride>
			</w:num>
		</w:numbering>`.replace(/\t|\n/g, '');
		const parsed = NumberingXml.fromNode(parse(xml), '');

		it('parses start overrides and replacement levels', () => {
			expect(
				parsed.getImplementations().map(({ id, overrides }) => ({
					id,
					overrides: (overrides ?? []).map(
						({ level, start, definition }) => ({
							level,
							start,
							format: definition?.format ?? null,
						})
					),
				}))
			).toEqual([
				{ id: 1, overrides: [] },
				{
					id: 2,
					overrides: [
						{ level: 0, start: 5, format: null },
						{ level: 1, start: null, format: 'upperRoman' },
					],
				},
				{
					id: 3,
					overrides: [{ level: 1, start: 9, format: 'upperRoman' }],
				},
			]);
		});

		it('round-trips the overrides', async () => {
			expect(serialize(await parsed.$$$toNode())).toBe(
				serialize(
					await NumberingXml.fromNode(
						parse(serialize(await parsed.$$$toNode())),
						''
					).$$$toNode()
				)
			);
			expect(serialize(await parsed.$$$toNode())).toContain(
				'<w:num w:numId="3"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="1"><w:startOverride w:val="9"/><w:lvl w:ilvl="1"><w:start w:val="3"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="(%2)"/><w:lvlJc w:val="right"/></w:lvl></w:lvlOverride></w:num>'
			);
		});

		it('writes overrides registered through addImplementation', async () => {
			const created = NumberingXml.fromNode(
				parse(`<w:numbering ${W}/>`),
				''
			);
			const abstract = created.addAbstract({
				type: 'multilevel',
				levels: [
					{
						start: 1,
						format: 'decimal',
						affix: '%1.',
						alignment: 'left',
					},
				],
			});
			created.addImplementation(abstract, [{ level: 0, start: 4 }]);
			expect(serialize(await created.$$$toNode())).toContain(
				'<w:num w:numId="1"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride></w:num>'
			);
		});

		it('lets a start override win over the abstract start', () => {
			expect(parsed.getEffectiveLevel(2, 0)).toMatchObject({
				start: 5,
				format: 'decimal',
				affix: '%1.',
			});
		});

		it('lets an override level replace the abstract level', () => {
			expect(parsed.getEffectiveLevel(2, 1)).toMatchObject({
				start: 3,
				format: 'upperRoman',
				affix: '(%2)',
				alignment: 'right',
			});
		});

		it('lets a start override win over the start of an override level', () => {
			expect(parsed.getEffectiveLevel(3, 1)).toMatchObject({
				start: 9,
				format: 'upperRoman',
			});
		});

		it('falls back to the abstract level without an override', () => {
			expect(parsed.getEffectiveLevel(1, 1)).toMatchObject({
				start: 1,
				format: 'lowerLetter',
				affix: '%2)',
			});
			expect(parsed.getEffectiveLevel(2, 1)?.format).toBe('upperRoman');
			expect(parsed.getEffectiveLevel(1, 7)).toBeNull();
			expect(parsed.getEffectiveLevel(99, 0)).toBeNull();
		});
	});
});
