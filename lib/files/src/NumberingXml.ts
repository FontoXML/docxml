import type { Archive } from '../../classes/src/Archive.ts';
import { NumberMap } from '../../classes/src/NumberMap.ts';
import { XmlFile } from '../../classes/src/XmlFile.ts';
import { FileMime } from '../../enums.ts';
import {
	type ParagraphProperties,
	paragraphPropertiesFromNode,
	paragraphPropertiesToNode,
} from '../../properties/src/paragraph-properties.ts';
import {
	type TextProperties,
	textPropertiesFromNode,
	textPropertiesToNode,
} from '../../properties/src/text-properties.ts';
import { create } from '../../utilities/src/dom.ts';
import {
	ALL_NAMESPACE_DECLARATIONS,
	QNS,
} from '../../utilities/src/namespaces.ts';
import { evaluateXPathToMap } from '../../utilities/src/xquery.ts';

type AbstractNumbering = {
	id: number;
	type: 'hybridMultilevel' | 'singleLevel' | 'multilevel' | null;
	levels: Array<{
		start: number | null;
		format:
			| 'bullet'
			// the cardinal text of the run language. (In English, One, Two, Three, etc.):
			| 'cardinalText'
			// Set of symbols from the Chicago Manual of Style. (e.g., *, †, ‡, §):
			| 'chicago'
			// decimal numbering (1, 2, 3, 4, etc.):
			| 'decimal'
			// decimal number enclosed in a circle:
			| 'decimalEnclosedCircle'
			// decimal number followed by a period:
			| 'decimalEnclosedFullstop'
			// decimal number enclosed in parentheses:
			| 'decimalEnclosedParen'
			// decimal number but with a zero added to numbers 1 through 9:
			| 'decimalZero'
			// based on the run language (e.g., a, b, c, etc.). Letters repeat for values greater than the size of the alphabet:
			| 'lowerLetter'
			// lowercase Roman numerals (i, ii, iii, iv, etc.):
			| 'lowerRoman'
			// ordinal text of the run laguage. (In English, First, Second, Third, etc.):
			| 'ordinalText'
			// based on the run language (e.g., A, B, C, etc.). Letters repeat for values greater than the size of the alphabet:
			| 'upperLetter'
			// uppercase Roman numerals (I, II, III, IV, etc.):
			| 'upperRoman'
			| 'none'
			| null;
		/**
		 * The identifier of the paragraph style linked to this level. A paragraph in that style takes
		 * its numbering level from this level.
		 */
		style?: string | null;
		/**
		 * What follows the number before the paragraph text. Word uses a tab when this is absent.
		 */
		suffix?: 'tab' | 'space' | 'nothing' | null;
		affix: string | null;
		alignment: 'left' | 'right' | 'center' | 'both' | null;
		paragraph?: ParagraphProperties | null;
		text?: TextProperties | null;
	}>;
};

type NumberingLevel = AbstractNumbering['levels'][number];

type AbstractNumberingWithOptionalId = Omit<AbstractNumbering, 'id'> & {
	id?: number;
};

/**
 * Correlates with <w:lvlOverride>: a per-level change that a concrete numbering applies over its
 * abstract numbering.
 */
type LevelOverride = {
	/**
	 * The zero-based level this override applies to.
	 */
	level: number;
	/**
	 * Correlates with <w:startOverride>. When present, it wins over every other start value.
	 */
	start?: number | null;
	/**
	 * Correlates with the <w:lvl> inside the override. When present, it replaces the whole level
	 * of the abstract numbering.
	 */
	definition?: NumberingLevel | null;
};

type ConcreteNumbering = {
	id: number;
	abstract: number;
	overrides?: LevelOverride[];
};

type LevelFromNode = Omit<NumberingLevel, 'paragraph' | 'text'> & {
	pPr: Element | null;
	rPr: Element | null;
};

async function levelToVariable({ paragraph, text, ...level }: NumberingLevel) {
	return {
		...level,
		pPr: paragraph ? await paragraphPropertiesToNode(paragraph) : null,
		rPr: text ? await textPropertiesToNode(text) : null,
	};
}

function levelFromVariable({ pPr, rPr, ...level }: LevelFromNode) {
	return {
		...level,
		paragraph: paragraphPropertiesFromNode(pPr),
		text: textPropertiesFromNode(rPr),
	};
}

export class NumberingXml extends XmlFile {
	public static override contentType = FileMime.numbering;

	/**
	 * The abstract numbering rules.
	 *
	 * Each item correlates with <w:abstractNum>
	 */
	private readonly abstracts = new NumberMap<AbstractNumbering>(0);

	/**
	 * Concrete numbering rules, the ones that are directly associated with zero or more paragraphs.
	 *
	 * Each item correlates with <w:num>
	 */
	private readonly implementations = new NumberMap<ConcreteNumbering>(1);

	public override isEmpty(): boolean {
		return !this.abstracts.size;
	}

	/**
	 * Register a new abstract numberign style and return the identifier.
	 *
	 * Not meant for public use.
	 */
	public addAbstract(style: AbstractNumberingWithOptionalId): number {
		const id = style.id || this.abstracts.getNextAvailableKey();
		if (this.abstracts.has(id)) {
			throw new Error(`There already is an abstract numbering "${id}"`);
		}
		this.abstracts.add({ ...style, id });
		return id;
	}

	/**
	 * Register a concrete implementation of an abstract numbering style and return the concrete
	 * identifier.
	 */
	public addImplementation(
		abstract: number,
		overrides: LevelOverride[] = []
	): number {
		if (!this.abstracts.has(abstract)) {
			throw new Error(`No abstract numbering at ID "${abstract}"`);
		}
		const id = this.implementations.getNextAvailableKey();
		this.implementations.add({ id, abstract, overrides });
		return id;
	}

	/**
	 * Register a concrete implementation of an abstract numbering style and return the concrete
	 * identifier. Create the abstract numbering style if the passed argument is an object rather
	 * than a reference to an existing abstract.
	 *
	 * Not meant for public use.
	 */
	public add(abstract: number | AbstractNumberingWithOptionalId): number {
		if (typeof abstract === 'object') {
			abstract = this.addAbstract(abstract);
		}
		return this.addImplementation(abstract);
	}

	protected override async toNode(): Promise<Document> {
		return create(
			`<w:numbering ${ALL_NAMESPACE_DECLARATIONS}>
				{
					let $level := function($lvl, $index) {
						element ${QNS.w}lvl {
							attribute ${QNS.w}ilvl { $index },
							if (exists($lvl('start'))) then element ${QNS.w}start {
								attribute ${QNS.w}val { $lvl('start') }
							} else (),
							if (exists($lvl('format'))) then element ${QNS.w}numFmt {
								attribute ${QNS.w}val { $lvl('format') }
							} else (),
							if (exists($lvl('style'))) then element ${QNS.w}pStyle {
								attribute ${QNS.w}val { $lvl('style') }
							} else (),
							if (exists($lvl('suffix'))) then element ${QNS.w}suff {
								attribute ${QNS.w}val { $lvl('suffix') }
							} else (),
							if (exists($lvl('affix'))) then element ${QNS.w}lvlText {
								attribute ${QNS.w}val { $lvl('affix') }
							} else (),
							if (exists($lvl('alignment'))) then element ${QNS.w}lvlJc {
								attribute ${QNS.w}val { $lvl('alignment') }
							} else (),
							$lvl('pPr'),
							$lvl('rPr')
						}
					}
					return (
						for $abstract in array:flatten($abstracts)
							return element ${QNS.w}abstractNum {
								attribute ${QNS.w}abstractNumId { $abstract('id') },
								if ($abstract('type')) then element ${QNS.w}multiLevelType {
									attribute ${QNS.w}val { $abstract('type') }
								} else (),
								for $index in (0 to count(array:flatten($abstract('levels'))) - 1)
									return $level($abstract('levels')($index + 1), $index)
							},
						for $concrete in array:flatten($implementations)
							return element ${QNS.w}num {
								attribute ${QNS.w}numId { $concrete('id') },
								element ${QNS.w}abstractNumId {
									attribute ${QNS.w}val { $concrete('abstract') }
								},
								for $override in array:flatten($concrete('overrides'))
									return element ${QNS.w}lvlOverride {
										attribute ${QNS.w}ilvl { $override('level') },
										if (exists($override('start'))) then element ${QNS.w}startOverride {
											attribute ${QNS.w}val { $override('start') }
										} else (),
										if (exists($override('definition'))) then $level($override('definition'), $override('level')) else ()
									}
							}
						)
				}
			</w:numbering>`,
			{
				abstracts: await Promise.all(
					this.abstracts.array().map(async (abstract) => ({
						...abstract,
						levels: await Promise.all(
							abstract.levels.map(levelToVariable)
						),
					}))
				),
				implementations: await Promise.all(
					this.implementations.array().map(async (concrete) => ({
						...concrete,
						overrides: await Promise.all(
							(concrete.overrides ?? []).map(
								async ({ definition, ...override }) => ({
									...override,
									definition: definition
										? await levelToVariable(definition)
										: null,
								})
							)
						),
					}))
				),
			},
			true
		);
	}

	public static fromNode(dom: Document, location: string): NumberingXml {
		const instance = new NumberingXml(location);
		const { implementations, abstracts } = evaluateXPathToMap<{
			implementations: (Omit<ConcreteNumbering, 'overrides'> & {
				overrides: (Omit<LevelOverride, 'definition'> & {
					definition: LevelFromNode | null;
				})[];
			})[];
			abstracts: (Omit<AbstractNumbering, 'levels'> & {
				levels: LevelFromNode[];
			})[];
		}>(
			`let $level := function($lvl) {
				map {
					"start": $lvl/${QNS.w}start/@${QNS.w}val/number(),
					"format": $lvl/${QNS.w}numFmt/@${QNS.w}val/string(),
					"style": $lvl/${QNS.w}pStyle/@${QNS.w}val/string(),
					"suffix": $lvl/${QNS.w}suff/@${QNS.w}val/string(),
					"affix": $lvl/${QNS.w}lvlText/@${QNS.w}val/string(),
					"alignment": $lvl/${QNS.w}lvlJc/@${QNS.w}val/string(),
					"pPr": $lvl/${QNS.w}pPr,
					"rPr": $lvl/${QNS.w}rPr
				}
			}
			return map {
				"abstracts": array { /*/${QNS.w}abstractNum/map {
					"id": ./@${QNS.w}abstractNumId/number(),
					"type": ./${QNS.w}multiLevelType/@${QNS.w}val/string(),
					"levels": array {./${QNS.w}lvl/$level(.)}
				}},
				"implementations": array { /*/${QNS.w}num/map {
					"id": ./@${QNS.w}numId/number(),
					"abstract": ./${QNS.w}abstractNumId/@${QNS.w}val/number(),
					"overrides": array {./${QNS.w}lvlOverride/map {
						"level": ./@${QNS.w}ilvl/number(),
						"start": ./${QNS.w}startOverride/@${QNS.w}val/number(),
						"definition": ./${QNS.w}lvl/$level(.)
					}}
				}}
			}`,
			dom
		);
		abstracts.forEach((abstract) =>
			instance.addAbstract({
				...abstract,
				levels: abstract.levels.map(levelFromVariable),
			})
		);
		implementations.forEach((concrete) =>
			instance.implementations.set(concrete.id, {
				...concrete,
				overrides: concrete.overrides.map(
					({ definition, ...override }) => ({
						...override,
						definition: definition
							? levelFromVariable(definition)
							: null,
					})
				),
			})
		);

		return instance;
	}

	public static override async fromArchive(
		archive: Archive,
		location: string
	): Promise<NumberingXml> {
		return this.fromNode(await archive.readXml(location), location);
	}

	public getImplementations(): ConcreteNumbering[] {
		return this.implementations.array();
	}
	public getAbstracts(): AbstractNumbering[] {
		return this.abstracts.array();
	}

	/**
	 * The level as a paragraph with this concrete numbering and level gets it: the abstract level,
	 * or the level of an override when there is one, with the start of a start override applied on
	 * top. Returns null when the numbering or the level does not exist.
	 */
	public getEffectiveLevel(
		numId: number,
		level: number
	): NumberingLevel | null {
		const concrete = this.implementations.get(numId);
		if (!concrete) {
			return null;
		}
		const override = concrete.overrides?.find(
			(candidate) => candidate.level === level
		);
		const base =
			override?.definition ??
			this.abstracts.get(concrete.abstract)?.levels[level];
		if (!base) {
			return null;
		}
		return override?.start != null
			? { ...base, start: override.start }
			: base;
	}
}
