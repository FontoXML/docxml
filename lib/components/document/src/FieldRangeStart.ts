import {
	type ComponentAncestor,
	Component,
} from '../../../classes/src/Component.ts';
import { registerComponent } from '../../../utilities/src/components.ts';
import { create } from '../../../utilities/src/dom.ts';
import { QNS } from '../../../utilities/src/namespaces.ts';
import {
	evaluateXPathToBoolean,
	evaluateXPathToMap,
} from '../../../utilities/src/xquery.ts';

/**
 * A type describing the components accepted as children of {@link FieldRangeStart}.
 */
export type FieldRangeStartChild = never;

/**
 * A type describing the props accepted by {@link FieldRangeStart}.
 */
export type FieldRangeStartProps = {
	isDirty?: boolean;
	isLocked?: boolean;
	/**
	 * The state of a form checkbox field, stored in `w:ffData/w:checkBox`. `default` is the state
	 * the checkbox resets to. `checked` is its current state, or `null` when it is not set, in
	 * which case the checkbox is in its default state.
	 */
	checkBox?: null | {
		default: boolean;
		checked: null | boolean;
	};
};

/**
 * The start of a range associated with a complex field.
 */
export class FieldRangeStart extends Component<
	FieldRangeStartProps,
	FieldRangeStartChild
> {
	public static override readonly children: string[] = [];

	public static override readonly mixed: boolean = false;

	/**
	 * Creates an XML DOM node for this component instance.
	 */
	// eslint-disable-next-line @typescript-eslint/no-unused-vars
	public override toNode(_ancestry: ComponentAncestor[]): Node {
		return create(
			`
				element ${QNS.w}fldChar {
					attribute ${QNS.w}fldCharType { "begin" },
					if ($isDirty) then attribute ${QNS.w}dirty { "1" } else (),
					if ($isLocked) then attribute ${QNS.w}fldLock { "1" } else (),
					if (exists($checkBox)) then element ${QNS.w}ffData {
						element ${QNS.w}checkBox {
							(: The schema requires a size choice in w:checkBox :)
							element ${QNS.w}sizeAuto {},
							element ${QNS.w}default {
								attribute ${QNS.w}val { if ($checkBox('default')) then "1" else "0" }
							},
							if (exists($checkBox('checked'))) then element ${QNS.w}checked {
								attribute ${QNS.w}val { if ($checkBox('checked')) then "1" else "0" }
							} else ()
						}
					} else ()
				}
			`,
			{
				isDirty: !!this.props.isDirty,
				isLocked: !!this.props.isLocked,
				checkBox: this.props.checkBox || null,
			}
		);
	}

	/**
	 * Asserts whether or not a given XML node correlates with this component.
	 */
	static override matchesNode(node: Node): boolean {
		return evaluateXPathToBoolean(
			'self::w:fldChar and @w:fldCharType = "begin"',
			node
		);
	}

	/**
	 * Instantiate this component from the XML in an existing DOCX file.
	 */
	static override fromNode(node: Node): FieldRangeStart {
		return new FieldRangeStart(
			evaluateXPathToMap<FieldRangeStartProps>(
				`
					map {
						"isDirty": docxml:st-on-off(@${QNS.w}dirty),
						"isLocked": docxml:st-on-off(@${QNS.w}fldLock),
						"checkBox": ./${QNS.w}ffData/${QNS.w}checkBox/map {
							"default": docxml:ct-on-off(./${QNS.w}default),
							"checked": if (exists(./${QNS.w}checked)) then docxml:ct-on-off(./${QNS.w}checked) else ()
						}
					}
				`,
				node
			)
		);
	}
}

registerComponent(FieldRangeStart);
