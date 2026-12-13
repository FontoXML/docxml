import {
	Component,
	type ComponentAncestor,
} from '../../../classes/src/Component.ts';
import { registerComponent } from '../../../utilities/src/components.ts';

/**
 * A type describing the components accepted as children of {@link Equation}.
 */
export type EquationChild = never;

/**
 * A type describing the props accepted by {@link Equation}.
 */
export type EquationProps = {
	/**
	 * The Office Math Markup Language (OMML) element of the equation, either an `m:oMath` or an
	 * `m:oMathPara`. It is kept as-is, including `w:rPr` revision marks (`w:ins`/`w:del`) on its `m:r`
	 * runs, so that a consumer can convert or render it.
	 */
	node: Node;

	/**
	 * Whether the equation is a display equation, on a line of its own (`m:oMathPara`), rather than
	 * an inline one (`m:oMath`). Must agree with the element in {@link EquationProps.node}.
	 */
	display: boolean;
};

/**
 * A component that represents an equation in Office Math Markup Language: either an inline
 * `m:oMath` in a paragraph, or a display `m:oMathPara`.
 *
 * Docxml does not interpret the math. The OMML element is available as `props.node`.
 */
export class Equation extends Component<EquationProps, EquationChild> {
	public static override readonly children: string[] = [];

	public static override readonly mixed: boolean = false;

	/**
	 * Creates an XML DOM node for this component instance: a copy of the OMML element.
	 */
	// eslint-disable-next-line @typescript-eslint/no-unused-vars
	public override toNode(_ancestry: ComponentAncestor[]): Node {
		return this.props.node.cloneNode(true);
	}

	/**
	 * Asserts whether or not a given XML node correlates with this component.
	 */
	static override matchesNode(node: Node): boolean {
		return node.nodeName === 'm:oMath' || node.nodeName === 'm:oMathPara';
	}

	/**
	 * Instantiate this component from the XML in an existing DOCX file.
	 */
	static override fromNode(node: Node): Equation {
		return new Equation({
			node,
			display: node.nodeName === 'm:oMathPara',
		});
	}
}

registerComponent(Equation);
