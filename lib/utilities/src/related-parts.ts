import type { ComponentContext } from '../../classes/src/Component.ts';

/**
 * A package part that a component points at by relationship ID.
 */
export type RelatedPart = {
	/**
	 * The ID of the relationship from the document to the part.
	 */
	relationshipId: string;
	/**
	 * The type (URI) of that relationship.
	 */
	relationshipType: string;
	/**
	 * Where the part is in the package, from its root (`word/charts/chart1.xml`), or for a
	 * relationship that points outside the package its target, usually a URL.
	 */
	location: string;
	/**
	 * The content type that the package declares for the part, or `null` when it declares none,
	 * the relationship points outside the package, or the component was read outside a package.
	 */
	contentType: string | null;
	/**
	 * Whether the relationship points outside the package: a linked part.
	 */
	isExternal: boolean;
};

/**
 * Looks up the part that a relationship ID points at. The content of the part is not read.
 * Returns `null` when the context has no relationship by that ID.
 */
export function readRelatedPart(
	relationshipId: string,
	{ relationships, contentTypes }: ComponentContext
): RelatedPart | null {
	const relationship = relationships?.meta.find(
		(meta) => meta.id === relationshipId
	);
	if (!relationship) {
		return null;
	}
	return {
		relationshipId,
		relationshipType: relationship.type,
		location: relationship.target,
		contentType: relationship.isExternal
			? null
			: (contentTypes?.getType(relationship.target) ?? null),
		isExternal: relationship.isExternal,
	};
}
