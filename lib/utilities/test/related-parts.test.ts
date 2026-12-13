import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../classes/src/Archive.ts';
import type { ComponentContext } from '../../classes/src/Component.ts';
import type { FileMime, RelationshipType } from '../../enums.ts';
import { ContentTypesXml } from '../../files/src/ContentTypesXml.ts';
import { RelationshipsXml } from '../../files/src/RelationshipsXml.ts';
import { readRelatedPart } from '../src/related-parts.ts';

const OLE_OBJECT =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject' as RelationshipType;

function createContext(withContentTypes = true): ComponentContext {
	const contentTypes = new ContentTypesXml('[Content_Types].xml');
	contentTypes.addOverride(
		'word/embeddings/oleObject1.bin',
		'application/vnd.openxmlformats-officedocument.oleObject' as FileMime
	);
	return {
		archive: new Archive(),
		relationships: new RelationshipsXml('word/_rels/document.xml.rels', [
			{
				id: 'rId1',
				type: OLE_OBJECT,
				target: 'word/embeddings/oleObject1.bin',
				isExternal: false,
				isBinary: true,
			},
			{
				id: 'rId2',
				type: OLE_OBJECT,
				target: 'file:///C:/linked.xlsx',
				isExternal: true,
				isBinary: false,
			},
		]),
		contentTypes: withContentTypes ? contentTypes : undefined,
	};
}

describe('readRelatedPart', () => {
	it('reads the relationship and the declared content type of an embedded part', () => {
		expect(readRelatedPart('rId1', createContext())).toEqual({
			relationshipId: 'rId1',
			relationshipType: OLE_OBJECT,
			location: 'word/embeddings/oleObject1.bin',
			contentType:
				'application/vnd.openxmlformats-officedocument.oleObject',
			isExternal: false,
		});
	});

	it('has no content type for a part outside the package or without content types', () => {
		const external = readRelatedPart('rId2', createContext());
		expect(external?.isExternal).toBe(true);
		expect(external?.contentType).toBe(null);
		expect(readRelatedPart('rId1', createContext(false))?.contentType).toBe(
			null
		);
	});

	it('is null for a relationship that the context does not have', () => {
		expect(readRelatedPart('rIdNope', createContext())).toBe(null);
		expect(
			readRelatedPart('rId1', {
				archive: new Archive(),
				relationships: null,
			})
		).toBe(null);
	});
});
