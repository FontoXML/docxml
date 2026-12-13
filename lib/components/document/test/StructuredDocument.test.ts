import { expect } from 'std/expect';
import { describe, it } from 'std/testing/bdd';

import { Archive } from '../../../classes/src/Archive.ts';
import type { ComponentContext } from '../../../classes/src/Component.ts';
import { create, serialize } from '../../../utilities/src/dom.ts';
import { NamespaceUri } from '../../../utilities/src/namespaces.ts';
import { normalizeXml } from '../../../utilities/src/tests.ts';
import { Paragraph } from '../src/Paragraph.ts';
import { Text } from '../src/Text.ts';
import { Hyperlink } from '../src/Hyperlink.ts';
import { Field } from '../src/Field.ts';
import { StructuredDocument } from '../src/StructuredDocument.ts';

const emptyContext: ComponentContext = {
	archive: new Archive(),
	relationships: null,
};

describe('StructuredDocument', () => {
	describe('matchesNode', () => {
		it('matches a w:sdt node', () => {
			const node = create(`<w:sdt xmlns:w="${NamespaceUri.w}" />`);
			expect(StructuredDocument.matchesNode(node)).toBe(true);
		});

		it('does not match another node', () => {
			const node = create(`<w:p xmlns:w="${NamespaceUri.w}" />`);
			expect(StructuredDocument.matchesNode(node)).toBe(false);
		});
	});

	describe('fromNode', () => {
		it('parses props from sdtPr', () => {
			const component = StructuredDocument.fromNode(
				create(`
					<w:sdt xmlns:w="${NamespaceUri.w}" xmlns:w15="${NamespaceUri.w15}">
						<w:sdtPr>
							<w15:appearance w15:val="tags" />
							<w:alias w:val="My control" />
							<w:lock w:val="sdtContentLocked" />
							<w:tag w:val="My tag" />
						</w:sdtPr>
						<w:sdtContent />
					</w:sdt>
				`),
				emptyContext
			);
			expect(component.props.appearance).toBe('tags');
			expect(component.props.alias).toBe('My control');
			expect(component.props.lock).toBe('sdtContentLocked');
			expect(component.props.tag).toBe('My tag');
		});

		it('parses children from sdtContent', () => {
			const component = StructuredDocument.fromNode(
				create(`
					<w:sdt xmlns:w="${NamespaceUri.w}">
						<w:sdtPr />
						<w:sdtContent>
							<w:p />
							<w:p />
						</w:sdtContent>
					</w:sdt>
				`),
				emptyContext
			);
			expect(component.children).toHaveLength(2);
			expect(component.children[0]).toBeInstanceOf(Paragraph);
		});

		it('parses the runs of an inline content control', () => {
			const component = StructuredDocument.fromNode(
				create(`
					<w:sdt xmlns:w="${NamespaceUri.w}">
						<w:sdtPr><w:alias w:val="Control" /></w:sdtPr>
						<w:sdtContent>
							<w:r><w:t>MK_P2_INLINE</w:t></w:r>
						</w:sdtContent>
					</w:sdt>
				`),
				emptyContext
			);
			expect(component.children).toHaveLength(1);
			expect(component.children[0]).toBeInstanceOf(Text);
			expect((component.children[0] as Text).children).toEqual([
				'MK_P2_INLINE',
			]);
		});

		it('parses a hyperlink, a simple field and a nested control inside an inline content control', () => {
			const component = StructuredDocument.fromNode(
				create(`
					<w:sdt xmlns:w="${NamespaceUri.w}">
						<w:sdtPr />
						<w:sdtContent>
							<w:hyperlink w:anchor="target"><w:r><w:t>link</w:t></w:r></w:hyperlink>
							<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>
							<w:sdt><w:sdtPr /><w:sdtContent><w:r><w:t>inner</w:t></w:r></w:sdtContent></w:sdt>
						</w:sdtContent>
					</w:sdt>
				`),
				emptyContext
			);
			expect(
				component.children.map((child) => child.constructor)
			).toEqual([Hyperlink, Field, StructuredDocument]);
		});

		it('keeps an inline content control inside its paragraph', () => {
			const paragraph = Paragraph.fromNode(
				create(`
					<w:p xmlns:w="${NamespaceUri.w}">
						<w:r><w:t xml:space="preserve">MK_P2_HOST </w:t></w:r>
						<w:sdt>
							<w:sdtPr><w:alias w:val="Control" /></w:sdtPr>
							<w:sdtContent><w:r><w:t>MK_P2_INLINE</w:t></w:r></w:sdtContent>
						</w:sdt>
					</w:p>
				`),
				emptyContext
			);
			expect(paragraph.children).toHaveLength(2);
			const control = paragraph.children[1] as StructuredDocument;
			expect(control).toBeInstanceOf(StructuredDocument);
			expect(control.children[0]).toBeInstanceOf(Text);
		});

		it('leaves props null when sdtPr is empty', () => {
			const component = StructuredDocument.fromNode(
				create(`
					<w:sdt xmlns:w="${NamespaceUri.w}">
						<w:sdtPr />
						<w:sdtContent />
					</w:sdt>
				`),
				emptyContext
			);
			expect(component.props.appearance).toBeNull();
			expect(component.props.alias).toBeNull();
			expect(component.props.lock).toBeNull();
			expect(component.props.tag).toBeNull();
		});
	});

	describe('toNode', () => {
		it('serializes props into sdtPr', async () => {
			const component = new StructuredDocument({
				appearance: 'hidden',
				alias: 'Title',
				lock: 'sdtLocked',
				tag: 'My tag',
			});
			const output = serialize(await component.toNode([]));
			expect(normalizeXml(output)).toBe(
				normalizeXml(`
					<sdt xmlns="${NamespaceUri.w}">
						<sdtPr>
							<appearance xmlns="${NamespaceUri.w15}" xmlns:ns1="${NamespaceUri.w15}" ns1:val="hidden"/>
							<alias xmlns:ns2="${NamespaceUri.w}" ns2:val="Title"/>
							<lock xmlns:ns3="${NamespaceUri.w}" ns3:val="sdtLocked"/>
							<tag xmlns:ns4="${NamespaceUri.w}" ns4:val="My tag"/>
						</sdtPr>
						<sdtContent/>
					</sdt>
				`)
			);
		});

		it('wraps children inside sdtContent', async () => {
			const component = new StructuredDocument(
				{},
				new Paragraph({}),
				new Paragraph({})
			);
			const node = (await component.toNode([])) as Element;
			expect(node.localName).toBe('sdt');
			const content = node.getElementsByTagNameNS(
				NamespaceUri.w,
				'sdtContent'
			)[0];
			expect(
				content.getElementsByTagNameNS(NamespaceUri.w, 'p')
			).toHaveLength(2);
		});

		it('omits sdtPr child elements when props are not set', async () => {
			const component = new StructuredDocument({});
			const output = serialize(await component.toNode([]));
			expect(normalizeXml(output)).toBe(
				normalizeXml(`
					<sdt xmlns="${NamespaceUri.w}">
						<sdtPr/>
						<sdtContent/>
					</sdt>
				`)
			);
		});
	});

	describe('round trip', () => {
		it('writes the runs of an inline content control back into sdtContent', async () => {
			const component = StructuredDocument.fromNode(
				create(`
					<w:sdt xmlns:w="${NamespaceUri.w}">
						<w:sdtPr />
						<w:sdtContent><w:r><w:t>MK_P2_INLINE</w:t></w:r></w:sdtContent>
					</w:sdt>
				`),
				emptyContext
			);
			const node = (await component.toNode([])) as Element;
			const texts = node.getElementsByTagNameNS(NamespaceUri.w, 't');
			expect(texts).toHaveLength(1);
			expect(texts[0].textContent).toBe('MK_P2_INLINE');
		});

		it('preserves props through fromNode and toNode', async () => {
			const component = StructuredDocument.fromNode(
				create(`
					<w:sdt xmlns:w="${NamespaceUri.w}" xmlns:w15="${NamespaceUri.w15}">
						<w:sdtPr>
							<w15:appearance w15:val="boundingBox" />
							<w:alias w:val="Roundtrip" />
							<w:lock w:val="unlocked" />
							<w:tag w:val="Roundtrip tag" />
						</w:sdtPr>
						<w:sdtContent>
							<w:p />
						</w:sdtContent>
					</w:sdt>
				`),
				emptyContext
			);
			const output = serialize(await component.toNode([]));
			expect(normalizeXml(output)).toBe(
				normalizeXml(`
					<sdt xmlns="${NamespaceUri.w}">
						<sdtPr>
							<appearance xmlns="${NamespaceUri.w15}" xmlns:ns1="${NamespaceUri.w15}" ns1:val="boundingBox"/>
							<alias xmlns:ns2="${NamespaceUri.w}" ns2:val="Roundtrip"/>
							<lock xmlns:ns3="${NamespaceUri.w}" ns3:val="unlocked"/>
							<tag xmlns:ns4="${NamespaceUri.w}" ns4:val="Roundtrip tag"/>
						</sdtPr>
						<sdtContent>
							<p>
								<pPr/>
							</p>
						</sdtContent>
					</sdt>
				`)
			);
		});
	});
});
