/**
 * Custom XML data parts: XML of the document's own that Word keeps with it, as it is.
 *
 * A custom XML part (customXml/itemN.xml) holds any XML. The part's properties (customXml/itemPropsN.xml) give it an id and
 * name the schemas of its XML; the main document part refers to it. Word keeps the parts it doesn't know when it saves the
 * document, and other tools can read them by their id.
 *
 * Reference: ECMA-376 Part 1, 15.2.4 (Custom XML Data Storage Part) and 22.5 (Custom XML Data Properties);
 * ooxml-schemas/ISO-IEC29500-4_2016/shared-customXmlDataProperties.xsd
 *
 * @module
 */
import { BuilderElement, type XmlComponent } from "@file/xml-components";

/**
 * A custom XML part of the document, for the document's `customXml`.
 *
 * @publicApi
 */
export type ICustomXmlPartOptions = {
    /**
     * The part's XML, as it is written: a whole XML document. Or made when the document is packed, when it names images'
     * parts: `partOf` gives an image's part (word/media/image1.png) by the key it was added under (an `ImageRun`'s is
     * the SHA-1 of its data and its type, `<sha1>.png`), undefined for an image the document doesn't have
     */
    readonly xml: string | ((media: { readonly partOf: (key: string) => string | undefined }) => string);
    /** The part's id, a GUID in braces, such as "{6E3A1B2C-4D5E-4F60-8A7B-9C0D1E2F3A4B}"; a new one when left out */
    readonly itemId?: string;
    /** The namespaces of the schemas its XML follows, if any */
    readonly schemaRefs?: readonly string[];
};

/**
 * The properties of a custom XML part (customXml/itemPropsN.xml): its id, and the schemas of its XML.
 *
 * ## XSD Schema
 * ```xml
 * <xsd:complexType name="CT_DatastoreItem">
 *   <xsd:sequence>
 *     <xsd:element name="schemaRefs" type="CT_DatastoreSchemaRefs" minOccurs="0"/>
 *   </xsd:sequence>
 *   <xsd:attribute name="itemID" type="s:ST_Guid" use="required"/>
 * </xsd:complexType>
 * ```
 *
 * @param itemId - The part's id, a GUID in braces
 * @param schemaRefs - The namespaces of the schemas its XML follows
 */
export const createDatastoreItem = (itemId: string, schemaRefs: readonly string[]): XmlComponent =>
    new BuilderElement<{ readonly itemId: string; readonly namespace: string }>({
        name: "ds:datastoreItem",
        attributes: {
            itemId: { key: "ds:itemID", value: itemId },
            namespace: { key: "xmlns:ds", value: "http://schemas.openxmlformats.org/officeDocument/2006/customXml" },
        },
        children: [
            new BuilderElement({
                name: "ds:schemaRefs",
                children: schemaRefs.map(
                    (uri) =>
                        new BuilderElement<{ readonly uri: string }>({
                            name: "ds:schemaRef",
                            attributes: { uri: { key: "ds:uri", value: uri } },
                        }),
                ),
            }),
        ],
    });
