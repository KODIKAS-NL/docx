/**
 * Table style module for WordprocessingML documents.
 *
 * Reference: http://officeopenxml.com/WPstyleTableStyles.php
 *
 * @module
 */
import { type IParagraphStylePropertiesOptions, type IRunStylePropertiesOptions, ParagraphProperties } from "@file/paragraph";
import { RunProperties } from "@file/paragraph/run/properties";
import { type ITableCellPropertiesOptionsBase, TableCellProperties } from "@file/table/table-cell/table-cell-properties";
import { type ITablePropertiesOptionsBase, TableProperties } from "@file/table/table-properties";
import { type ITableRowPropertiesOptionsBase, TableRowProperties } from "@file/table/table-row/table-row-properties";
import { XmlAttributeComponent, XmlComponent } from "@file/xml-components";

import { type IStyleOptions, Style } from "./style";

/**
 * The parts of a table a table style can format apart from the rest (`ST_TblStyleOverrideType`). A table shows those its
 * `tableLook` has on.
 *
 * @publicApi
 */
export const TableStylePart = {
    /** The whole table; Word leaves this part out */
    WHOLE_TABLE: "wholeTable",
    /** The first row, and the header rows after it */
    FIRST_ROW: "firstRow",
    /** The last row */
    LAST_ROW: "lastRow",
    /** The first column */
    FIRST_COLUMN: "firstCol",
    /** The last column */
    LAST_COLUMN: "lastCol",
    /** The odd bands of columns */
    BAND1_VERTICAL: "band1Vert",
    /** The even bands of columns */
    BAND2_VERTICAL: "band2Vert",
    /** The odd bands of rows */
    BAND1_HORIZONTAL: "band1Horz",
    /** The even bands of rows */
    BAND2_HORIZONTAL: "band2Horz",
    /** The top right cell */
    NORTH_EAST_CELL: "neCell",
    /** The top left cell */
    NORTH_WEST_CELL: "nwCell",
    /** The bottom right cell */
    SOUTH_EAST_CELL: "seCell",
    /** The bottom left cell */
    SOUTH_WEST_CELL: "swCell",
} as const;

/** The cell properties a table style can give the cells */
type TableStyleCellOptions = Pick<ITableCellPropertiesOptionsBase, "shading" | "borders" | "margins" | "verticalAlign">;

/** The row properties a table style can give the rows */
type TableStyleRowOptions = Pick<ITableRowPropertiesOptionsBase, "cantSplit" | "tableHeader">;

/**
 * What a table style gives one part of a table (`w:tblStylePr`).
 *
 * @property type - The part ({@link TableStylePart})
 * @property paragraph - Paragraph properties of the text in the part
 * @property run - Run properties of the text in the part
 * @property row - Properties of the part's rows
 * @property cell - Properties of the part's cells: its borders' outer sides are the part's edges
 */
export type ITableStylePartOptions = {
    /** The part of the table */
    readonly type: (typeof TableStylePart)[keyof typeof TableStylePart];
    /** Paragraph properties of the text in the part */
    readonly paragraph?: IParagraphStylePropertiesOptions;
    /** Run properties of the text in the part */
    readonly run?: IRunStylePropertiesOptions;
    /** Properties of the part's rows */
    readonly row?: TableStyleRowOptions;
    /** Properties of the part's cells */
    readonly cell?: TableStyleCellOptions;
};

/**
 * Options for a table style.
 *
 * @property id - Unique identifier of the table style
 * @property table - The table properties of tables in the style (`w:tblPr`): their width, alignment, indent, borders,
 * shading, layout and cell margins
 * @property paragraph - Paragraph properties of the text in the style's tables (`w:pPr`)
 * @property run - Run properties of the text in the style's tables (`w:rPr`)
 * @property row - Properties of the rows of the style's tables (`w:trPr`)
 * @property cell - Properties of the cells of the style's tables (`w:tcPr`)
 * @property conditional - What the style gives the parts of its tables (`w:tblStylePr`)
 */
export type ITableStyleOptions = {
    /** Unique identifier of the table style */
    readonly id: string;
    /** The table properties of tables in the style */
    readonly table?: Omit<ITablePropertiesOptionsBase, "style" | "float" | "tableLook">;
    /** Paragraph properties of the text in the style's tables */
    readonly paragraph?: IParagraphStylePropertiesOptions;
    /** Run properties of the text in the style's tables */
    readonly run?: IRunStylePropertiesOptions;
    /** Properties of the rows of the style's tables */
    readonly row?: TableStyleRowOptions;
    /** Properties of the cells of the style's tables */
    readonly cell?: TableStyleCellOptions;
    /** What the style gives the parts of its tables: the first row, the bands, … */
    readonly conditional?: readonly ITableStylePartOptions[];
} & IStyleOptions;

class TableStylePartAttributes extends XmlAttributeComponent<Pick<ITableStylePartOptions, "type">> {
    protected readonly xmlKeys = { type: "w:type" };
}

/**
 * The properties of a style or of one of its parts that go around its table properties, in the schema's order.
 *
 * @internal
 */
const textProperties = ({ paragraph, run }: Pick<ITableStylePartOptions, "paragraph" | "run">): readonly XmlComponent[] => [
    ...(paragraph ? [new ParagraphProperties(paragraph, { implicitListParagraphStyle: false, inListOrder: false })] : []),
    ...(run ? [new RunProperties(run)] : []),
];

const rowAndCellProperties = ({ row, cell }: Pick<ITableStylePartOptions, "row" | "cell">): readonly XmlComponent[] => [
    ...(row ? [new TableRowProperties(row)] : []),
    ...(cell ? [new TableCellProperties(cell)] : []),
];

/**
 * What a table style gives a part of a table (`w:tblStylePr`).
 *
 * ## XSD Schema
 * ```xml
 * <xsd:complexType name="CT_TblStylePr">
 *   <xsd:sequence>
 *     <xsd:element name="pPr" type="CT_PPrGeneral" minOccurs="0"/>
 *     <xsd:element name="rPr" type="CT_RPr" minOccurs="0"/>
 *     <xsd:element name="tblPr" type="CT_TblPrBase" minOccurs="0"/>
 *     <xsd:element name="trPr" type="CT_TrPr" minOccurs="0" maxOccurs="1"/>
 *     <xsd:element name="tcPr" type="CT_TcPr" minOccurs="0" maxOccurs="1"/>
 *   </xsd:sequence>
 *   <xsd:attribute name="type" type="ST_TblStyleOverrideType" use="required"/>
 * </xsd:complexType>
 * ```
 */
class TableStylePartProperties extends XmlComponent {
    public constructor(options: ITableStylePartOptions) {
        super("w:tblStylePr");
        this.root.push(new TableStylePartAttributes({ type: options.type }), ...textProperties(options), ...rowAndCellProperties(options));
    }
}

/**
 * A table style (`w:style w:type="table"`): the table properties, and the paragraph and run properties of the text in
 * the tables that use it, and those of the parts of the tables. Its borders are the sides given only.
 *
 * ## XSD Schema
 * ```xml
 * <xsd:complexType name="CT_Style">
 *   <xsd:sequence>
 *     ...
 *     <xsd:element name="pPr" type="CT_PPrGeneral" minOccurs="0" maxOccurs="1"/>
 *     <xsd:element name="rPr" type="CT_RPr" minOccurs="0" maxOccurs="1"/>
 *     <xsd:element name="tblPr" type="CT_TblPrBase" minOccurs="0" maxOccurs="1"/>
 *     <xsd:element name="trPr" type="CT_TrPr" minOccurs="0" maxOccurs="1"/>
 *     <xsd:element name="tcPr" type="CT_TcPr" minOccurs="0" maxOccurs="1"/>
 *     <xsd:element name="tblStylePr" type="CT_TblStylePr" minOccurs="0" maxOccurs="unbounded"/>
 *   </xsd:sequence>
 * </xsd:complexType>
 * ```
 *
 * @example
 * ```typescript
 * new StyleForTable({
 *   id: "PlainGrid",
 *   name: "Plain Grid",
 *   basedOn: "TableNormal",
 *   table: { borders: { top: { style: BorderStyle.SINGLE, size: 4, color: "auto" } } },
 *   run: { size: 20 },
 *   conditional: [{ type: TableStylePart.FIRST_ROW, run: { bold: true }, cell: { shading: { fill: "DDDDDD" } } }],
 * });
 * ```
 */
export class StyleForTable extends Style {
    public constructor(options: ITableStyleOptions) {
        super({ type: "table", styleId: options.id }, options);

        this.root.push(
            ...textProperties(options),
            new TableProperties(options.table ?? {}, true),
            ...rowAndCellProperties(options),
            ...(options.conditional ?? []).map((part) => new TableStylePartProperties(part)),
        );
    }
}
