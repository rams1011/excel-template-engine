package com.tx.template.excel.factory;

import java.util.ArrayList;
import java.util.List;

/**
 * Describes a sample workbook for {@link ExcelTemplateFactory}: which cells hold single values and where
 * the repeating table is.
 */
public final class ExcelTemplateLayout {

    private final List<HeaderCell> headers = new ArrayList<>();
    private int columnHeaderRow = -1;
    private int firstDataRow = -1;
    private String tableKey = "rows";

    /**
     * Marks a cell that becomes the placeholder {@code {{key}}} in the template.
     *
     * @param row    zero-based row of the cell
     * @param column zero-based column of the cell
     * @param key    name of the value
     * @return this layout
     */
    public ExcelTemplateLayout header(int row, int column, String key) {
        headers.add(new HeaderCell(row, column, key));
        return this;
    }

    /**
     * Defines the repeating table. Its column labels become camelCase field names, and only its first data row
     * is kept in the template.
     *
     * @param columnHeaderRow zero-based row with the column labels
     * @param firstDataRow    zero-based row of the first data row
     * @param tableKey        name of the list in the data
     * @return this layout
     */
    public ExcelTemplateLayout table(int columnHeaderRow, int firstDataRow, String tableKey) {
        this.columnHeaderRow = columnHeaderRow;
        this.firstDataRow = firstDataRow;
        this.tableKey = tableKey;
        return this;
    }

    /** Returns the cells marked with {@link #header}. */
    List<HeaderCell> headers() {
        return headers;
    }

    /** Returns the row with the column labels, or -1 when there is no table. */
    int columnHeaderRow() {
        return columnHeaderRow;
    }

    /** Returns the first data row of the table, or -1 when there is no table. */
    int firstDataRow() {
        return firstDataRow;
    }

    /** Returns the name of the table's list. */
    String tableKey() {
        return tableKey;
    }

    /**
     * A cell that holds a single value.
     *
     * @param row    zero-based row
     * @param column zero-based column
     * @param key    name of the value
     */
    public record HeaderCell(int row, int column, String key) {
    }
}
