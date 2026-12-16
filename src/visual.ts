/*
 * TableSearch — a searchable, cross-filtering table for Power BI
 *
 * Copyright (c) Francesco Mantovani. Released under the MIT License.
 *
 * The Power BI plumbing only. Everything visible lives in `table.ts`.
 *
 * This file began as the archived lineupjs/lineup_powerbi wrapper (MIT, Copyright (c) Samuel
 * Gratzl), which wrapped LineUp.js. LineUp was dropped once it was clear the product is a
 * filter table rather than a ranking tool: nearly every requirement turned out to be the
 * suppression of one of its features, and its filter widget rebuilt the whole column header on
 * each keystroke. None of that code remains, but the shape of the dataView handling here is
 * owed to it.
 */

import powerbi from 'powerbi-visuals-api';
import { FormattingSettingsService } from 'powerbi-visuals-utils-formattingmodel';

import { IAppearance, ICellStyle, ISortState, ITableColumn, SearchTable } from './table';
import { IColumnTarget, TableSearchSettings } from './settings';
import '../style/style.less';

import IVisual = powerbi.extensibility.visual.IVisual;
import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import ISelectionManager = powerbi.extensibility.ISelectionManager;
import ISelectionId = powerbi.visuals.ISelectionId;
import DataView = powerbi.DataView;
import DataViewTable = powerbi.DataViewTable;
import PowerBISortDirection = powerbi.SortDirection;
import VisualUpdateType = powerbi.VisualUpdateType;

interface IExtracted {
    columns: ITableColumn[];
    rows: unknown[][];
    ids: ISelectionId[];
    /** One selection id per column, scoped by queryName — what the fx rule editor selects on. */
    columnIds: ISelectionId[];
    sort: ISortState | null;
    styles: (ICellStyle | null)[][] | null;
}

/** Pulls a colour out of a `fill` property, whether the host resolved it or left it unset. */
function fillColor(value: unknown): string | undefined {
    const solid = (value as { solid?: { color?: unknown } } | undefined)?.solid;
    const color = solid && solid.color;
    return typeof color === "string" && color !== "" ? color : undefined;
}

/**
 * Reads the `cellElements` colours off one set of object instances.
 *
 * The host puts them in two different places: a plain colour lands on the metadata column, a
 * rule (the *fx* button) is resolved per row and lands on `DataViewTableRow.objects`. Both
 * arrive in this shape, so the same reader serves both.
 */
function readCellStyle(objects: powerbi.DataViewObjects | undefined): ICellStyle | null {
    const cell = objects && objects.cellElements;
    if (!cell) {
        return null;
    }
    const background = fillColor(cell.backgroundColor);
    const color = fillColor(cell.fontColor);
    return background || color ? { background, color } : null;
}

/**
 * Lays the categorical dataView out as rows and columns.
 *
 * The visual is a table, but it asks for categorical data because that is the only mapping for
 * which Power BI evaluates *fx* colour rules. `index` becomes the place within a row, and each
 * row carries its resolved colours in `objects`, in the same order.
 */
function toTable(dataView: DataView | undefined): DataViewTable | null {
    const categorical = dataView && dataView.categorical;
    const parts: (powerbi.DataViewCategoryColumn | powerbi.DataViewValueColumn)[] = [
        ...((categorical && categorical.categories) || []),
        ...((categorical && categorical.values) || []),
    ];
    if (parts.length === 0) {
        return null;
    }
    const columns = parts.map((part, index) => ({ ...part.source, index }));
    const length = Math.max(...parts.map((part) => (part.values || []).length));
    const hasObjects = parts.some((part) => !!part.objects);
    const rows: powerbi.DataViewTableRow[] = [];
    for (let r = 0; r < length; r++) {
        const row: powerbi.DataViewTableRow = parts.map((part) => part.values[r]);
        if (hasObjects) {
            row.objects = parts.map((part) => part.objects && part.objects[r]) as powerbi.DataViewObjects[];
        }
        rows.push(row);
    }
    return { columns, rows };
}

/**
 * The columns the user put in the field well.
 *
 * A conditional-formatting rule makes the host add the field the rule depends on to the query,
 * and it comes back as one more column that belongs to no role. It must not be drawn.
 */
function fieldWellColumns(table: DataViewTable): powerbi.DataViewMetadataColumn[] {
    return table.columns.filter((c) => !!c.roles && (c.roles.row || c.roles.columns));
}

export class TableSearchVisual implements IVisual {
    private readonly host: IVisualHost;
    private readonly selectionManager: ISelectionManager;
    private readonly container: HTMLElement;
    private readonly table: SearchTable;
    private readonly formattingService = new FormattingSettingsService();
    private settings = new TableSearchSettings();

    /** Row index -> selection id, rebuilt on every extract. */
    private ids: ISelectionId[] = [];

    /** Column position (matching `columns` passed to the table) -> selection id, rebuilt on every extract. */
    private columnIds: ISelectionId[] = [];

    /** Guards the table's selection callback while a report-driven selection is being applied. */
    private applyingSelection = false;

    /** Power BI's field-well sort as of the last update, so it's applied only when it changes. */
    private hostSortKey: string | null = null;
    /** The field list as of the last update; a change re-applies Power BI's sort. */
    private hostFieldsKey: string | null = null;
    /** Column position -> queryName, from the last update; used to report clicked sorts. */
    private queryNames: string[] = [];

    /** Set while a `fetchMoreData` request is outstanding. */
    private waitingForMoreData = false;

    /** Row currently under the pointer, so a further move can `move()` the tooltip instead of
     *  re-`show()`-ing it. */
    private hoveredRow: number | null = null;

    constructor(options: VisualConstructorOptions) {
        this.host = options.host;
        this.selectionManager = options.host.createSelectionManager();

        this.container = document.createElement('div');
        this.container.className = 'ts';
        options.element.appendChild(this.container);

        this.table = new SearchTable(this.container, {
            onSelectionChanged: (indices) => this.onTableSelection(indices),
            onColumnContextMenu: (column, x, y) => this.onColumnContextMenu(column, x, y),
            onRowContextMenu: (row, x, y) => this.onRowContextMenu(row, x, y),
            onRowHover: (row, items, x, y) => this.onRowHover(row, items, x, y),
            onRowHoverEnd: () => this.onRowHoverEnd(),
            onLaunchUrl: (url) => this.host.launchUrl(url),
            onSortChanged: (sort) => this.onTableSort(sort),
        });
        this.table.setLocale(this.host.locale);
        this.table.setAppearance(this.appearance());

        // Power BI can clear or change the selection from outside the visual — another visual's
        // selection, or the report's clear-filter button. Mirror that back into the table.
        this.selectionManager.registerOnSelectCallback(() => this.restoreSelection());

        // Right-click anywhere a row or header didn't claim (empty space, totals row): the host's
        // menu with an empty selection, as certification requires a menu everywhere in the visual.
        options.element.addEventListener('contextmenu', (evt) => {
            if (evt.defaultPrevented) {
                return;
            }
            evt.preventDefault();
            void this.selectionManager.showContextMenu({}, { x: evt.clientX, y: evt.clientY });
        });
    }

    public update(options: VisualUpdateOptions): void {
        // A resize carries the same dataView; re-extracting it would rebuild every selection id
        // and re-sort for nothing.
        const resizeOnly =
            options.type === VisualUpdateType.Resize || options.type === VisualUpdateType.ResizeEnd;
        if (resizeOnly) {
            this.table.layout();
            return;
        }

        const dataView: DataView | undefined = options.dataViews && options.dataViews[0];
        const table = toTable(dataView);
        if (!table) {
            // Every field was removed: don't leave the previous data on screen.
            this.ids = [];
            this.columnIds = [];
            this.queryNames = [];
            this.hostFieldsKey = null;
            this.hostSortKey = null;
            this.waitingForMoreData = false;
            this.table.setData([], [], null, null);
            return;
        }
        const fields = fieldWellColumns(table);

        this.settings = this.formattingService.populateFormattingSettingsModel(
            TableSearchSettings,
            dataView
        );
        // The Cell elements card is per column, so it can only be built once the field well is
        // known. Rebuilt every update because that field well can change.
        this.settings.cellElements.setColumns(this.formatTargets(fields));
        this.table.setAppearance(this.appearance());

        this.waitingForMoreData = false;

        const { columns, rows, ids, columnIds, sort, styles } = this.extract(dataView, table, fields);
        this.ids = ids;
        this.columnIds = columnIds;

        // Only push Power BI's sort when it actually changed; otherwise every update (a
        // cross-filter, a data page, a format-pane edit) would wipe the sort the user clicked.
        const sortColumn = sort && fields[sort.column];
        const sortColumnId = sortColumn?.queryName || sortColumn?.displayName || '';
        // The field list is part of the key: if it changes, a kept sort index could point at a
        // different column, so the host's sort is re-applied.
        this.queryNames = fields.map((c) => c.queryName || c.displayName);
        const fieldsKey = this.queryNames.join('|');
        const fieldsChanged = fieldsKey !== this.hostFieldsKey;
        this.hostFieldsKey = fieldsKey;
        // A dataView without sort metadata is not a change: after a slicer moves, Power BI can
        // send updates with and without its default (first column) sort, and treating that
        // flip as a change reset the user's clicked sort back to the first column.
        const hostSort = sort ? `${sortColumnId}:${sort.direction}` : null;
        const sortChanged =
            fieldsChanged || (hostSort !== null && hostSort !== this.hostSortKey);
        if (fieldsChanged || hostSort !== null) {
            this.hostSortKey = hostSort;
        }

        this.table.setData(columns, rows, styles, sortChanged ? sort : undefined);
        this.table.layout();
        this.restoreSelection();

        this.requestMoreDataIfAvailable(dataView);
    }

    /**
     * Reports a header-click sort to Power BI. The capabilities declare custom sorting, so the
     * host keeps whatever sort it was last told and sends it back on every data update; if it
     * is never told, it keeps re-sending its default (first column) and the click is lost when
     * a slicer moves. Telling it also saves the sort with the report.
     */
    private onTableSort(sort: ISortState | null): void {
        const queryName = sort ? this.queryNames[sort.column] : undefined;
        this.hostSortKey = sort && queryName ? `${queryName}:${sort.direction}` : null;
        this.host.applyCustomSort({
            sortDescriptors:
                sort && queryName
                    ? [
                          {
                              queryName,
                              sortDirection:
                                  sort.direction === 'asc'
                                      ? PowerBISortDirection.Ascending
                                      : PowerBISortDirection.Descending,
                          },
                      ]
                    : [],
        });
    }

    /** Called by the host to render the format pane. */
    public getFormattingModel(): powerbi.visuals.FormattingModel {
        return this.formattingService.buildFormattingModel(this.settings);
    }

    /** Flattens the format-pane model into what the table actually needs. */
    private appearance(): IAppearance {
        const { table, search, colors } = this.settings;
        return {
            rowHeight: table.rowHeight.value,
            fontSize: table.fontSize.value,
            alternateRows: table.alternateRows.value,
            showTotals: table.showTotals.value,
            linkIcon: table.linkIcon.value,
            showSearch: search.show.value,
            headerBackground: colors.headerBackground.value.value,
            textColor: colors.textColor.value.value,
            gridColor: colors.gridColor.value.value,
            selectionColor: colors.selectionColor.value.value,
        };
    }

    public destroy(): void {
        this.table.destroy();
        this.container.remove();
        this.ids = [];
        this.columnIds = [];
    }

    private extract(
        dataView: DataView,
        table: DataViewTable,
        fields: powerbi.DataViewMetadataColumn[]
    ): IExtracted {
        const rows = (table.rows || []) as unknown[][];

        const columns: ITableColumn[] = fields.map((d) => {
            let type: ITableColumn['type'] = 'string';
            if (d.type) {
                if (d.type.bool) {
                    type = 'boolean';
                } else if (d.type.integer || d.type.numeric) {
                    type = 'number';
                } else if (d.type.dateTime) {
                    type = 'date';
                }
            }
            const isUrl = !!(d.type && d.type.misc && d.type.misc.webUrl);
            const isImage = !!(d.type && d.type.misc && d.type.misc.imageUrl);
            return {
                key: d.queryName || d.displayName,
                label: d.displayName,
                index: d.index!,
                type,
                isIdentifier: !!(d.roles && d.roles.row),
                isUrl,
                isImage,
                format: d.format,
            };
        });

        // Without a row identifier there is a single row of measures and nothing to select.
        const category = (dataView.categorical.categories || [])[0];
        const ids = category
            ? rows.map((_, rowIndex) =>
                  this.host.createSelectionIdBuilder().withCategory(category, rowIndex).createSelectionId()
              )
            : [];

        // `withMeasure` scopes the id to the column's queryName, matching the `selector: {
        // metadata: queryName }` the Cell elements card uses — that agreement is what makes the
        // context menu offer conditional formatting for the right column.
        const columnIds = fields.map((d) =>
            this.host
                .createSelectionIdBuilder()
                .withMeasure(d.queryName || d.displayName)
                .createSelectionId()
        );

        // Power BI allows several sort columns; the table sorts by one, so the primary wins.
        const sorted = fields
            .filter((d) => d.sort)
            .sort((a, b) => (a.sortOrder || 0) - (b.sortOrder || 0));
        const primary = sorted[0];
        const sort: ISortState | null = primary
            ? {
                  column: fields.indexOf(primary),
                  direction: primary.sort === PowerBISortDirection.Ascending ? 'asc' : 'desc',
              }
            : null;

        return { columns, rows, ids, columnIds, sort, styles: this.extractStyles(table, fields, columns) };
    }

    /** One entry per field-well column, carrying whatever colour is already set on it. */
    private formatTargets(fields: powerbi.DataViewMetadataColumn[]): IColumnTarget[] {
        return fields.map((column) => {
            const style = readCellStyle(column.objects);
            return {
                displayName: column.displayName,
                queryName: column.queryName || column.displayName,
                background: style ? style.background : undefined,
                fontColor: style ? style.color : undefined,
            };
        });
    }

    /**
     * Conditional-formatting colours per cell, indexed to match `columns`.
     *
     * Returns null when nothing is formatted -- the overwhelmingly common case -- so the table can
     * skip the per-cell lookup entirely.
     */
    private extractStyles(
        table: DataViewTable,
        fields: powerbi.DataViewMetadataColumn[],
        columns: ITableColumn[]
    ): (ICellStyle | null)[][] | null {
        const perColumn = new Map<number, ICellStyle>();
        fields.forEach((column) => {
            const style = readCellStyle(column.objects);
            if (style && column.index !== undefined) {
                perColumn.set(column.index, style);
            }
        });

        const rows = table.rows || [];
        const anyRuleApplied = rows.some((row) => !!row.objects);
        if (!anyRuleApplied && perColumn.size === 0) {
            return null;
        }

        return rows.map((row) =>
            columns.map((column) => {
                const fromRule = row.objects && readCellStyle(row.objects[column.index]);
                const constant = perColumn.get(column.index);
                // Per property: a background rule must not drop a plain font colour.
                return fromRule && constant
                    ? {
                          background: fromRule.background || constant.background,
                          color: fromRule.color || constant.color,
                      }
                    : fromRule || constant || null;
            })
        );
    }

    /** Right-click on a column header: the host's own menu, including conditional formatting. */
    private onColumnContextMenu(column: number, x: number, y: number): void {
        void this.selectionManager.showContextMenu(this.columnIds[column] || {}, { x, y });
    }

    /** Right-click on a row: the host's own menu (filter, drillthrough, ...) for that data point. */
    private onRowContextMenu(row: number, x: number, y: number): void {
        void this.selectionManager.showContextMenu(this.ids[row] || {}, { x, y });
    }

    /** Pointer over a row: the host's default tooltip, one line per column. */
    private onRowHover(row: number, items: { displayName: string; value: string }[], x: number, y: number): void {
        const id = this.ids[row];
        if (!id) {
            return;
        }
        const options = { coordinates: [x, y], isTouchEvent: false, dataItems: items, identities: [id] };
        if (this.hoveredRow === row) {
            this.host.tooltipService.move(options);
        } else {
            this.hoveredRow = row;
            this.host.tooltipService.show(options);
        }
    }

    /** Pointer left the body: dismiss the tooltip. */
    private onRowHoverEnd(): void {
        if (this.hoveredRow === null) {
            return;
        }
        this.hoveredRow = null;
        this.host.tooltipService.hide({ isTouchEvent: false, immediately: true });
    }

    /** Pushes the table's own selection out to the rest of the report. */
    private onTableSelection(indices: number[]): void {
        if (this.applyingSelection) {
            return;
        }
        const selected = indices.map((i) => this.ids[i]).filter((id) => !!id);
        if (selected.length > 0) {
            void this.selectionManager.select(selected);
        } else {
            void this.selectionManager.clear();
        }
    }

    /** Pushes the report's current selection into the table without echoing it back out. */
    private restoreSelection(): void {
        const current = (this.selectionManager.getSelectionIds() || []) as ISelectionId[];
        const keys = new Set(current.map((id) => id.getKey()));
        const indices: number[] = [];
        this.ids.forEach((id, i) => {
            if (id && keys.has(id.getKey())) {
                indices.push(i);
            }
        });

        this.applyingSelection = true;
        try {
            this.table.setSelection(indices);
        } finally {
            this.applyingSelection = false;
        }
    }

    /**
     * The mapping uses a windowed data reduction, so the host hands over one window at a
     * time and appends the next only when asked. `metadata.segment` is present for as long as
     * the result is incomplete.
     */
    private requestMoreDataIfAvailable(dataView: DataView): void {
        const hasMore = !!(dataView.metadata && (dataView.metadata as any).segment);
        if (hasMore && !this.waitingForMoreData && this.host.fetchMoreData) {
            this.waitingForMoreData = true;
            this.host.fetchMoreData(true);
        }
    }
}
