/*
 * TableSearch — format pane
 *
 * Every property here has a matching entry under `objects` in `capabilities.json`; the `name`
 * fields must stay identical on both sides or the pane silently drops the slice.
 */

import powerbi from 'powerbi-visuals-api';
import { formattingSettings } from 'powerbi-visuals-utils-formattingmodel';

import Card = formattingSettings.SimpleCard;
import Model = formattingSettings.Model;

export const DEFAULTS = {
    rowHeight: 24,
    fontSize: 12,
    alternateRows: false,
    showTotals: false,
    linkIcon: false,
    showSearch: true,
    headerBackground: '#FAF9F8',
    textColor: '#252423',
    gridColor: '#E1E1E1',
    selectionColor: '#DEECF9',
};

class TableCard extends Card {
    name = 'table';
    displayName = 'Table';

    rowHeight = new formattingSettings.NumUpDown({
        name: 'rowHeight',
        displayName: 'Row height',
        value: DEFAULTS.rowHeight,
    });

    fontSize = new formattingSettings.NumUpDown({
        name: 'fontSize',
        displayName: 'Text size',
        value: DEFAULTS.fontSize,
    });

    alternateRows = new formattingSettings.ToggleSwitch({
        name: 'alternateRows',
        displayName: 'Alternate row shading',
        value: DEFAULTS.alternateRows,
    });

    showTotals = new formattingSettings.ToggleSwitch({
        name: 'showTotals',
        displayName: 'Show totals row',
        value: DEFAULTS.showTotals,
    });

    linkIcon = new formattingSettings.ToggleSwitch({
        name: 'linkIcon',
        displayName: 'Show links as icon',
        value: DEFAULTS.linkIcon,
    });

    slices = [this.rowHeight, this.fontSize, this.alternateRows, this.showTotals, this.linkIcon];
}

class SearchCard extends Card {
    name = 'search';
    displayName = 'Column search';

    /** Rendered as the card's own on/off switch rather than as a slice inside it. */
    show = new formattingSettings.ToggleSwitch({
        name: 'show',
        displayName: 'Show search boxes',
        value: DEFAULTS.showSearch,
    });

    topLevelSlice = this.show;
    slices: formattingSettings.Slice[] = [];
}

/** One column of the field well, as the Cell elements card needs to see it. */
export interface IColumnTarget {
    displayName: string;
    /** Identifies the column to the host, and scopes the colour to it. */
    queryName: string;
    /** Whatever is already set on this column, so the pickers open on the current value. */
    background?: string;
    fontColor?: string;
}

/**
 * Per-column background and font colour, each with Power BI's *fx* button
 * (`instanceKind: ConstantOrRule`).
 *
 * - `dataViewWildcard` in the selector asks the host to evaluate a rule once per row; a plain
 *   colour has no row to vary by, so it is stored under `altConstantSelector`.
 * - The host only evaluates rules for a `categorical` data mapping. With a `table` mapping it
 *   saves the rule and returns no colour at all (checked in Power BI Desktop, 2026-12-16).
 *
 * `selector: { metadata: queryName }` scopes every property to one column; the values come back
 * on that column's metadata `objects`.
 *
 * The card is rebuilt on every update because the field well can change under us, and it is a
 * `Container` so the pane shows one column dropdown however wide the table gets.
 */
class CellElementsCard extends Card {
    name = 'cellElements';
    displayName = 'Cell elements';

    slices: formattingSettings.Slice[] = [];

    public setColumns(columns: IColumnTarget[]): void {
        const items = columns.map((column) => {
            // matchingOption 1 = InstancesOnly: the table computes its own totals row.
            const selector = {
                data: [{ dataViewWildcard: { matchingOption: 1 } }],
                metadata: column.queryName,
            };
            const altConstantSelector = { metadata: column.queryName };
            const color = (name: string, displayName: string, value: string | undefined) =>
                new formattingSettings.ColorPicker({
                    name,
                    displayName,
                    value: { value: value || '' },
                    selector,
                    altConstantSelector,
                    instanceKind: powerbi.VisualEnumerationInstanceKinds.ConstantOrRule,
                    isNoFillItemSupported: true,
                });

            const item = new formattingSettings.ContainerItem();
            item.displayName = column.displayName;
            item.slices = [
                color('backgroundColor', 'Background color', column.background),
                color('fontColor', 'Font color', column.fontColor),
            ];
            return item;
        });

        this.container = new formattingSettings.Container({
            displayName: 'Apply to column',
            containerItems: items,
        });
    }
}

class ColorsCard extends Card {
    name = 'colors';
    displayName = 'Colors';

    headerBackground = new formattingSettings.ColorPicker({
        name: 'headerBackground',
        displayName: 'Header background',
        value: { value: DEFAULTS.headerBackground },
    });

    textColor = new formattingSettings.ColorPicker({
        name: 'textColor',
        displayName: 'Text',
        value: { value: DEFAULTS.textColor },
    });

    gridColor = new formattingSettings.ColorPicker({
        name: 'gridColor',
        displayName: 'Grid lines',
        value: { value: DEFAULTS.gridColor },
    });

    selectionColor = new formattingSettings.ColorPicker({
        name: 'selectionColor',
        displayName: 'Selected row',
        value: { value: DEFAULTS.selectionColor },
    });

    slices = [this.headerBackground, this.textColor, this.gridColor, this.selectionColor];
}

export class TableSearchSettings extends Model {
    table = new TableCard();
    search = new SearchCard();
    cellElements = new CellElementsCard();
    colors = new ColorsCard();

    cards = [this.table, this.search, this.cellElements, this.colors];
}
