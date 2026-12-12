import type {
  ExcelCellBatchWrite,
  ContextScope,
  OfficeContextSnapshot,
  PendingEditProposal,
} from '@antigravity-office/shared';
import { estimateTokens } from '@antigravity-office/shared';
import type { OfficeAdapter } from './index.js';

interface ExcelSnapshotEntry {
  sheetName: string;
  address: string;
  values: unknown[][];
  formulas: unknown[][];
}

function colIndexToLetter(index: number): string {
  let col = '';
  let n = index;
  while (n >= 0) {
    col = String.fromCharCode((n % 26) + 65) + col;
    n = Math.floor(n / 26) - 1;
  }
  return col;
}

function parseCellOrigin(address: string): { rowOffset: number; colOffset: number } {
  const afterBang = address.includes('!') ? address.split('!').pop() ?? address : address;
  const topLeft = afterBang.split(':')[0].replace(/\$/g, '');
  const match = /^([A-Z]+)(\d+)$/i.exec(topLeft);
  if (!match) {
    return { rowOffset: 0, colOffset: 0 };
  }
  let colIdx = 0;
  for (const ch of match[1].toUpperCase()) {
    colIdx = colIdx * 26 + (ch.charCodeAt(0) - 64);
  }
  return {
    rowOffset: Math.max(0, Number(match[2]) - 1),
    colOffset: Math.max(0, colIdx - 1),
  };
}

function formatExcelGrid(
  address: string,
  values: unknown[][],
  formulas: unknown[][],
  maxRows = 250,
  maxCols = 50,
): { lines: string[]; truncated: boolean } {
  const { rowOffset, colOffset } = parseCellOrigin(address);
  const rowLimit = Math.min(values.length, maxRows);
  const lines: string[] = [];

  for (let r = 0; r < rowLimit; r += 1) {
    const rowVals = values[r] ?? [];
    const rowForms = formulas[r] ?? [];
    const colLimit = Math.min(rowVals.length, maxCols);
    const cells: string[] = [];

    for (let c = 0; c < colLimit; c += 1) {
      const val = rowVals[c];
      const formula = rowForms[c];
      const hasFormula = typeof formula === 'string' && formula.startsWith('=');
      const isEmpty = val === '' || val === null || val === undefined;
      if (isEmpty && !hasFormula) {
        continue;
      }
      const coord = `${colIndexToLetter(colOffset + c)}${rowOffset + r + 1}`;
      const valStr = typeof val === 'string' ? JSON.stringify(val) : String(val ?? '');
      cells.push(hasFormula ? `${coord}=${valStr} (formula: ${formula})` : `${coord}=${valStr}`);
    }

    if (cells.length > 0) {
      lines.push(`Row ${rowOffset + r + 1}: ${cells.join(' | ')}`);
    }
  }

  return {
    lines,
    truncated: values.length > maxRows || (values[0]?.length ?? 0) > maxCols,
  };
}

export class ExcelOfficeAdapter implements OfficeAdapter {
  readonly hostApp = 'excel' as const;
  private lastSnapshot: ExcelSnapshotEntry[] = [];

  async getSelectionLabel(): Promise<string | null> {
    try {
      return await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.load('address');
        await context.sync();
        const raw = range.address ?? '';
        const shortAddr = raw.includes('!') ? raw.split('!').slice(1).join('!') : raw;
        return shortAddr ? `${shortAddr} selected` : null;
      });
    } catch {
      return null;
    }
  }

  async readContext(_scope: ContextScope): Promise<OfficeContextSnapshot> {
    return Excel.run(async (context) => {
      const selectedRange = context.workbook.getSelectedRange();
      const activeSheet = selectedRange.worksheet;
      selectedRange.load('address,values,formulas,rowCount,columnCount');
      activeSheet.load('name');

      const sheets = context.workbook.worksheets;
      sheets.load('items/name');
      await context.sync();

      const usedRanges = sheets.items.map((ws) => {
        const used = ws.getUsedRangeOrNullObject();
        used.load('address,values,formulas,rowCount,columnCount,isNullObject');
        return { ws, used };
      });
      await context.sync();

      let anyTruncated = false;
      const sections: string[] = [];

      const selAddr = selectedRange.address.includes('!')
        ? selectedRange.address
        : `${activeSheet.name}!${selectedRange.address}`;
      const selGrid = formatExcelGrid(
        selectedRange.address,
        selectedRange.values,
        selectedRange.formulas,
        50,
        25,
      );
      sections.push(
        [
          `=== SELEKSI AKTIF (${selAddr}) ===`,
          selGrid.lines.length > 0 ? selGrid.lines.join('\n') : '(sel terpilih saat ini kosong)',
        ].join('\n'),
      );

      for (const item of usedRanges) {
        if (item.used.isNullObject) {
          sections.push(`=== SHEET: ${item.ws.name} ===\n(sheet kosong)`);
          continue;
        }
        const grid = formatExcelGrid(
          item.used.address,
          item.used.values,
          item.used.formulas,
          250,
          50,
        );
        if (grid.truncated) {
          anyTruncated = true;
        }
        sections.push(
          [
            `=== SHEET: ${item.ws.name} (Used: ${item.used.address}, ${item.used.rowCount}x${item.used.columnCount}) ===`,
            grid.lines.length > 0 ? grid.lines.join('\n') : '(tidak ada sel terisi)',
          ].join('\n'),
        );
      }

      const content = sections.join('\n\n');
      return {
        hostApp: 'excel',
        scope: 'workbook',
        addressOrSectionRef: `${selAddr} | Workbook (${sheets.items.length} sheet)`,
        content,
        truncated: anyTruncated,
        tokenEstimate: estimateTokens(content),
      };
    });
  }

  async captureSnapshot(writes?: ExcelCellBatchWrite[]): Promise<unknown> {
    return Excel.run(async (context) => {
      const captured: ExcelSnapshotEntry[] = [];
      const targets = writes && writes.length > 0 ? writes : [];

      if (targets.length === 0) {
        const activeRange = context.workbook.getSelectedRange();
        const ws = activeRange.worksheet;
        activeRange.load('address,values,formulas');
        ws.load('name');
        await context.sync();
        captured.push({
          sheetName: ws.name,
          address: activeRange.address,
          values: activeRange.values,
          formulas: activeRange.formulas,
        });
      } else {
        const candidates = targets.map((w) => {
          const ws = w.sheetName
            ? context.workbook.worksheets.getItemOrNullObject(w.sheetName)
            : context.workbook.worksheets.getActiveWorksheet();
          return { w, ws };
        });
        await context.sync();

        const loaded: Array<{ ws: Excel.Worksheet; range: Excel.Range }> = [];
        for (const item of candidates) {
          if ((item.ws as Excel.Worksheet & { isNullObject?: boolean }).isNullObject) {
            continue;
          }
          item.ws.load('name');
          let range = item.ws.getRange(stripSheetPrefix(item.w.rangeAddress));
          const matrix = item.w.values ?? item.w.formulas;
          if (matrix && matrix.length > 0 && !item.w.rangeAddress.includes(':')) {
            const rows = matrix.length;
            const cols = Math.max(1, matrix[0]?.length ?? 1);
            if (rows > 1 || cols > 1) {
              range = range.getResizedRange(rows - 1, cols - 1);
            }
          }
          range.load('address,values,formulas');
          loaded.push({ ws: item.ws, range });
        }

        if (loaded.length > 0) {
          await context.sync();
          for (const item of loaded) {
            captured.push({
              sheetName: item.ws.name,
              address: item.range.address,
              values: item.range.values,
              formulas: item.range.formulas,
            });
          }
        }
      }

      this.lastSnapshot = captured;
      return captured;
    });
  }

  async rollback(): Promise<boolean> {
    if (this.lastSnapshot.length === 0) {
      return false;
    }
    const items = this.lastSnapshot;
    await Excel.run(async (context) => {
      for (const entry of items) {
        const ws = context.workbook.worksheets.getItem(entry.sheetName);
        const range = ws.getRange(stripSheetPrefix(entry.address));
        range.values = entry.values as (string | number | boolean)[][];
      }
      await context.sync();
    });
    return true;
  }

  async applyProposal(proposal: PendingEditProposal): Promise<void> {
    if (proposal.actionType === 'excel_manage_sheet') {
      const op = String(proposal.payload.operation ?? '');
      const sheetName = String(proposal.payload.sheetName ?? 'SheetBaru');
      const freezeRows = Number(proposal.payload.freezeRows ?? 0);
      const freezeColumns = Number(proposal.payload.freezeColumns ?? 0);
      await Excel.run(async (context) => {
        let targetSheet: Excel.Worksheet | null = null;
        if (op === 'add') {
          targetSheet = context.workbook.worksheets.add(sheetName);
          targetSheet.activate();
        } else if (op === 'rename') {
          targetSheet = context.workbook.worksheets.getItem(sheetName);
          targetSheet.name = String(proposal.payload.newName ?? sheetName);
        } else if (op === 'copy') {
          const src = context.workbook.worksheets.getItem(sheetName);
          targetSheet = src.copy(Excel.WorksheetPositionType.after, src);
          if (proposal.payload.newName) {
            targetSheet.name = String(proposal.payload.newName);
          }
          targetSheet.activate();
        } else if (op === 'delete') {
          const ws = context.workbook.worksheets.getItem(sheetName);
          ws.delete();
        } else if (op === 'freeze') {
          targetSheet = sheetName
            ? context.workbook.worksheets.getItem(sheetName)
            : context.workbook.worksheets.getActiveWorksheet();
        }

        if (targetSheet && (freezeRows > 0 || freezeColumns > 0)) {
          if (freezeRows > 0) {
            targetSheet.freezePanes.freezeRows(freezeRows);
          }
          if (freezeColumns > 0) {
            targetSheet.freezePanes.freezeColumns(freezeColumns);
          }
        }
        await context.sync();
      });
      return;
    }

    if (proposal.actionType === 'excel_create_table') {
      const sheetName = proposal.payload.sheetName ? String(proposal.payload.sheetName) : undefined;
      const rangeAddress = stripSheetPrefix(String(proposal.payload.rangeAddress ?? 'A1'));
      const hasHeaders = proposal.payload.hasHeaders !== false;
      const tableName = proposal.payload.tableName ? String(proposal.payload.tableName) : undefined;
      const style = String(proposal.payload.style ?? 'TableStyleMedium9');

      await Excel.run(async (context) => {
        const ws = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        ws.activate();
        const table = ws.tables.add(rangeAddress, hasHeaders);
        if (tableName) {
          table.name = tableName;
        }
        table.style = style;
        table.getRange().format.autofitColumns();
        await context.sync();
      });
      return;
    }

    if (proposal.actionType === 'excel_create_chart') {
      const sheetName = proposal.payload.sheetName ? String(proposal.payload.sheetName) : undefined;
      const dataRange = stripSheetPrefix(String(proposal.payload.dataRange ?? 'A1:B5'));
      const chartType = String(proposal.payload.chartType ?? 'ColumnClustered') as Excel.ChartType;
      const title = proposal.payload.title ? String(proposal.payload.title) : undefined;
      const positionCell = proposal.payload.positionCell
        ? stripSheetPrefix(String(proposal.payload.positionCell))
        : undefined;

      await Excel.run(async (context) => {
        const ws = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        ws.activate();
        const range = ws.getRange(dataRange);
        const chart = ws.charts.add(chartType, range, Excel.ChartSeriesBy.auto);
        if (title) {
          chart.title.text = title;
        }
        if (positionCell) {
          chart.setPosition(ws.getRange(positionCell));
        }
        await context.sync();
      });
      return;
    }

    if (proposal.actionType === 'excel_clear_or_delete') {
      const sheetName = proposal.payload.sheetName ? String(proposal.payload.sheetName) : undefined;
      const rangeAddress = stripSheetPrefix(String(proposal.payload.rangeAddress ?? 'A1'));
      const mode = String(proposal.payload.mode ?? 'clear_contents');

      await this.captureSnapshot([{ sheetName, rangeAddress }]);

      await Excel.run(async (context) => {
        const ws = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        const range = ws.getRange(rangeAddress);
        if (mode === 'clear_all') {
          range.clear(Excel.ClearApplyTo.all);
        } else if (mode === 'delete_rows') {
          range.getEntireRow().delete(Excel.DeleteShiftDirection.up);
        } else if (mode === 'delete_columns') {
          range.getEntireColumn().delete(Excel.DeleteShiftDirection.left);
        } else {
          range.clear(Excel.ClearApplyTo.contents);
        }
        await context.sync();
      });
      return;
    }

    if (proposal.actionType === 'excel_sort_range') {
      const sheetName = proposal.payload.sheetName ? String(proposal.payload.sheetName) : undefined;
      const rangeAddress = stripSheetPrefix(String(proposal.payload.rangeAddress ?? 'A1'));
      const columnIndex = Number(proposal.payload.columnIndex ?? 0);
      const ascending = proposal.payload.ascending !== false;
      const hasHeaders = proposal.payload.hasHeaders !== false;

      await this.captureSnapshot([{ sheetName, rangeAddress }]);

      await Excel.run(async (context) => {
        const ws = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        const range = ws.getRange(rangeAddress);
        range.sort.apply([{ key: columnIndex, ascending }], false, hasHeaders);
        await context.sync();
      });
      return;
    }

    if (proposal.actionType === 'excel_conditional_format') {
      const sheetName = proposal.payload.sheetName ? String(proposal.payload.sheetName) : undefined;
      const rangeAddress = stripSheetPrefix(String(proposal.payload.rangeAddress ?? 'A1'));
      const ruleType = String(proposal.payload.ruleType ?? 'cell_value');
      const fillColor = proposal.payload.fillColor ? String(proposal.payload.fillColor) : '#FCE4D6';
      const fontColor = proposal.payload.fontColor ? String(proposal.payload.fontColor) : '#9C0006';

      await Excel.run(async (context) => {
        const ws = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        const range = ws.getRange(rangeAddress);
        if (ruleType === 'color_scale') {
          range.conditionalFormats.add('ColorScale');
        } else if (ruleType === 'data_bar') {
          range.conditionalFormats.add('DataBar');
        } else {
          const cf = range.conditionalFormats.add('CellValue');
          const operator = String(
            proposal.payload.operator ?? 'GreaterThan',
          ) as Excel.ConditionalCellValueOperator;
          cf.cellValue.rule = {
            operator,
            formula1: String(proposal.payload.formula1 ?? '0'),
            formula2: proposal.payload.formula2 ? String(proposal.payload.formula2) : undefined,
          };
          cf.cellValue.format.fill.color = fillColor;
          cf.cellValue.format.font.color = fontColor;
        }
        await context.sync();
      });
      return;
    }

    const writes = Array.isArray(proposal.payload.writes)
      ? (proposal.payload.writes as ExcelCellBatchWrite[])
      : [];

    await this.captureSnapshot(writes);

    await Excel.run(async (context) => {
      let lastRange: Excel.Range | null = null;
      for (const write of writes) {
        const ws = write.sheetName
          ? context.workbook.worksheets.getItemOrNullObject(write.sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        await context.sync();
        if (write.sheetName && (ws as Excel.Worksheet & { isNullObject?: boolean }).isNullObject) {
          context.workbook.worksheets.add(write.sheetName);
          await context.sync();
        }
        const targetSheet = write.sheetName
          ? context.workbook.worksheets.getItem(write.sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        targetSheet.activate();

        const cleanAddr = stripSheetPrefix(write.rangeAddress);
        let range = targetSheet.getRange(cleanAddr);
        const matrix = write.values ?? write.formulas;
        if (matrix && matrix.length > 0 && !cleanAddr.includes(':')) {
          const rows = matrix.length;
          const cols = Math.max(1, matrix[0]?.length ?? 1);
          if (rows > 1 || cols > 1) {
            range = range.getResizedRange(rows - 1, cols - 1);
          }
        }

        if (write.values) {
          range.values = write.values as (string | number | boolean)[][];
        }
        if (write.formulas) {
          range.formulas = write.formulas as (string | number | boolean)[][];
        }
        if (write.numberFormat) {
          range.numberFormat = write.numberFormat;
        }
        if (write.bold !== undefined) {
          range.format.font.bold = write.bold;
        }
        if (write.italic !== undefined) {
          range.format.font.italic = write.italic;
        }
        if (write.fontSize !== undefined) {
          range.format.font.size = write.fontSize;
        }
        if (write.fontName) {
          range.format.font.name = write.fontName;
        }
        if (write.fillColor) {
          range.format.fill.color = write.fillColor;
        }
        if (write.fontColor) {
          range.format.font.color = write.fontColor;
        }
        if (write.horizontalAlignment) {
          range.format.horizontalAlignment =
            write.horizontalAlignment as Excel.HorizontalAlignment;
        }
        if (write.verticalAlignment) {
          range.format.verticalAlignment = write.verticalAlignment as Excel.VerticalAlignment;
        }
        if (write.wrapText !== undefined) {
          range.format.wrapText = write.wrapText;
        }
        if (write.borders) {
          const edges: Excel.BorderIndex[] = [
            Excel.BorderIndex.edgeTop,
            Excel.BorderIndex.edgeBottom,
            Excel.BorderIndex.edgeLeft,
            Excel.BorderIndex.edgeRight,
            Excel.BorderIndex.insideHorizontal,
            Excel.BorderIndex.insideVertical,
          ];
          for (const edge of edges) {
            const border = range.format.borders.getItem(edge);
            border.style = Excel.BorderLineStyle.continuous;
            border.weight = Excel.BorderWeight.thin;
          }
        }
        if (write.merge) {
          range.merge(false);
        }
        if (write.autoFit !== false) {
          range.format.autofitColumns();
        }
        lastRange = range;
      }
      if (lastRange) {
        lastRange.select();
      }
      await context.sync();
    });
  }
}

function stripSheetPrefix(address: string): string {
  return address.includes('!') ? address.split('!').slice(1).join('!') : address;
}
