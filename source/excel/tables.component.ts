import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { Workbook } from '@syncfusion/ej2-xlsx';
import type { Worksheet } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './tables.html',
    standalone: true,
})
export class TablesExcelComponent implements AfterViewInit {
    customStyle: boolean = false;

    ngAfterViewInit(): void {
        const button: Button = new Button();
        let isGenerating: boolean = false;
        button.appendTo('#tablesbtn');
        button.element.onclick = (): void => {
            if (isGenerating) {
                return;
            }
            isGenerating = true;
            button.disabled = true;
            const errorMessage: HTMLElement | null = document.getElementById('tables-error');
            if (errorMessage) {
                errorMessage.style.display = 'none';
                errorMessage.textContent = '';
            }
            generateTables(this.customStyle).catch((error: unknown): void => {
                if (errorMessage) {
                    errorMessage.textContent = error instanceof Error ? error.message : 'Unable to generate the Excel workbook.';
                    errorMessage.style.display = 'inline';
                }
                console.error('Tables Excel sample failed', error);
            }).then((): void => {
                button.disabled = false;
                isGenerating = false;
            });
        };
    }

    onCustomStyleChange(event: Event): void {
        this.customStyle = (event.target as HTMLInputElement).checked;
    }
}

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export function downloadWorkbook(workbook: Workbook, fileName: string): void {
    workbook.save().then((bytes: Uint8Array): void => {
        downloadWorkbookBytes(bytes, fileName);
    }).catch((error: unknown): void => {
        console.error(`Failed to save workbook "${fileName}"`, error);
    });
}

function downloadWorkbookBytes(bytes: Uint8Array, fileName: string): void {
    const blob = new Blob([bytes.slice().buffer as ArrayBuffer], { type: XLSX_MIME });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(link.href);
}

const TABLE_CURRENCY_NUMBER_FORMAT: string = '_($* #,##0.00_);_($* (#,##0.00);_($* " - "??_);_(@_)';

export function createTablesWorkbook(customStyle: boolean): Workbook {
    const products: Array<{ name: string; quarters: number[] }> = [
        { name: 'Alfreds Futterkiste', quarters: [744.6, 162.56, 5079.6, 1249.2] },
        { name: 'Antonio Moreno Taqueria', quarters: [5079.6, 1249.2, 943.89, 349.6] },
        { name: 'Around the Horn', quarters: [1267.5, 1062.5, 744.6, 162.56] },
        { name: 'Bon app', quarters: [1418, 756, 1267.5, 1062.5] },
        { name: 'Eastern Connection', quarters: [4728, 4547.92, 1418, 756] },
        { name: 'Ernst Handel', quarters: [943.89, 349.6, 4728, 4547.92] }
    ];
    const workbook: Workbook = Workbook.create();
    const sheet: Worksheet = workbook.activeSheet;
    const headers: string[] = ['Products', 'Qtr1', 'Qtr2', 'Qtr3', 'Qtr4'];
    headers.forEach((value: string, index: number): void => {
        sheet.cell(1, index + 1).value = value;
    });
    products.forEach((product, rowIndex: number): void => {
        sheet.cell(rowIndex + 2, 1).value = product.name;
        product.quarters.forEach((value: number, quarterIndex: number): void => {
            sheet.cell(rowIndex + 2, quarterIndex + 2).number = value;
        });
    });
    const table = sheet.tables.add('Table1', 'A1:E7');
    table.totalsRowEnabled = true;
    table.totalsRowShown = true;
    table.columns[0].totalsRowLabel = 'Total';
    for (let column: number = 1; column < table.columns.length; column++) {
        table.columns[column].totalsRowFunction = 'sum';
    }
    if (customStyle) {
        table.style = undefined;
        sheet.cell('A1').style = {
            font: { bold: true, color: { rgb: 'FFFFFF' } },
            fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '0070C0' } }
        };
        for (let row: number = 2; row <= 7; row++) {
            sheet.cell(row, 1).style = { font: { color: { rgb: '808080' } } };
            for (let column: number = 2; column <= 4; column += 2) {
                sheet.cell(row, column).style = {
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'D9E1F2' } }
                };
            }
        }
        for (let column: number = 1; column <= 5; column++) {
            sheet.cell(8, column).style = {
                font: { bold: true, color: { rgb: 'FFFFFF' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '0070C0' } }
            };
        }
    } else {
        table.style = {
            name: 'TableStyleMedium9',
            showFirstColumn: true,
            showLastColumn: false,
            showRowStripes: true,
            showColumnStripes: true
        };
    }
    for (let row: number = 2; row <= 8; row++) {
        for (let column: number = 2; column <= 5; column++) {
            sheet.cell(row, column).numberFormat = TABLE_CURRENCY_NUMBER_FORMAT;
        }
    }
    sheet.setColumnWidth(1, 30);
    for (let column: number = 2; column <= 5; column++) {
        sheet.setColumnWidth(column, 14);
    }
    return workbook;
}

export async function generateTables(customStyle: boolean): Promise<void> {
    const bytes: Uint8Array = await createTablesWorkbook(customStyle).save();
    downloadWorkbookBytes(bytes, 'Tables.xlsx');
}
