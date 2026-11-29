import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { BorderStyle, Workbook, ChartType } from '@syncfusion/ej2-xlsx';
import type { CellStyle, Worksheet } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './expense-report.html',
    standalone: true,
})
export class ExpenseReportExcelComponent implements AfterViewInit {
    ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#expensereportbtn');
        button.element.onclick = (): void => {
            const errorMessage: HTMLElement | null = document.getElementById('expensereport-error');
            if (errorMessage) {
                errorMessage.style.display = 'none';
                errorMessage.textContent = '';
            }
            void generateExpenseReport().catch((error: unknown): void => {
                if (errorMessage) {
                    errorMessage.textContent = error instanceof Error ? error.message : 'Unable to generate the Excel workbook.';
                    errorMessage.style.display = 'inline';
                }
                console.error('Expense Report Excel sample failed', error);
            });
        };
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

function applyExpenseStyle(sheet: Worksheet, addresses: string[], style: CellStyle): void {
    for (const address of addresses) {
        sheet.cell(address).style = style;
    }
}

export function createExpenseReportWorkbook(): Workbook {
    const categories: string[] = [
        'Venue', 'Seating & Decor', 'Technical team', 'Performers',
        "Performer's transport", "Performer's stay", 'Marketing'
    ];
    const expectedCosts: number[] = [16250, 1600, 1000, 12400, 3000, 4500, 3000];
    const actualCosts: number[] = [17500, 1828, 800, 14000, 2600, 4464, 2700];
    const workbook: Workbook = Workbook.create();
    const sheet: Worksheet = workbook.activeSheet;
    sheet.name = 'Budget';
    sheet.isGridLinesVisible = false;
    [19.86, 14.38, 12.98, 25, 8.82].forEach((width: number, index: number): void => {
        sheet.setColumnWidth(index + 1, width);
    });
    for (let row: number = 1; row <= 18; row++) {
        sheet.setRowHeight(row, 20.2);
    }
    sheet.setRowHeight(9, 53);
    const headerStyle: CellStyle = {
        font: { bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'D9E1F2' } },
        alignment: { horizontal: 'left', vertical: 'center' }
    };
    applyExpenseStyle(sheet, ['A10'], headerStyle);
    applyExpenseStyle(sheet, ['B10', 'C10', 'D10'], {
        ...headerStyle,
        alignment: { horizontal: 'right', vertical: 'center' }
    });
    applyExpenseStyle(sheet, ['A11', 'A12', 'A13', 'A14', 'A15', 'A16', 'A17'], {
        alignment: { vertical: 'center' }
    });
    for (let row: number = 11; row <= 17; row++) {
        for (let column: number = 1; column <= 4; column++) {
            sheet.cell(row, column).style = {
                border: { bottom: { style: BorderStyle.Thin, color: { rgb: 'BFBFBF' } } }
            };
        }
    }
    applyExpenseStyle(sheet, ['A18', 'B18', 'C18', 'D18'], {
        font: { bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '8EA9DB' } },
        alignment: { vertical: 'center' }
    });
    sheet.cell('A10').value = 'Category';
    sheet.cell('B10').value = 'Expected cost';
    sheet.cell('C10').value = 'Actual Cost';
    sheet.cell('D10').value = 'Difference';
    for (let index: number = 0; index < categories.length; index++) {
        const row: number = index + 11;
        sheet.cell(row, 1).value = categories[index];
        sheet.cell(row, 2).number = expectedCosts[index];
        sheet.cell(row, 3).number = actualCosts[index];
        sheet.cell(row, 4).formula = `=IF(C${row}>B${row},C${row}-B${row},B${row}-C${row})`;
        sheet.cell(row, 2).numberFormat = '$#,###';
        sheet.cell(row, 3).numberFormat = '$#,###';
        sheet.cell(row, 4).numberFormat = '$#,###';
    }
    sheet.cell('A18').value = 'Total';
    sheet.cell('B18').formula = '=SUM(B11:B17)';
    sheet.cell('C18').formula = '=SUM(C11:C17)';
    sheet.cell('D18').formula = '=IF(C18>B18,C18-B18,B18-C18)';
    sheet.cell('D11').numberFormat = '[Red]($#,###)';
    sheet.cell('D12').numberFormat = '[Red]($#,###)';
    sheet.cell('D14').numberFormat = '[Red]($#,###)';
    sheet.cell('A18').numberFormat = '$#,###';
    sheet.cell('B18').numberFormat = '$#,###';
    sheet.cell('C18').numberFormat = '$#,###';
    sheet.cell('D18').numberFormat = '[Red]($#,###)';
    const chart = sheet.addChart(ChartType.Pie, 1, 1, 360, 190, 'Budget!$A$11:$B$17');
    chart.isSeriesInRows = false;
    chart.chartTitle = 'Event Expenses';
    chart.hasTitle = true;
    chart.chartTitleArea.bold = true;
    chart.chartTitleArea.size = 16;
    chart.chartArea.line.color = undefined;
    chart.chartArea.line.weightPt = undefined;
    return workbook;
}

export async function generateExpenseReport(): Promise<void> {
    const bytes: Uint8Array = await createExpenseReportWorkbook().save();
    downloadWorkbookBytes(bytes, 'ExpenseReport.xlsx');
}
