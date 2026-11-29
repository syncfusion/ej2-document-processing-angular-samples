import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { Workbook } from '@syncfusion/ej2-xlsx';
import type { Worksheet } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './formulas.html',
    standalone: true,
})
export class FormulasExcelComponent implements AfterViewInit {
    ngAfterViewInit(): void {
        // Read Formula: shows the formula string and its calculated value.
        const readButton: Button = new Button();
        readButton.appendTo('#readformula');
        readButton.element.onclick = (): void => {
            const result = readFormula();
            const computedValue: HTMLElement | null = document.getElementById('computedvalue');
            const formulaString: HTMLElement | null = document.getElementById('formulastring');
            if (computedValue) {
                computedValue.textContent = result.computedValue;
            }
            if (formulaString) {
                formulaString.textContent = result.formulaString;
            }
        };

        // Write Formula: downloads a workbook that contains several formulas.
        const writeButton: Button = new Button();
        writeButton.appendTo('#writeformula');
        writeButton.element.onclick = (): void => {
            const status: HTMLElement | null = document.getElementById('formulaStatus');
            writeButton.disabled = true;
            generateFormulas().then((): void => {
            }).catch((error: unknown): void => {
                if (status) {
                    status.textContent = error instanceof Error ? error.message : 'Unable to generate the workbook.';
                }
            }).then((): void => {
                writeButton.disabled = false;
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

export function readFormula(): { computedValue: string; formulaString: string } {
    const firstValue: number = 10;
    const secondValue: number = 10;
    return { computedValue: String(firstValue + secondValue), formulaString: '=A1+B1' };
}

export function createFormulasWorkbook(): Workbook {
    const workbook: Workbook = Workbook.create();
    const sheet: Worksheet = workbook.activeSheet;
    for (let row: number = 1; row <= 15; row++) {
        for (let column: number = 1; column <= 5; column++) {
            sheet.cell(row, column).style = { font: { name: 'Tahoma' } };
        }
    }
    sheet.range('B1:E1').merge();
    sheet.cell('B1').text = 'Excel formula support';
    sheet.cell('B1').style = { font: { name: 'Tahoma', bold: true, size: 14 } };
    sheet.cell('A2').text = 'Array formulas';
    sheet.cell('A2').style = { font: { name: 'Tahoma', bold: true, size: 14 } };
    [10, 20, 30, 40].forEach((value: number, index: number): void => {
        sheet.cell(2, index + 2).number = value;
        sheet.cell(3, index + 2).formula = `${String.fromCharCode(66 + index)}2+100`;
    });
    sheet.cell('A5').text = 'Formula';
    sheet.cell('B5').text = 'Result';
    sheet.cell('A5').style = { font: { name: 'Tahoma', bold: true, size: 14 } };
    sheet.cell('B5').style = { font: { name: 'Tahoma', bold: true, size: 14 } };
    sheet.cell('A7').text = 'ABS(ABS(-B3))';
    sheet.cell('B7').formula = 'ABS(ABS(-B3))';
    sheet.cell('C7').number = 10;
    sheet.cell('A9').text = 'SUM(B3,C3)';
    sheet.cell('B9').formula = 'SUM(B3,C3)';
    sheet.cell('C9').number = 10;
    sheet.cell('A11').text = 'MIN({10,20,30;5,15,35;6,16,36})';
    sheet.cell('B11').formula = 'MIN({10,20,30;5,15,35;6,16,36})';
    sheet.cell('A13').text = 'LOOKUP(B3,B3:E8)';
    sheet.cell('B13').formula = 'LOOKUP(B3,B3:E3)';
    sheet.cell('A15').text = 'C7+C9';
    sheet.cell('B15').formula = 'C7+C9';
    sheet.setColumnWidth(1, 45);
    return workbook;
}

export async function generateFormulas(): Promise<void> {
    const bytes: Uint8Array = await createFormulasWorkbook().save();
    downloadWorkbookBytes(bytes, 'Formulas.xlsx');
}
