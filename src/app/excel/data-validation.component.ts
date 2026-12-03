import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { BorderStyle, Workbook } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './data-validation.html',
    standalone: true,
})
export class DataValidationExcelComponent implements AfterViewInit {
    ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#datavalidationbtn');
        button.element.onclick = (): void => {
            void this.generateDataValidation().catch((error: unknown): void => {
                console.error('Data Validation Excel sample failed', error);
            });
        };
    }

    private async generateDataValidation(): Promise<void> {
        const workbook = Workbook.create();
        const sheet = workbook.activeSheet;
        sheet.range('B2:C2').merge();
        sheet.cell('B2').value = 'Simple Data validation';
        sheet.cell('B5').value = 'Validation criteria';
        sheet.cell('C5').value = 'Validation';
        sheet.cell('B2').style = { font: { bold: true, size: 16 }, alignment: { horizontal: 'center' } };
        sheet.cell('B5').style = { font: { bold: true } };
        sheet.cell('C5').style = { font: { bold: true } };
        ['C7', 'C9', 'C11', 'C13', 'C15'].forEach(address => sheet.cell(address).style = {
            border: {
                left: { style: BorderStyle.Medium },
                right: { style: BorderStyle.Medium },
                top: { style: BorderStyle.Medium },
                bottom: { style: BorderStyle.Medium }
            }
        });

        const validations: Array<{
            cell: string;
            label: string;
            type: 'list' | 'whole' | 'date' | 'textLength' | 'time';
            first: string;
            second?: string;
            error: string;
            prompt: string;
        }> = [
            { cell: 'C7', label: 'Select an item from the validation list', type: 'list', first: '"PDF,XlsIO,DocIO"', error: 'Select PDF, XlsIO, or DocIO from the dropdown list.', prompt: 'Select an item from the validation list.' },
            { cell: 'C9', label: 'Enter a Number to validate', type: 'whole', first: '0', second: '10', error: 'Enter Value between 0 to 10', prompt: 'Data Validation using Condition for Numbers' },
            { cell: 'C11', label: 'Enter the Date to validate', type: 'date', first: '37751', second: '38117', error: 'Enter Value between 5/10/2003 to 5/10/2004', prompt: 'Data Validation using Condition for Date' },
            { cell: 'C13', label: 'Enter the Text to validate', type: 'textLength', first: '1', second: '6', error: 'Retype text length to 6 character', prompt: 'Data Validation using Condition for TextLength' },
            { cell: 'C15', label: 'Enter the Time to validate', type: 'time', first: '0.4166666667', second: '0.5', error: 'Enter the Correct time between 10 to 12', prompt: 'Data Validation using Condition for Time' }
        ];
        validations.forEach(item => {
            const validation = sheet.dataValidations.add(item.cell);
            sheet.cell(item.cell.replace('C', 'B')).value = item.label;
            validation.type = item.type;
            if (item.type !== 'list') {
                validation.operator = 'between';
            }
            validation.firstFormula = item.first;
            validation.secondFormula = item.second;
            validation.showErrorMessage = true;
            validation.errorTitle = 'ERROR';
            validation.error = item.error;
            validation.prompt = item.prompt;
            validation.showInputMessage = true;
            if (item.type === 'list') {
                validation.showListDropdown = true;
                validation.allowBlank = false;
            }
        });
        sheet.setColumnWidth(2, 44);
        sheet.setColumnWidth(3, 20);
        for (let row = 2; row <= 15; row++) {
            sheet.setRowHeight(row, 22);
        }
        sheet.setRowHeight(2, 30);
        await this.saveWorkbook(workbook, 'DataValidation.xlsx');
    }

    private async saveWorkbook(workbook: Workbook, fileName: string): Promise<void> {
        const bytes = await workbook.save();
        const blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = fileName;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    }
}
