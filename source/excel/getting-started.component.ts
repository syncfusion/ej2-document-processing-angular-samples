import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { Border, BorderStyle, Workbook } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './getting-started.html',
    standalone: true,
})
export class GettingStartedExcelComponent implements AfterViewInit {
    ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#gettingstartedbtn');
        button.element.onclick = (): void => {
            void this.generateGettingStarted().catch((error: unknown): void => {
                console.error('Getting Started Excel sample failed', error);
            });
        };
    }

    private async generateGettingStarted(): Promise<void> {
        const imageBytes = await this.fetchImageBytes('https://document.syncfusion.com/content/excel-resources/AdventureCycle.jpg');
        const workbook = Workbook.create();
        const sheet = workbook.activeSheet;
        const accent = '0070C0';
        const lightBand = 'DEEAF6';
        const grayText = '595959';
        sheet.isGridLinesVisible = false;
        for (let column = 1; column <= 4; column++) {
            sheet.setColumnWidth(column, 30);
        }
        sheet.setRowHeight(2, 40);
        sheet.setRowHeight(9, 24);
        sheet.range('A2:D2').merge();
        sheet.cell('A2').value = 'EXPENSE REPORT';
        sheet.cell('A2').style = {
            font: { name: 'Verdana', bold: true, size: 28, color: { rgb: accent } },
            alignment: { horizontal: 'center', vertical: 'center' }
        };
        sheet.addImage(imageBytes, 4, 3, 223, 72);
        sheet.cell('A4').value = 'Employee';
        sheet.cell('B4').value = 'Roger Federer';
        sheet.cell('A5').value = 'Department';
        sheet.cell('B5').value = 'Administration';
        for (let row = 4; row <= 7; row++) {
            for (let column = 1; column <= 2; column++) {
                sheet.cell(row, column).style = {
                    font: { name: 'Verdana', bold: column === 1, size: 11, color: { rgb: column === 1 ? grayText : '404040' } },
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: lightBand } },
                    alignment: { horizontal: column === 1 ? 'left' : 'right', vertical: 'center' }
                };
            }
        }
        sheet.cell('A6').value = 'Week Ending';
        sheet.cell('B6').dateTime = new Date(2012, 9, 20);
        sheet.cell('B6').numberFormat = 'm/d/yyyy';
        sheet.cell('A7').value = 'Mileage Rate';
        sheet.cell('B7').number = 0.70;
        sheet.cell('B7').numberFormat = '$#,##0.00';
        for (let row = 9; row <= 20; row++) {
            for (let column = 1; column <= 4; column++) {
                const banded = row > 9 && (row - 9) % 2 === 0;
                sheet.cell(row, column).style = {
                    font: { name: 'Verdana', size: 11, color: { rgb: grayText } },
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: banded ? 'F2F7FC' : 'FFFFFF' } },
                    border: this.boxBorder(),
                    alignment: { horizontal: column === 1 ? 'left' : 'right', vertical: 'center' }
                };
            }
        }
        ['Expenses', 'Day 1', 'Day 2', 'Day 3'].forEach((value, index) => sheet.cell(9, index + 1).value = value);
        for (let column = 1; column <= 4; column++) {
            sheet.cell(9, column).style = {
                font: { name: 'Verdana', bold: true, size: 11, color: { rgb: 'FFFFFF' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: accent } },
                border: this.boxBorder(),
                alignment: { horizontal: column === 1 ? 'left' : 'right', vertical: 'center' }
            };
        }
        ['Miles Driven', 'Miles Reimbursement', 'Parking and Tolls', 'Auto Rental', 'Lodging', 'Breakfast', 'Lunch', 'Dinner', 'Snacks', 'Others', 'Total']
            .forEach((value, index) => sheet.cell(10 + index, 1).value = value);
        const days = [[100, 0, 0, 0, 9, 12, 13, 9.5, 0], [145, 15, 0, 45, 9, 12, 15, 7, 0], [113, 17, 8, 45, 7, 11, 16, 7, 5]];
        days.forEach((values, dayIndex) => {
            const column = dayIndex + 2;
            const letter = String.fromCharCode(64 + column);
            sheet.cell(10, column).number = values[0];
            sheet.cell(11, column).formula = `=(B7*${letter}10)`;
            for (let index = 1; index < values.length; index++) {
                sheet.cell(11 + index, column).number = values[index];
            }
            sheet.cell(20, column).formula = `=SUM(${letter}11:${letter}19)`;
            for (let row = 11; row <= 20; row++) {
                sheet.cell(row, column).numberFormat = '$#,##0.00';
            }
        });
        for (let column = 1; column <= 4; column++) {
            sheet.cell(20, column).style = {
                font: { name: 'Verdana', bold: true, size: 11, color: { rgb: 'FFFFFF' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: accent } },
                border: {
                    left: { style: BorderStyle.Thin, color: { rgb: accent } },
                    right: { style: BorderStyle.Thin, color: { rgb: accent } },
                    top: { style: BorderStyle.Medium, color: { rgb: accent } },
                    bottom: { style: BorderStyle.Medium, color: { rgb: accent } }
                },
                alignment: { horizontal: column === 1 ? 'left' : 'right', vertical: 'center' }
            };
        }
        await this.saveWorkbook(workbook, 'GettingStarted.xlsx');
    }

    private async fetchImageBytes(url: string): Promise<Uint8Array> {
        try {
            const response = await fetch(url, { cache: 'no-cache' });
            if (!response.ok) {
                return undefined;
            }
            return new Uint8Array(await response.arrayBuffer());
        } catch {
            return undefined;
        }
    }

    private thinEdge(): Border['left'] {
        return { style: BorderStyle.Thin, color: { rgb: 'B4C6E7' } };
    }

    private boxBorder(): Border {
        return { left: this.thinEdge(), right: this.thinEdge(), top: this.thinEdge(), bottom: this.thinEdge() };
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
