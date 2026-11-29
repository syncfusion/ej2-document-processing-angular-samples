import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { BorderStyle, Workbook } from '@syncfusion/ej2-xlsx';
import type { Border, CellStyle, Worksheet } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './format-cells.html',
    standalone: true,
})
export class FormatCellsExcelComponent implements AfterViewInit {
    ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#formatcellsbtn');
        button.element.onclick = (): void => {
            const errorMessage: HTMLElement | null = document.getElementById('formatcells-error');
            if (errorMessage) {
                errorMessage.style.display = 'none';
                errorMessage.textContent = '';
            }
            void generateFormatCells().catch((error: unknown): void => {
                if (errorMessage) {
                    errorMessage.textContent = error instanceof Error ? error.message : 'Unable to generate the Excel workbook.';
                    errorMessage.style.display = 'inline';
                }
                console.error('Format Cells Excel sample failed', error);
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

const EMPLOYEE_IMAGE_URL: string = 'https://document.syncfusion.com/content/excel-resources/EMPID1.png';

type BorderEdge = Border['left'];

async function fetchEmployeeImageBytes(): Promise<Uint8Array> {
    const response: Response = await fetch(EMPLOYEE_IMAGE_URL, { cache: 'no-cache' });
    if (!response.ok) {
        throw new Error(`Failed to load employee image: ${response.status} ${response.statusText}`);
    }
    return new Uint8Array(await response.arrayBuffer());
}

function mediumEmployeeEdge(): BorderEdge {
    return { style: BorderStyle.Medium, color: { rgb: '000000' } };
}

function employeeBoxBorder(): Border {
    return {
        left: mediumEmployeeEdge(),
        right: mediumEmployeeEdge(),
        top: mediumEmployeeEdge(),
        bottom: mediumEmployeeEdge()
    };
}

export function createFormatCellsWorkbook(imageBytes: Uint8Array): Workbook {
    const workbook: Workbook = Workbook.create();
    const sheet: Worksheet = workbook.activeSheet;
    sheet.isGridLinesVisible = false;
    sheet.setColumnWidth(1, 2.29);
    sheet.setColumnWidth(2, 1);
    sheet.setColumnWidth(3, 1);
    sheet.setColumnWidth(4, 15);
    sheet.setColumnWidth(5, 5);
    sheet.setColumnWidth(8, 25);
    sheet.setColumnWidth(10, 2.29);
    sheet.setRowHeight(3, 30);
    sheet.setRowHeight(27, 66);
    for (let row: number = 9; row <= 29; row++) {
        for (let column: number = 2; column <= 9; column++) {
            sheet.cell(row, column).style = {
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'C6D7EF' } }
            };
        }
    }
    for (let row: number = 7; row <= 30; row++) {
        sheet.cell(row, 1).style = {
            fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '395D94' } }
        };
        sheet.cell(row, 10).style = {
            fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '395D94' } }
        };
    }
    for (let column: number = 1; column <= 10; column++) {
        sheet.cell(30, column).style = {
            fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '395D94' } }
        };
    }
    sheet.range('D3:F3').merge();
    sheet.cell('D3').text = 'Employee Report';
    sheet.cell('D3').style = {
        alignment: { horizontal: 'center', vertical: 'center' },
        font: { name: 'Arial', bold: true, italic: true, size: 16, color: { rgb: '822E1B' }, underline: 'double' }
    };
    const titleFont = workbook.createFont();
    titleFont.name = 'Arial';
    titleFont.size = 16;
    titleFont.bold = true;
    titleFont.italic = true;
    titleFont.color = { rgb: '822E1B' };
    titleFont.underline = 'double';
    sheet.cell('D3').richText.characters(0, 14).font = titleFont;
    sheet.range('B7:J8').merge();
    sheet.cell('B7').text = 'Antony Jose';
    sheet.cell('B7').style = {
        font: { name: 'Arial', size: 12, bold: true, color: { rgb: 'FFFFFF' } },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '395D94' } },
        alignment: { horizontal: 'left', vertical: 'center', indent: 6, readingOrder: 1 }
    };
    sheet.range('C10:D17').merge();
    sheet.addImage(imageBytes, 10, 3, 90, 120);
    const reportCellStyle: CellStyle = {
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'C6D7EF' } }
    };
    const labels: string[] = ['Name', 'Title', 'Birth Date', 'Hire date', 'Home phone', 'Extension', 'Home address', 'Salary'];
    const values: string[] = ['Antony Jose', 'Sales Manager', '', '', '(206) 555-3412', '', '722 Moss Bay Blvd', ''];
    for (let index: number = 0; index < labels.length; index++) {
        const row: number = 10 + index * 2;
        sheet.cell(row, 6).text = labels[index];
        sheet.cell(row, 8).text = values[index];
        sheet.cell(row, 6).style = {
            font: { name: 'Arial', size: 10, bold: true, color: { rgb: '404040' } },
            alignment: { horizontal: 'right', vertical: 'center' },
            ...reportCellStyle
        };
        sheet.cell(row, 8).style = {
            ...reportCellStyle,
            alignment: { horizontal: 'left', vertical: 'center' },
            border: employeeBoxBorder()
        };
    }
    sheet.cell('H20').number = 3355;
    sheet.cell('H14').text = '03/08/1963';
    sheet.cell('H16').text = '04/01/1992';
    sheet.cell('H24').text = '$5,000';
    sheet.range('F27:H28').merge();
    sheet.cell('F27').text = 'Antony Jose graduated from St. Andrews University, Scotland, with a BSC degree in 1976. Upon joining the company as a sales representative in 1992, he spent 6 months in an orientation program at the Seattle office and then returned to his permanent post in London. He was promoted to sales manager in March 1993.';
    sheet.cell('F27').style = {
        font: { name: 'Arial', size: 9, color: { rgb: '404040' } },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'E7EBF7' } },
        alignment: { horizontal: 'left', vertical: 'center', wrapText: true }
    };
    return workbook;
}

export async function generateFormatCells(): Promise<void> {
    const imageBytes: Uint8Array = await fetchEmployeeImageBytes();
    const bytes: Uint8Array = await createFormatCellsWorkbook(imageBytes).save();
    downloadWorkbookBytes(bytes, 'FormatCells.xlsx');
}
