import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { BorderStyle, Workbook } from '@syncfusion/ej2-xlsx';
import type { Border, ConditionalFormat, Worksheet } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './attendance-tracker.html',
    standalone: true,
})
export class AttendanceTrackerExcelComponent implements AfterViewInit {
    ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#attendancetrackerbtn');
        button.element.onclick = (): void => {
            const errorMessage: HTMLElement | null = document.getElementById('attendancetracker-error');
            if (errorMessage) {
                errorMessage.style.display = 'none';
                errorMessage.textContent = '';
            }
            void generateAttendanceTracker().catch((error: unknown): void => {
                if (errorMessage) {
                    errorMessage.textContent = error instanceof Error ? error.message : 'Unable to generate the Excel workbook.';
                    errorMessage.style.display = 'inline';
                }
                console.error('Attendance Tracker Excel sample failed', error);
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

function columnName(column: number): string {
    let name: string = '';
    while (column > 0) {
        const remainder: number = (column - 1) % 26;
        name = String.fromCharCode(65 + remainder) + name;
        column = Math.floor((column - 1) / 26);
    }
    return name;
}

type BorderEdge = Border['left'];

function borderEdge(color: string): BorderEdge {
    return { style: BorderStyle.Medium, color: { rgb: color } };
}

function cellBorder(color: string): Border {
    const edge: BorderEdge = borderEdge(color);
    return { left: edge, right: edge, top: edge, bottom: edge };
}

function addAttendanceStatusRule(sheet: Worksheet, status: string, color: string): void {
    const rule: ConditionalFormat = sheet.conditionalFormats.add('H2:AL31');
    rule.type = 'cellIs';
    rule.operator = 'equal';
    rule.firstFormula = `"${status}"`;
    rule.format = { fill: { type: 'pattern', patternType: 'solid', bgColor: { rgb: color } } };
}

function addAttendanceDataBar(sheet: Worksheet, address: string, color: string): void {
    const rule: ConditionalFormat = sheet.conditionalFormats.add(address);
    rule.type = 'dataBar';
    if (rule.dataBar) {
        rule.dataBar.minPoint = { type: 'lowestValue' };
        rule.dataBar.maxPoint = { type: 'highestValue' };
        rule.dataBar.barColor = { rgb: color };
    }
}

export function createAttendanceTrackerWorkbook(): Workbook {
    const employeeNames: string[] = [
        'Maria Anders', 'Ana Trujillo', 'Antonio Moreno', 'Thomas Hardy', 'Christina Berglund',
        'Hanna Moos', 'Frederique Citeaux', 'Martin Sommer', 'Laurence Lebihan', 'Elizabeth Lincoln',
        'Victoria Ashworth', 'Patricio Simpson', 'Francisco Chang', 'Yang Wang', 'Pedro Afonso',
        'Elizabeth Brown', 'Steve Rogers', 'Ann Devon', 'Philip Cramer', 'Daniel Tonini',
        'Annette Roulet', 'John Smith', 'Maria Larsson', 'Howard Stark', 'Peter Franken',
        'Aria Cruz', 'Philip Gary', 'Fran Willamson', 'Howard Snyde', 'Mario Pontes'
    ];
    const supervisors: string[] = ['Mary Saveley', 'Liz Nixon', 'Liu Wong', 'Michael Holz'];
    const dayStatuses: string[] = ['P', 'L', 'P', 'A', 'P'];
    const workbook: Workbook = Workbook.create();
    const sheet: Worksheet = workbook.activeSheet;
    const now: Date = new Date();
    sheet.name = `${now.toLocaleString('en-US', { month: 'short' })}-${now.getFullYear()}`;
    for (let column: number = 1; column <= 38; column++) {
        sheet.setColumnWidth(column, column <= 2 ? 20 : column <= 7 ? 16 : 4);
    }
    for (let row: number = 1; row <= 31; row++) {
        sheet.setRowHeight(row, row === 1 ? 24 : 20);
    }
    const headers: string[] = [
        'Employee Name', 'Supervisor', 'Present Count', 'Leave Count',
        'Absent Count', 'Unplanned %', 'Planned %'
    ];
    for (let column: number = 1; column <= 38; column++) {
        const cell = sheet.cell(1, column);
        if (column <= headers.length) {
            cell.value = headers[column - 1];
        } else if (column === 8) {
            cell.dateTime = new Date(2019, 0, 1);
        } else {
            cell.formula = `=${columnName(column - 1)}1+1`;
        }
        cell.style = {
            font: { bold: true, size: 12, color: { rgb: 'FFFFFF' } },
            fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '3A3838' } },
            border: cellBorder('D3D3D3'),
            alignment: {
                horizontal: column <= 2 ? 'left' : column <= 7 ? 'left' : 'center',
                vertical: 'center',
                indent: column <= 7 ? 1 : 0
            }
        };
        if (column >= 8) {
            cell.numberFormat = 'd';
        }
    }
    const randomItem = (items: string[]): string => items[Math.floor(Math.random() * items.length)];
    for (let employeeIndex: number = 0; employeeIndex < employeeNames.length; employeeIndex++) {
        const row: number = employeeIndex + 2;
        sheet.cell(row, 1).value = employeeNames[employeeIndex];
        sheet.cell(row, 2).value = randomItem(supervisors);
        for (let day: number = 1; day <= 31; day++) {
            const date: Date = new Date(2019, 0, day);
            const status: string = date.getDay() === 0 || date.getDay() === 6 ? 'WE' : randomItem(dayStatuses);
            sheet.cell(row, day + 7).value = status;
        }
        sheet.cell(row, 3).formula = `=COUNTIF(H${row}:AL${row},"P")`;
        sheet.cell(row, 4).formula = `=COUNTIF(H${row}:AL${row},"L")`;
        sheet.cell(row, 5).formula = `=COUNTIF(H${row}:AL${row},"A")`;
        sheet.cell(row, 6).formula = `=E${row}/(C${row}+D${row}+E${row})`;
        sheet.cell(row, 7).formula = `=D${row}/(C${row}+D${row}+E${row})`;
        for (let column: number = 1; column <= 38; column++) {
            sheet.cell(row, column).style = {
                font: { bold: true, size: 12, color: { rgb: '404040' } },
                border: column <= 7 ? cellBorder('D3D3D3') : cellBorder('FFFFFF'),
                alignment: {
                    horizontal: column <= 2 ? 'left' : 'center',
                    vertical: 'center',
                    indent: column <= 2 ? 1 : 0
                }
            };
        }
        sheet.cell(row, 6).numberFormat = '.00 %';
        sheet.cell(row, 7).numberFormat = '.00 %';
    }
    const validation = sheet.dataValidations.add('H2:AL31');
    validation.type = 'list';
    validation.listValues = ['P', 'A', 'L', 'WE'];
    addAttendanceStatusRule(sheet, 'L', 'FDA75C');
    addAttendanceStatusRule(sheet, 'A', 'FF697C');
    addAttendanceStatusRule(sheet, 'P', '43E979');
    addAttendanceStatusRule(sheet, 'WE', 'F0F0F0');
    addAttendanceDataBar(sheet, 'C2:C31', '3DF28E');
    addAttendanceDataBar(sheet, 'D2:D31', 'F24717');
    addAttendanceDataBar(sheet, 'E2:E31', 'FF0A45');
    addAttendanceDataBar(sheet, 'F2:F31', '8E8E8E');
    addAttendanceDataBar(sheet, 'G2:G31', '3888FE');
    return workbook;
}

export async function generateAttendanceTracker(): Promise<void> {
    const bytes: Uint8Array = await createAttendanceTrackerWorkbook().save();
    downloadWorkbookBytes(bytes, 'AttendanceTracker.xlsx');
}
