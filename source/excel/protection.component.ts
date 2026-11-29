import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { Workbook } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './protection.html',
    standalone: true,
})
export class ProtectionExcelComponent implements AfterViewInit {
    protectionType: 'sheet' | 'workbook' = 'sheet';

    ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#protectbtn');
        button.element.onclick = (): void => {
            void this.generateProtection(this.protectionType).catch((error: unknown): void => {
                console.error('Protection Excel sample failed', error);
            });
        };
    }

    onProtectionTypeChange(type: 'sheet' | 'workbook'): void {
        this.protectionType = type;
    }

    private async generateProtection(type: 'sheet' | 'workbook'): Promise<void> {
        const password = 'syncfusion';
        const workbook = Workbook.create();
        const sheet = workbook.activeSheet;
        if (type === 'workbook') {
            sheet.cell('A1').value = 'Protected Workbook';
            sheet.cell('A1').style = { font: { bold: true, size: 14 } };
            sheet.cell('A3').value = `This workbook's structure is protected with the password "${password}".`;
            sheet.cell('A4').value = 'Sheets cannot be inserted, deleted, renamed, hidden, or moved.';
            sheet.cell('A5').value = 'To unprotect it in Excel: Review > Protect Workbook, then enter the password.';
            sheet.cell('A7').value = 'Cell contents stay editable - only the workbook structure is locked.';
            workbook.protect(password, { lockStructure: true, lockWindows: true });
            sheet.setColumnWidth(1, 72);
            await this.saveWorkbook(workbook, 'WorkbookProtection.xlsx');
            return;
        }
        sheet.cell('A1').value = 'Protected Sheet';
        sheet.cell('A1').style = { font: { bold: true, size: 14 } };
        sheet.cell('A3').value = `This worksheet is protected with the password "${password}".`;
        sheet.cell('A4').value = 'To unprotect it in Excel: Review > Unprotect Sheet, then enter the password.';
        sheet.cell('A6').value = 'Locked cell (cannot be edited while protection is on)';
        sheet.cell('A6').style = { protection: { locked: true } };
        sheet.cell('A7').value = 'Unlocked cell (open for input while protection is on)';
        sheet.cell('B7').style = { protection: { locked: false } };
        sheet.protect(password, { allowsSelectLockedCells: true, allowsSelectUnlockedCells: true, allowsFormatCells: true });
        sheet.setColumnWidth(1, 55);
        sheet.setColumnWidth(2, 16);
        await this.saveWorkbook(workbook, 'SheetProtection.xlsx');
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
