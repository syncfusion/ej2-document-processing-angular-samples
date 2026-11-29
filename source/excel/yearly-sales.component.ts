import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { BorderStyle, Workbook, ChartFillType, ChartType, LegendPosition, TickMarkType } from '@syncfusion/ej2-xlsx';
import type { Border, CellStyle, Chart, Worksheet } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './yearly-sales.html',
    standalone: true,
})
export class YearlySalesExcelComponent implements AfterViewInit {
    ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#yearlysalesbtn');
        button.element.onclick = (): void => {
            const errorMessage: HTMLElement | null = document.getElementById('yearlysales-error');
            if (errorMessage) {
                errorMessage.style.display = 'none';
                errorMessage.textContent = '';
            }
            void generateYearlySales().catch((error: unknown): void => {
                if (errorMessage) {
                    errorMessage.textContent = error instanceof Error ? error.message : 'Unable to generate the Excel workbook.';
                    errorMessage.style.display = 'inline';
                }
                console.error('Yearly Sales Excel sample failed', error);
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

type BorderEdge = Border['left'];

const SALES_MONTHS: string[] = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'June', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const INTERNET_SALES: number[] = [226170, 212259, 181079, 188809, 198195, 235524, 185786, 196745, 164897, 175673, 212896, 325634];
const RESELLER_SALES: number[] = [170234, 189456, 168795, 143567, 163567, 163546, 143787, 149898, 153784, 164289, 172453, 223430];
const UNIT_PRICES: number[] = [202, 204, 191, 223, 203, 185, 198, 196, 220, 218, 299, 185];
const CUSTOMERS: number[] = [1861, 1522, 1410, 1488, 1781, 2155, 1657, 1767, 1448, 1556, 1928, 2956];
const KPI_COLORS: string[] = ['9BC2E6', 'F4B084', 'FFD966', 'A9D08E'];
const YEARLY_SALES_CHART_WIDTHS: number[] = [3.44, 11, 11, 0.92, 11, 11, 3.44];

function yearlySalesColumnWidthInPoints(widthChars: number): number {
    const widthPixels: number = Math.floor(((256 * widthChars + Math.floor(128 / 7)) / 256) * 7);
    return widthPixels * 0.75;
}

function styleYearlySalesCells(sheet: Worksheet, addresses: string[], style: CellStyle): void {
    for (const address of addresses) {
        sheet.cell(address).style = style;
    }
}

function applySalesCardStyle(sheet: Worksheet, addresses: string[], color: string, label: boolean, numberFormat?: string): void {
    const edge: BorderEdge = { style: BorderStyle.Thin, color: { rgb: 'BFBFBF' } };
    const border: Border = {
        left: edge,
        right: edge,
        ...(label ? { bottom: edge } : { top: edge })
    };
    const style: CellStyle = {
        font: label ? { color: { rgb: '7F7F7F' } } : { size: 18, bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: color } },
        alignment: { horizontal: 'center', vertical: 'center' },
        border
    };
    styleYearlySalesCells(sheet, addresses, style);
    if (numberFormat) {
        for (const address of addresses) {
            sheet.cell(address).numberFormat = numberFormat;
        }
    }
}

function addMonthlySalesChart(sheet: Worksheet, type: string, startRow: number, endRow: number, dataRange: string): Chart {
    const chartWidth: number = YEARLY_SALES_CHART_WIDTHS.reduce((width: number, columnWidth: number): number => {
        return width + yearlySalesColumnWidthInPoints(columnWidth);
    }, 0);
    return sheet.addChart(type, startRow, 1, chartWidth, (endRow - startRow - 2) * 15, dataRange);
}

function populateSalesDataSheet(dataSheet: Worksheet): void {
    dataSheet.setColumnWidth(2, 23);
    dataSheet.setColumnWidth(3, 23);
    dataSheet.setColumnWidth(4, 10);
    dataSheet.setColumnWidth(5, 10);
    const headers: string[] = ['Months', 'Internet Sales Amount', 'Reseller Sales Amount', 'Unit Price', 'Customers'];
    for (let column: number = 1; column <= headers.length; column++) {
        dataSheet.cell(1, column).value = headers[column - 1];
    }
    for (let index: number = 0; index < SALES_MONTHS.length; index++) {
        const row: number = index + 2;
        dataSheet.cell(row, 1).value = SALES_MONTHS[index];
        dataSheet.cell(row, 2).number = INTERNET_SALES[index];
        dataSheet.cell(row, 3).number = RESELLER_SALES[index];
        dataSheet.cell(row, 4).number = UNIT_PRICES[index];
        dataSheet.cell(row, 5).number = CUSTOMERS[index];
    }
    dataSheet.cell('A14').value = 'Total';
    dataSheet.cell('B14').formula = '=SUM(B2:B13)';
    dataSheet.cell('C14').formula = '=SUM(C2:C13)';
    dataSheet.cell('D14').formula = '=AVERAGE(D2:D13)';
    dataSheet.cell('E14').formula = '=SUM(E2:E13)';
    dataSheet.cell('B17').value = '2018 Sales';
    dataSheet.cell('C17').number = 3845634;
    dataSheet.cell('B18').value = '2018 Sales';
    dataSheet.cell('C18').formula = '=B14+C14';
    dataSheet.cell('B19').value = 'Gain %';
    dataSheet.cell('C19').formula = '=(C18-C17)/10000000';
    dataSheet.cell('C19').numberFormat = '0.00%';
    dataSheet.cell('C17').numberFormat = '_($ #,##0.00';
    dataSheet.cell('C18').numberFormat = '_($ #,##0.00';
    for (let row: number = 2; row <= 14; row++) {
        for (let column: number = 2; column <= 4; column++) {
            dataSheet.cell(row, column).numberFormat = '_($ #,##0.00';
        }
    }
    const headerStyle: CellStyle = {
        font: { bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'C6E0B4' } }
    };
    styleYearlySalesCells(dataSheet, ['A1', 'B1', 'C1', 'D1', 'E1', 'A14', 'B14', 'C14', 'D14', 'E14'], headerStyle);
}

function addYearlySalesDashboardCards(sheet: Worksheet): void {
    ['B14:C14', 'B15:C15', 'B17:C17', 'B18:C18', 'E14:F14', 'E15:F15', 'E17:F17', 'E18:F18'].forEach((range: string): void => {
        sheet.range(range).merge();
    });
    sheet.cell('B14').value = '$ 4.51 M';
    sheet.cell('E14').formula = '=Data!D14';
    sheet.cell('B17').formula = '=Data!C19';
    sheet.cell('E17').formula = '=Data!E14';
    sheet.cell('B15').value = 'Sales Amount';
    sheet.cell('E15').value = 'Average Unit Price';
    sheet.cell('B18').value = 'Gross Profit Margin';
    sheet.cell('E18').value = 'Customer Count';
    applySalesCardStyle(sheet, ['B14', 'C14'], KPI_COLORS[0], false, '$#,##0.00');
    applySalesCardStyle(sheet, ['E14', 'F14'], KPI_COLORS[1], false, '$#,##0.00');
    applySalesCardStyle(sheet, ['B17', 'C17'], KPI_COLORS[2], false, '0.00%');
    applySalesCardStyle(sheet, ['E17', 'F17'], KPI_COLORS[3], false, '#,###');
    applySalesCardStyle(sheet, ['B15', 'C15'], KPI_COLORS[0], true);
    applySalesCardStyle(sheet, ['E15', 'F15'], KPI_COLORS[1], true);
    applySalesCardStyle(sheet, ['B18', 'C18'], KPI_COLORS[2], true);
    applySalesCardStyle(sheet, ['E18', 'F18'], KPI_COLORS[3], true);
}

export function createYearlySalesWorkbook(): Workbook {
    const workbook: Workbook = Workbook.create();
    const sheet: Worksheet = workbook.activeSheet;
    sheet.name = 'Sales Report';
    sheet.isGridLinesVisible = false;
    const dataSheet: Worksheet = workbook.addSheet('Data');
    for (let index: number = 0; index < YEARLY_SALES_CHART_WIDTHS.length; index++) {
        sheet.setColumnWidth(index + 1, YEARLY_SALES_CHART_WIDTHS[index]);
    }
    sheet.setRowHeight(1, 22.5);
    for (let row: number = 2; row <= 32; row++) {
        sheet.setRowHeight(row, 15);
    }
    sheet.setRowHeight(13, 12);
    sheet.setRowHeight(14, 21);
    sheet.setRowHeight(15, 15);
    sheet.setRowHeight(16, 3);
    sheet.setRowHeight(17, 21);
    sheet.setRowHeight(18, 15);
    sheet.setRowHeight(19, 12);
    sheet.range('A1:G1').merge();
    sheet.cell('A1').value = 'Yearly Sales';
    sheet.cell('A1').style = {
        font: { size: 14, bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: KPI_COLORS[0] } },
        alignment: { horizontal: 'center', vertical: 'center' }
    };
    populateSalesDataSheet(dataSheet);
    addYearlySalesDashboardCards(sheet);
    sheet.cell('G30').value = '.';
    const stackedColumnChart: Chart = addMonthlySalesChart(sheet, ChartType.ColumnStacked, 2, 13, 'Data!$A$1:$B$13');
    stackedColumnChart.isSeriesInRows = false;
    stackedColumnChart.chartTitle = 'Internet Sales Amount';
    stackedColumnChart.hasTitle = true;
    stackedColumnChart.chartTitleArea.bold = true;
    stackedColumnChart.chartTitleArea.size = 16;
    stackedColumnChart.hasLegend = true;
    stackedColumnChart.legend.position = LegendPosition.Bottom;
    stackedColumnChart.primaryValueAxis.numberFormat = '$#,###';
    stackedColumnChart.primaryValueAxis.hasMajorGridLines = false;
    stackedColumnChart.primaryCategoryAxis.hasMajorGridLines = false;
    stackedColumnChart.primaryCategoryAxis.majorTickMark = TickMarkType.None;
    stackedColumnChart.primaryCategoryAxis.minorTickMark = TickMarkType.None;
    stackedColumnChart.chartArea.fill.type = ChartFillType.Solid;
    stackedColumnChart.chartArea.fill.foreColor = 'FFFFFF';
    stackedColumnChart.chartArea.line.color = 'FFFFFF';
    stackedColumnChart.series[0].serieFormat.fill.type = ChartFillType.Solid;
    stackedColumnChart.series[0].serieFormat.fill.foreColor = '4472C4';
    stackedColumnChart.series[0].serieFormat.line.color = '4472C4';
    const comparisonChart: Chart = addMonthlySalesChart(sheet, ChartType.Line, 20, 32, 'Data!$A$1:$C$13');
    comparisonChart.isSeriesInRows = false;
    comparisonChart.chartTitle = 'Internet Sales vs Reseller Sales';
    comparisonChart.hasTitle = true;
    comparisonChart.chartTitleArea.bold = true;
    comparisonChart.chartTitleArea.size = 11;
    comparisonChart.chartTitleArea.color = '666666';
    comparisonChart.hasLegend = true;
    comparisonChart.legend.position = LegendPosition.Bottom;
    comparisonChart.legend.textArea.size = 9;
    comparisonChart.legend.textArea.color = '666666';
    comparisonChart.primaryValueAxis.numberFormat = '$#,###';
    comparisonChart.primaryValueAxis.hasMajorGridLines = false;
    comparisonChart.primaryCategoryAxis.hasMajorGridLines = false;
    comparisonChart.primaryCategoryAxis.majorTickMark = TickMarkType.None;
    comparisonChart.primaryCategoryAxis.minorTickMark = TickMarkType.None;
    comparisonChart.chartArea.fill.type = ChartFillType.Solid;
    comparisonChart.chartArea.fill.foreColor = 'FFFFFF';
    comparisonChart.chartArea.line.color = 'FFFFFF';
    ['4472C4', 'ED7D31'].forEach((color: string, index: number): void => {
        comparisonChart.series[index].serieFormat.line.color = color;
    });
    return workbook;
}

export async function generateYearlySales(): Promise<void> {
    const bytes: Uint8Array = await createYearlySalesWorkbook().save();
    downloadWorkbookBytes(bytes, 'YearlySales.xlsx');
}
