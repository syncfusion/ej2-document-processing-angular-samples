import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { ChartFillType, ChartType, DataLabelPosition, LegendPosition, TickMarkType, Workbook } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './column-chart.html',
    standalone: true,
})
export class ColumnChartExcelComponent implements AfterViewInit {
    ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#columnchartbtn');
        button.element.onclick = (): void => {
            void this.generateColumnChart().catch((error: unknown): void => {
                console.error('Column Chart Excel sample failed', error);
            });
        };
    }

    private async generateColumnChart(): Promise<void> {
        const workbook = Workbook.create();
        const sheet = workbook.activeSheet;
        sheet.range('A1:C1').merge();
        sheet.cell('A1').value = 'Sales Report';
        sheet.cell('A2').value = 'Items';
        sheet.cell('B2').value = 'Amount (in $)';
        sheet.cell('C2').value = 'Count';

        const items: string[] = ['Beverages', 'Condiments', 'Confections', 'Dairy Products', 'Grains/Cereals'];
        const amounts: number[] = [2776, 1077, 2287, 1368, 3325];
        const counts: number[] = [925, 378, 880, 581, 189];
        for (let i = 0; i < items.length; i++) {
            sheet.cell(3 + i, 1).value = items[i];
            sheet.cell(3 + i, 2).number = amounts[i];
            sheet.cell(3 + i, 3).number = counts[i];
            sheet.cell(3 + i, 2).numberFormat = '$#,##0';
            sheet.cell(3 + i, 3).numberFormat = '#,##0';
        }

        sheet.setColumnWidth(1, 24);
        sheet.setColumnWidth(2, 18);
        sheet.setColumnWidth(3, 14);
        sheet.setRowHeight(1, 32);
        sheet.setRowHeight(2, 24);

        const cellBorder = {
            left: { style: 'thin' as const, color: { rgb: 'E6E6E6' } },
            right: { style: 'thin' as const, color: { rgb: 'E6E6E6' } },
            top: { style: 'thin' as const, color: { rgb: 'E6E6E6' } },
            bottom: { style: 'thin' as const, color: { rgb: 'E6E6E6' } }
        };
        sheet.cell('A1').style = {
            font: { name: 'Verdana', bold: true, size: 24, color: { rgb: 'FFFFFF' } },
            fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '1F4E78' } },
            alignment: { horizontal: 'center', vertical: 'center' },
            border: cellBorder
        };

        for (let col = 1; col <= 3; col++) {
            sheet.cell(2, col).style = {
                font: { name: 'Verdana', bold: true, size: 12, color: { rgb: '000000' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'F5F5F5' } },
                alignment: { horizontal: col === 1 ? 'left' : 'right', vertical: 'center' },
                border: cellBorder
            };
            for (let row = 3; row <= 7; row++) {
                sheet.cell(row, col).style = {
                    font: { name: 'Verdana', size: 11, color: { rgb: '000000' } },
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '9BC2E6' } },
                    alignment: { horizontal: col === 1 ? 'left' : 'right', vertical: 'center' },
                    border: cellBorder
                };
            }
        }
        for (let row = 3; row <= 7; row++) {
            sheet.cell(row, 2).numberFormat = '$#,##0';
            sheet.cell(row, 3).numberFormat = '#,##0';
        }

        const chart = sheet.addChart(ChartType.ColumnClustered, 10, 1, 560, 340, 'Sheet1!$A$2:$C$7');
        chart.chartTitle = 'Sales Report';
        chart.hasTitle = true;
        chart.hasLegend = true;
        chart.legend.position = LegendPosition.Bottom;
        chart.chartTitleArea.size = 16;
        chart.chartTitleArea.bold = true;
        chart.chartArea.fill.type = ChartFillType.Solid;
        chart.chartArea.fill.foreColor = 'FFFFFF';
        chart.plotArea.fill.type = ChartFillType.Solid;
        chart.plotArea.fill.foreColor = 'F7FBFF';
        chart.plotArea.line.color = 'B4C7E7';
        chart.plotArea.line.weightPt = 1;

        const categoryAxis = chart.primaryCategoryAxis;
        categoryAxis.visible = true;
        categoryAxis.title = 'Items';
        categoryAxis.titleArea.bold = true;
        categoryAxis.titleArea.size = 12;
        categoryAxis.hasMajorGridLines = false;
        categoryAxis.majorTickMark = TickMarkType.Outside;
        categoryAxis.minorTickMark = TickMarkType.None;

        const valueAxis = chart.primaryValueAxis;
        valueAxis.visible = true;
        valueAxis.title = 'Amount / Count';
        valueAxis.titleArea.bold = true;
        valueAxis.titleArea.size = 12;
        valueAxis.hasMajorGridLines = true;
        valueAxis.majorTickMark = TickMarkType.Outside;
        valueAxis.minorTickMark = TickMarkType.None;
        valueAxis.numberFormat = '#,##0';

        const seriesColors: string[] = ['4472C4', 'ED7D31'];
        for (let i = 0; i < chart.series.length; i++) {
            const series = chart.series[i];
            series.dataLabels.isValue = true;
            series.dataLabels.position = DataLabelPosition.OutsideEnd;
            series.dataLabels.textArea.size = 8;
            series.dataLabels.textArea.bold = false;
            series.serieFormat.fill.type = ChartFillType.Solid;
            series.serieFormat.fill.foreColor = seriesColors[i] || '4472C4';
            series.serieFormat.line.color = seriesColors[i] || '4472C4';
        }
        await this.saveWorkbook(workbook, 'ColumnChart.xlsx');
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
