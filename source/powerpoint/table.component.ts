import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import {
    Presentation,
    HorizontalAlignmentType,
    SlideLayoutType
} from '@syncfusion/ej2-pptx';

@Component({
    selector: 'control-content',
    templateUrl: 'table.html'
})
export class TableComponent implements AfterViewInit {

    public ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#tableBtn');

        button.element.onclick = (): void => {
            void this.createAndDownloadPresentation('Table.pptx');
        };
    }

    /**
     * Creates a presentation with tables and downloads it.
     */
    private async createAndDownloadPresentation(
        fileName: string
    ): Promise<void> {

        const presentation = Presentation.create();
        const slide = presentation.slides.add({layout: SlideLayoutType.Blank});

        // --- Title Text Box ---
        const titleTextBox = slide.shapes.addTextBox({
            bounds: {
                x: 1.17 * 72,
                y: 0,
                width: 11 * 72,
                height: 1.76 * 72,
            },
            name: 'Title',
        });

        const titleTextBody = titleTextBox.textBody;
        const titleParagraph = titleTextBody?.addParagraph();

        if (titleParagraph) {
            titleParagraph.horizontalAlignment = HorizontalAlignmentType.Center;

            const titleTextPart = titleParagraph.addTextPart('TARGET VS PERFORMANCE');
            titleTextPart.font.fontName = 'Arial';
            titleTextPart.font.fontSize = 28;
            titleTextPart.font.bold = true;
        }

        // --- Table ---
        const table = slide.shapes.addTable({
            rows: 10,
            columns: 9,
            title: 'PerformanceTable',
            bounds: {
                x: 0.86 * 72,
                y: 1.33 * 72,
                width: 11.9 * 72,
                height: 5.26 * 72,
            },
        });

        // --- Header Row ---
        const headerValues: string[] = [
            'Month',
            'Product A',
            'Product B',
            'Product C',
            'Product D',
            'Product E',
            'Product F',
            'Average',
            'Target',
        ];

        for (let columnIndex = 0; columnIndex < table.columnCount; columnIndex++) {
            const headerCell = table.getCell(0, columnIndex);

            headerCell.setDirectCellProperties({
                anchor: 'ctr',
            });

            const headerTextBody = headerCell.textBody;
            if (!headerTextBody) {
                continue;
            }

            const headerParagraph = headerTextBody.paragraphs[0] ?? headerTextBody.addParagraph();

            headerParagraph.horizontalAlignment = HorizontalAlignmentType.Center;

            const headerTextPart = headerParagraph.addTextPart(
                headerValues[columnIndex]
            );
            headerTextPart.font.fontName = 'Arial';
            headerTextPart.font.fontSize = 14;
            headerTextPart.font.bold = true;
        }

        // --- Data Rows ---
        const tableData = [
            ['Jan', '7500', '3500', '2500', '1500', '1200', '1300'],
            ['Feb', '7200', '3200', '2400', '1400', '1100', '1200'],
            ['March', '7800', '3800', '2600', '1600', '1400', '1500'],
            ['Apr', '8200', '4200', '2900', '1800', '1600', '1700'],
            ['May', '8500', '4500', '3100', '2000', '1800', '1900'],
            ['June', '8800', '4800', '3300', '2200', '2000', '2100'],
            ['July', '9100', '5100', '3500', '2400', '2200', '2300'],
            ['Aug', '9400', '5400', '3700', '2600', '2400', '2500'],
            ['Sept', '9700', '5700', '3900', '2800', '2600', '2700'],
        ];

        for (let row = 0; row < tableData.length; row++) {
            // Month cell
            const monthCell = table.getCell(row + 1, 0);
            monthCell.setDirectCellProperties({ anchor: 'ctr' });
            const monthTextBody = monthCell.textBody;
            if (monthTextBody) {
                const monthParagraph = monthTextBody.paragraphs[0] ?? monthTextBody.addParagraph();
                monthParagraph.horizontalAlignment = HorizontalAlignmentType.Center;
                const monthTextPart = monthParagraph.addTextPart(tableData[row][0]);
                monthTextPart.font.fontName = 'Arial';
                monthTextPart.font.fontSize = 14;
            }

            // Product cells (1-6)
            for (let col = 1; col <= 6; col++) {
                const dataCell = table.getCell(row + 1, col);
                dataCell.setDirectCellProperties({ anchor: 'ctr' });
                const dataTextBody = dataCell.textBody;
                if (dataTextBody) {
                    const dataParagraph = dataTextBody.paragraphs[0] ?? dataTextBody.addParagraph();
                    dataParagraph.horizontalAlignment = HorizontalAlignmentType.Center;
                    const dataTextPart = dataParagraph.addTextPart(tableData[row][col]);
                    dataTextPart.font.fontName = 'Arial';
                    dataTextPart.font.fontSize = 14;
                }
            }

            // Average cell (calculated)
            const avgCell = table.getCell(row + 1, 7);
            avgCell.setDirectCellProperties({ anchor: 'ctr' });
            const avgTextBody = avgCell.textBody;
            if (avgTextBody) {
                const avgParagraph = avgTextBody.paragraphs[0] ?? avgTextBody.addParagraph();
                avgParagraph.horizontalAlignment = HorizontalAlignmentType.Center;
                const values = tableData[row].slice(1, 7).map(v => parseInt(v));
                const average = Math.round(values.reduce((a, b) => a + b) / values.length);
                const avgTextPart = avgParagraph.addTextPart(average.toString());
                avgTextPart.font.fontName = 'Arial';
                avgTextPart.font.fontSize = 14;
            }

            // Target cell
            const targetCell = table.getCell(row + 1, 8);
            targetCell.setDirectCellProperties({ anchor: 'ctr' });
            const targetTextBody = targetCell.textBody;
            if (targetTextBody) {
                const targetParagraph = targetTextBody.paragraphs[0] ?? targetTextBody.addParagraph();
                targetParagraph.horizontalAlignment = HorizontalAlignmentType.Center;
                const targetTextPart = targetParagraph.addTextPart('8000');
                targetTextPart.font.fontName = 'Arial';
                targetTextPart.font.fontSize = 14;
            }
        }

        // ============================================================
        // Save and Download
        // ============================================================

        await presentation.save(fileName);
    }
}
