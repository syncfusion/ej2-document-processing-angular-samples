import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { CfThresholdType, Workbook } from '@syncfusion/ej2-xlsx';

@Component({
    selector: 'control-content',
    templateUrl: './conditional-formatting.html',
    standalone: true,
})
export class ConditionalFormattingExcelComponent implements AfterViewInit {
    ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#conditionalformattingbtn');
        button.element.onclick = (): void => {
            void this.generateConditionalFormatting().catch((error: unknown): void => {
                console.error('Conditional Formatting Excel sample failed', error);
            });
        };
    }

    private async generateConditionalFormatting(): Promise<void> {
        const templateBytes = await this.fetchBytes('https://document.syncfusion.com/content/excel-resources/cftemplate.xlsx');
        const workbook = await Workbook.open(templateBytes);
        let sheet = workbook.sheet(0);

        const dataBarRule = sheet.conditionalFormats.add('C6:C45');
        dataBarRule.type = 'dataBar';
        if (dataBarRule.dataBar) {
            dataBarRule.dataBar.minPoint = { type: 'lowestValue' as CfThresholdType, value: '0' };
            dataBarRule.dataBar.maxPoint = { type: 'highestValue' as CfThresholdType, value: '0' };
            dataBarRule.dataBar.barColor = { rgb: '9CD0F3' };
            dataBarRule.dataBar.minLength = 0;
            dataBarRule.dataBar.maxLength = 100;
            dataBarRule.dataBar.showValue = false;
        }

        const ratingRule = sheet.conditionalFormats.add('C6:C45');
        ratingRule.type = 'iconSet';
        if (ratingRule.iconSet) {
            ratingRule.iconSet.iconSetType = '4Rating';
            ratingRule.iconSet.iconCriteria = [
                { type: 'lowestValue' as CfThresholdType, value: '0' },
                { type: 'highestValue' as CfThresholdType, value: '0' },
                { type: 'percent' as CfThresholdType, value: '50' },
                { type: 'percent' as CfThresholdType, value: '75' }
            ];
            ratingRule.iconSet.showValue = false;
        }

        const symbolsRule = sheet.conditionalFormats.add('E6:E45');
        symbolsRule.type = 'iconSet';
        if (symbolsRule.iconSet) {
            symbolsRule.iconSet.iconSetType = '3Symbols';
            symbolsRule.iconSet.iconCriteria = [
                { type: 'lowestValue' as CfThresholdType, value: '0' },
                { type: 'highestValue' as CfThresholdType, value: '0' },
                { type: 'percent' as CfThresholdType, value: '67' }
            ];
            symbolsRule.iconSet.showValue = false;
        }

        const negativeDataBarRule = sheet.conditionalFormats.add('E6:E45');
        negativeDataBarRule.type = 'dataBar';
        if (negativeDataBarRule.dataBar) {
            negativeDataBarRule.dataBar.minPoint = { type: 'autoMin' as CfThresholdType, value: '0' };
            negativeDataBarRule.dataBar.maxPoint = { type: 'autoMax' as CfThresholdType, value: '0' };
            negativeDataBarRule.dataBar.barColor = { rgb: '9ACD32' };
            negativeDataBarRule.dataBar.borderColor = { rgb: 'F5F5F5' };
            negativeDataBarRule.dataBar.negativeFillColor = { rgb: 'FFC0CB' };
            negativeDataBarRule.dataBar.negativeBorderColor = { rgb: 'F5F5F5' };
            negativeDataBarRule.dataBar.barAxisColor = { rgb: 'FFFF00' };
            negativeDataBarRule.dataBar.hasBorder = true;
            negativeDataBarRule.dataBar.negativeBarColorSameAsPositive = false;
            negativeDataBarRule.dataBar.negativeBarBorderColorSameAsPositive = false;
            negativeDataBarRule.dataBar.dataBarDirection = 'context';
            negativeDataBarRule.dataBar.dataBarAxisPosition = 'middle';
            negativeDataBarRule.dataBar.gradient = true;
            negativeDataBarRule.dataBar.minLength = 0;
            negativeDataBarRule.dataBar.maxLength = 100;
            negativeDataBarRule.dataBar.showValue = false;
        }

        const duplicateRule = sheet.conditionalFormats.add('D6:D45');
        duplicateRule.type = 'duplicateValues';
        duplicateRule.format = { fill: { type: 'pattern', patternType: 'solid', bgColor: { rgb: 'FFC7CE' } } };

        sheet = workbook.sheet(1);

        const bottomRule = sheet.conditionalFormats.add('N6:N35');
        bottomRule.type = 'top10';
        bottomRule.rank = 10;
        bottomRule.bottom = true;
        bottomRule.format = { fill: { type: 'pattern', patternType: 'solid', bgColor: { rgb: '339966' } } };

        const belowAverageRule = sheet.conditionalFormats.add('M6:M35');
        belowAverageRule.type = 'aboveAverage';
        belowAverageRule.aboveAverage = false;
        belowAverageRule.format = {
            font: { color: { rgb: 'FFFFFF' } },
            fill: { type: 'pattern', patternType: 'solid', bgColor: { rgb: 'A63B26' } }
        };
        await this.saveWorkbook(workbook, 'ConditionalFormatting.xlsx');
    }

    private async fetchBytes(url: string): Promise<Uint8Array> {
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
