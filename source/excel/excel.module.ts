import { NgModule, ModuleWithProviders } from '@angular/core';
import { RouterModule } from '@angular/router';

import { AttendanceTrackerExcelComponent } from './attendance-tracker.component';
import { GettingStartedExcelComponent } from './getting-started.component';
import { ExpenseReportExcelComponent } from './expense-report.component';
import { YearlySalesExcelComponent } from './yearly-sales.component';
import { FormatCellsExcelComponent } from './format-cells.component';
import { ConditionalFormattingExcelComponent } from './conditional-formatting.component';
import { TablesExcelComponent } from './tables.component';
import { ColumnChartExcelComponent } from './column-chart.component';
import { FormulasExcelComponent } from './formulas.component';
import { DataValidationExcelComponent } from './data-validation.component';
import { ProtectionExcelComponent } from './protection.component';

export const excelAppRoutes: Object[] = [
    { path: ':theme/excel/getting-started', component: GettingStartedExcelComponent, name: 'Getting Started', order: '01', category: 'GETTING STARTED', type: 'new', description: 'Create a formatted expense report workbook with text, numbers, dates, formulas, styles, and an embedded picture.' },
    { path: ':theme/excel/attendance-tracker', component: AttendanceTrackerExcelComponent, name: 'Attendance Tracker', order: '02', category: 'Product Showcase', type: 'new', description: 'Build the January 2019 employee attendance tracker with daily status entries, summary totals, data validation, and conditional formatting.' },
    { path: ':theme/excel/expense-report', component: ExpenseReportExcelComponent, name: 'Expenses Report', order: '02', category: 'Product Showcase', type: 'new', description: 'Generate a formatted expense report workbook with categories, amounts, dates, formulas, and styles to organize business expenses for review.' },
    { path: ':theme/excel/yearly-sales', component: YearlySalesExcelComponent, name: 'Yearly Sales', order: '02', category: 'Product Showcase', type: 'new', description: 'Create a yearly sales report in Excel with monthly figures, calculated totals, and formatting to summarize business performance.' },
    { path: ':theme/excel/format-cells', component: FormatCellsExcelComponent, name: 'Format Cells', order: '03', category: 'Formatting', type: 'new', description: 'Format worksheet cells with number formats, fonts, alignment, borders, and fills to improve the readability of an Excel workbook.' },
    { path: ':theme/excel/conditional-formatting', component: ConditionalFormattingExcelComponent, name: 'Conditional Formatting', order: '03', category: 'Formatting', type: 'new', description: 'Apply data bars, icon sets, duplicate highlighting, and top/bottom/average rules to worksheet data using conditional formatting.' },
    { path: ':theme/excel/tables', component: TablesExcelComponent, name: 'Tables', order: '04', category: 'Business Intelligence', type: 'new', description: 'Create a structured Excel table from worksheet data, apply table formatting, and organize records for easier filtering and analysis.' },
    { path: ':theme/excel/column-chart', component: ColumnChartExcelComponent, name: 'Column Chart', order: '05', category: 'CHART', type: 'new', description: 'Create a clustered column chart with worksheet data, titled axes, gridlines, legend, and data labels using the Angular XLSX Library.' },
    { path: ':theme/excel/formulas', component: FormulasExcelComponent, name: 'Formulas', order: '06', category: 'FORMULAS', type: 'new', description: 'Use formulas to calculate values from worksheet cells and demonstrate how the Excel workbook library evaluates formula results.' },
    { path: ':theme/excel/data-validation', component: DataValidationExcelComponent, name: 'Data Validation', order: '07', category: 'DATA MANAGEMENT', type: 'new', description: 'Add list, numeric, date, text-length, and time validation rules with custom error messages and input prompts to worksheet cells.' },
    { path: ':theme/excel/protection', component: ProtectionExcelComponent, name: 'Protection', order: '08', category: 'SECURITY', type: 'new', description: 'Protect worksheet cells or lock workbook structure with password-based security using the Angular XLSX Library.' }
];

export const ExcelSampleModule: ModuleWithProviders<any> = RouterModule.forChild(excelAppRoutes);
