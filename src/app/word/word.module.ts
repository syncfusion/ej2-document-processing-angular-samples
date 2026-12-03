import { ModuleWithProviders } from '@angular/core';
import { RouterModule } from '@angular/router';

import { HelloWordComponent } from './hello-world.component';
import { StylesWordComponent } from './styles.component';
import { TableStylesWordComponent } from './table-styles.component';
import { ImageInsertionWordComponent } from './image-insertion.component';
import { ShapesWordComponent } from './shapes.component';
import { BookmarksWordComponent } from './bookmarks.component';
import { FormsWordComponent } from './forms.component';
import { HtmlToWordComponent } from './html-to-word.component';
import { FormFillingAndProtectionWordComponent } from './form-filling-and-protection.component';
import { HeaderFooterWordComponent } from './header-footer.component';
import { FormatTableWordComponent } from './format-table.component';
import { PieChartWordComponent } from './pie-chart.component';
import { BarChartWordComponent } from './bar-chart.component';
import { CreateEquationWordComponent } from './create-equation.component';
import { EditEquationWordComponent } from './edit-equation.component';
import { CreateLatexWordComponent } from './create-latex.component';
import { EditLatexWordComponent } from './edit-latex.component';
import { DocumentSettingsWordComponent } from './document-settings.component';

export const wordAppRoutes: Object[] = [
    { path: ':theme/word/hello-world', component: HelloWordComponent, name: 'Hello World', order: '01', type: 'new', category: 'GETTING STARTED', description: 'This sample demonstrates how to create a simple Word document using the JavaScript Word Library.' },
    { path: ':theme/word/styles', component: StylesWordComponent, name: 'Styles', order: '02', type: 'new', category: 'FORMATTING', description: 'This sample demonstrates how to apply built-in and custom styles to the contents of a Word document using Javascript Word Library.' },
    { path: ':theme/word/table-styles', component: TableStylesWordComponent, name: 'Table Style', order: '02', type: 'new', category: 'FORMATTING', description: 'This sample demonstrates applying built-in and custom table styles to a Word table.' },
    { path: ':theme/word/format-table', component: FormatTableWordComponent, name: 'Format Table', order: '02', type: 'new', category: 'FORMATTING', description: 'This sample demonstrates formatting tables, nested tables and tables with images in a Word document.' },
    { path: ':theme/word/image-insertion', component: ImageInsertionWordComponent, name: 'Image Insertion', order: '03', type: 'new', category: 'INSERT CONTENT', description: 'This sample demonstrates insertion of an image in a Word document.' },
    { path: ':theme/word/shapes', component: ShapesWordComponent, name: 'Shapes', order: '03', type: 'new', category: 'INSERT CONTENT', description: 'This sample demonstrates adding DrawingML shapes to a Word document.' },
    { path: ':theme/word/header-footer', component: HeaderFooterWordComponent, name: 'Header and Footer', order: '03', type: 'new', category: 'INSERT CONTENT', description: 'This sample demonstrates inserting headers and footers with images, text and page number fields in a Word document.' },
    { path: ':theme/word/bookmarks', component: BookmarksWordComponent, name: 'Bookmarks', order: '03', type: 'new', category: 'INSERT CONTENT', description: 'This sample demonstrates how to insert bookmarks into the Word document using the Syncfusion JavaScript Library.' },
    { path: ':theme/word/forms', component: FormsWordComponent, name: 'Forms', order: '04', type: 'new', category: 'EDITING', description: 'This sample demonstrates how to create a simple job application form and fill the form using the Syncfusion JavaScript Library.' },
    { path: ':theme/word/pie-chart', component: PieChartWordComponent, name: 'Pie Chart', order: '05', type: 'new', category: 'CHARTS', description: 'This sample demonstrates how to insert a pie chart into the Word document using Syncfusion JavaScript Word Library.' },
    { path: ':theme/word/bar-chart', component: BarChartWordComponent, name: 'Bar Chart', order: '05', type: 'new', category: 'CHARTS', description: 'This sample demonstrates how to insert a bar chart into the Word document using Syncfusion JavaScript Word Library.' },
    { path: ':theme/word/create-equation', component: CreateEquationWordComponent, name: 'Create Equation', order: '06', type: 'new', category: 'MATHEMATICAL EQUATION', description: 'This sample demonstrates how to create a Word document with mathematical equations using Syncfusion JavaScript Word Library.' },
    { path: ':theme/word/edit-equation', component: EditEquationWordComponent, name: 'Edit Equation', order: '06', type: 'new', category: 'MATHEMATICAL EQUATION', description: 'This sample demonstrates how to modify a mathematical equation in a Word document using Syncfusion JavaScript Word Library.' },
    { path: ':theme/word/create-latex', component: CreateLatexWordComponent, name: 'Create using LaTeX', order: '06', type: 'new', category: 'MATHEMATICAL EQUATION', description: 'This sample demonstrates how to create a Word document with mathematical equation using LaTeX using Syncfusion JavaScript Word Library.' },
    { path: ':theme/word/edit-latex', component: EditLatexWordComponent, name: 'Edit using LaTeX', order: '06', type: 'new', category: 'MATHEMATICAL EQUATION', description: 'This sample demonstrates how to modify a mathematical equation using LaTeX in a Word document using Syncfusion JavaScript Word Library.' },
    { path: ':theme/word/document-settings', component: DocumentSettingsWordComponent, name: 'Document Settings', order: '07', type: 'new', category: 'View', description: 'This sample demonstrates how to apply various document settings to the Word document using Syncfusion JavaScript Word Library.' },
    { path: ':theme/word/form-filling-and-protection', component: FormFillingAndProtectionWordComponent, name: 'Form filling and Protection', order: '08', type: 'new', category: 'CONTENT CONTROL', description: 'This sample demonstrates how to fill a form and protect the content controls in an existing Word document using the Syncfusion JavaScript Library.' },
    { path: ':theme/word/html-to-word', component: HtmlToWordComponent, name: 'HTML to Word', order: '09', type: 'new', category: 'CONVERSIONS', description: 'This sample demonstrates how to convert the HTML to a Word document using the Syncfusion JavaScript Library.' }
];

export const WordSampleModule: ModuleWithProviders<any> = RouterModule.forChild(wordAppRoutes);
