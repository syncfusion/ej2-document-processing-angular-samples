import { NgModule } from '@angular/core';
import { RouterModule } from '@angular/router';

//Syncfusion
import { PdfSampleModule } from '../pdf/pdf.module';
import { ExcelSampleModule } from '../excel/excel.module';
import { WordSampleModule } from '../word/word.module';
import { PowerPointSampleModule } from '../powerpoint/powerpoint.module';

const appRoutes: any = [
    { path: 'pdf', loadChildren: PdfSampleModule },
    { path: 'excel', loadChildren: ExcelSampleModule },
    { path: 'word', loadChildren: WordSampleModule },
    { path: 'powerpoint', loadChildren: PowerPointSampleModule },
];

@NgModule({
    imports: [
        PdfSampleModule,
        ExcelSampleModule,
        WordSampleModule,
        RouterModule.forRoot(appRoutes)
    ],

    declarations: [
    ],

    exports: [
        RouterModule,
    ]
})
export class SBRoutingModule { }