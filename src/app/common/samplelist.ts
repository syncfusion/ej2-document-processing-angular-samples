import { pdfAppRoutes } from '../pdf/pdf.module';
import { excelAppRoutes } from '../excel/excel.module';
import { wordAppRoutes } from '../word/word.module';
import { powerpointAppRoutes } from '../powerpoint/powerpoint.module';

export let samplesList: any = [
    {
        'name': "PDF", 'type':'update','category': "Document Processing Library", 'order': '12', 'path': "pdf", 'samples': pdfAppRoutes, 'ftName': "pdf"
    },
    {
        'name': "EXCEL", 'type':'new','category': "Document Processing Library", 'order': '13', 'path': "excel", 'samples': excelAppRoutes, 'ftName': "excel"
    },
    {
        'name': "Word", 'type':'new','category': "Document Processing Library", 'order': '13', 'path': "word", 'samples': wordAppRoutes, 'ftName': "word"
    },
    {
        'name': "PowerPoint", 'type':'new','category': "Document Processing Library", 'order': '13', 'path': "powerpoint", 'samples': powerpointAppRoutes, 'ftName': "powerpoint"
    }
];
