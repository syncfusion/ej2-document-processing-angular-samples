import { ModuleWithProviders } from '@angular/core';
import { RouterModule } from '@angular/router';

import { CreatePresentationComponent } from './create-presentation.component';
import { ChartComponent } from './chart.component';
import { TableComponent } from './table.component';
import { ImageComponent } from './image.component';
import { SlideComponent } from './slide.component';
import { FindAndReplaceComponent } from './find-and-replace.component';
import { FindAndHighlightComponent } from './find-and-highlight.component';
import { HeaderAndFooterComponent } from './header-and-footer.component';

export const powerpointAppRoutes: Object[] = [
    {
        path: ':theme/powerpoint/create-presentation',component: CreatePresentationComponent,name: 'Create Presentation',order: '01',category: 'GETTING STARTED',type: 'new',description: 'Create a PowerPoint presentation with slides, formatted text, paragraphs, and embedded images using the Javascript PowerPoint Library.'
    },
    {
        path: ':theme/powerpoint/image',component: ImageComponent,name: 'Image',order: '02',category: 'SLIDE ELEMENTS',type: 'new',description: 'Create a PowerPoint presentation with images using the Javascript PowerPoint Library.'
    },
    {
        path: ':theme/powerpoint/chart',component: ChartComponent,name: 'Chart',order: '02',category: 'SLIDE ELEMENTS',type: 'new',description: 'Create a PowerPoint presentation with various types of charts including bar, pie, and line charts using the Javascript PowerPoint Library.'
    },
    {
        path: ':theme/powerpoint/slide',component: SlideComponent,name: 'Slide',order: '02',category: 'SLIDE ELEMENTS',type: 'new',description: 'Create a PowerPoint presentation and add slides with text boxes, images, and tables using the Javascript PowerPoint Library.'
    },
    {
        path: ':theme/powerpoint/table',component: TableComponent,name: 'Table',order: '02',category: 'SLIDE ELEMENTS',type: 'new',description: 'Create a PowerPoint presentation with formatted tables using the Javascript PowerPoint Library.'
    },
    {
        path: ':theme/powerpoint/header-and-footer',component: HeaderAndFooterComponent,name: 'Header and Footer',order: '02',category: 'SLIDE ELEMENTS',type: 'new',description: 'Add headers, footers, slide numbers, and date-time stamps to slides and notes slides in a PowerPoint presentation using the Javascript PowerPoint Library.'
    },
    {
        path: ':theme/powerpoint/find-and-replace',component: FindAndReplaceComponent,name: 'Find and Replace',order: '03',category: 'EDITING',type: 'new',description: 'Find and replace text in a PowerPoint presentation using text matching or regular expressions using the Javascript PowerPoint Library.'
    },
    {
        path: ':theme/powerpoint/find-and-highlight',component: FindAndHighlightComponent,name: 'Find and Highlight',order: '03',category: 'EDITING',type: 'new',description: 'Find and highlight text in a PowerPoint presentation using the Javascript PowerPoint Library.'
    }
];

export const PowerPointSampleModule: ModuleWithProviders<any> =
    RouterModule.forChild(powerpointAppRoutes);
