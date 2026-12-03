import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { Presentation } from '@syncfusion/ej2-pptx';

@Component({
    selector: 'control-content',
    templateUrl: 'find-and-highlight.html'
})
export class FindAndHighlightComponent implements AfterViewInit {

    private readonly inputTemplateUrl: string =
        'https://document.syncfusion.com/content/powerpoint-resources/FindAndHighlightInput.pptx';

    public ngAfterViewInit(): void {
        const viewButton: Button = new Button();
        viewButton.appendTo('#viewTemplate');
        viewButton.element.onclick = (): void => {
            this.downloadTemplate(this.inputTemplateUrl, 'FindAndHighlightInput.pptx');
        };

        const highlightButton: Button = new Button();
        highlightButton.appendTo('#findAndHighlight');
        highlightButton.element.onclick = (): void => {
            void this.findAndHighlight();
        };
    }

    private downloadTemplate(url: string, fileName: string): void {
        fetch(url, { cache: 'no-cache' })
            .then((res: Response) => {
                if (!res.ok) {
                    throw new Error('Failed to fetch ' + url + ': ' + res.status + ' ' + res.statusText);
                }
                return res.blob();
            })
            .then((blob: Blob) => {
                const objectUrl: string = URL.createObjectURL(blob);
                const a: HTMLAnchorElement = document.createElement('a');
                a.href = objectUrl;
                a.download = fileName;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                URL.revokeObjectURL(objectUrl);
            })
            .catch((err: Error) => {
                console.error('View Template failed:', err);
            });
    }

    private async findAndHighlight(): Promise<void> {
        const searchText = (document.getElementById('searchText') as HTMLInputElement).value;
        const matchCase = (document.getElementById('matchCase') as HTMLInputElement).checked;
        const matchWholeWord = (document.getElementById('matchWholeWord') as HTMLInputElement).checked;
        const highlightFirst = (document.getElementById('highlightFirst') as HTMLInputElement).checked;

        // Open existing presentation
        const response = await fetch(this.inputTemplateUrl);

        const pptxBytes = new Uint8Array(
            await response.arrayBuffer()
        );

        const presentation = await Presentation.open(pptxBytes);

        if (highlightFirst) {
            const textSelection = presentation.find(
                searchText,
                matchCase,
                matchWholeWord
            );

            if (textSelection) {
                const textPart = textSelection.getAsOneTextPart();
                textPart.font.highlightColor = '#FBF719';
            }
        } else {
            const textSelections = presentation.findAll(
                searchText,
                matchCase,
                matchWholeWord
            );

            for (const textSelection of textSelections) {
                const textPart = textSelection.getAsOneTextPart();
                textPart.font.highlightColor = '#FBF719';
            }
        }

        await presentation.save('FindAndHighlight.pptx');
    }
}
