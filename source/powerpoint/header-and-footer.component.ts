import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { Presentation } from '@syncfusion/ej2-pptx';

@Component({
    selector: 'control-content',
    templateUrl: 'header-and-footer.html'
})
export class HeaderAndFooterComponent implements AfterViewInit {

    private readonly INPUT_TEMPLATE_URL: string =
        'https://document.syncfusion.com/content/powerpoint-resources/HeaderFooterTemplate.pptx';

    public ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#addHeadersAndFooters');

        button.element.onclick = (): void => {
            void this.addHeadersAndFooters('HeaderFooter.pptx');
        };
    }

    /**
     * Loads the input template and returns its bytes.
     */
    private async fetchBytes(url: string): Promise<Uint8Array> {
        const response: Response = await fetch(url, { cache: 'no-cache' });

        if (!response.ok) {
            throw new Error(
                `Failed to load ${url}: ${response.status} ${response.statusText}`
            );
        }
        return new Uint8Array(await response.arrayBuffer());
    }

    /**
     * Opens an existing presentation, adds headers, footers, slide numbers
     * and date-time stamps to every slide, adds a header to the notes slide
     * of the first slide, and downloads the result.
     */
    private async addHeadersAndFooters(fileName: string): Promise<void> {

        // Open an existing presentation.
        const pptxBytes: Uint8Array =
            await this.fetchBytes(this.INPUT_TEMPLATE_URL);

        const presentation = await Presentation.open(pptxBytes);

        // Add date-time, footer, and slide number to all slides.
        for (const slide of presentation.slides) {

            slide.headersFooters.dateAndTime.visible = true;

            slide.headersFooters.footer.visible = true;
            slide.headersFooters.footer.text = 'Footer';

            slide.headersFooters.slideNumber.visible = true;
        }

        // Add a notes slide to the first slide.
        const notesSlide = presentation.slides[0].addNotesSlide();

        // Add a header to the notes slide.
        notesSlide.headersFooters.header.visible = true;
        notesSlide.headersFooters.header.text = 'Header';

        // Save the presentation.
        await presentation.save(fileName);
    }
}
