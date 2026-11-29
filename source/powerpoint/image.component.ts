import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import {
    Presentation,
    SlideLayoutType,
    HorizontalAlignmentType
} from '@syncfusion/ej2-pptx';

@Component({
    selector: 'control-content',
    templateUrl: 'image.html'
})
export class ImageComponent implements AfterViewInit {

    private readonly IMAGE_URL1 =
        'https://document.syncfusion.com/content/powerpoint-resources/intro.png';

    private readonly IMAGE_URL2 =
        'https://document.syncfusion.com/content/powerpoint-resources/model.png';

    public ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#imageBtn');

        button.element.onclick = (): void => {
            void this.createAndDownloadPresentation('Image.pptx');
        };
    }

    /**
     * Loads an image and returns its bytes.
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
     * Creates a presentation with images and downloads it.
     */
    private async createAndDownloadPresentation(
        fileName: string
    ): Promise<void> {

        const presentation = Presentation.create();

        // Fetch images
        const imageBytes3 = await this.fetchBytes(this.IMAGE_URL1);
        const imageBytes4 = await this.fetchBytes(this.IMAGE_URL2);

        // ============================================================
        // Slide 1: Full-bleed image + two centered text boxes
        // ============================================================

        const slide1 = presentation.slides.add({
            layout: SlideLayoutType.Blank
        });

        // Image fully fitted to the slide
        slide1.shapes.addPicture({
            data: imageBytes3,
            name: 'Cover Image',
            bounds: { x: 0, y: 0, width: 960, height: 540 }
        });

        const heading = slide1.shapes.addTextBox({
            name: 'Title',
            bounds: { x: 265, y: 191, width: 480, height: 36 }
        });
        heading.textBody.addParagraph();
        const headingPara = heading.textBody.paragraphs[0];
        headingPara.horizontalAlignment = HorizontalAlignmentType.Center;
        const headingText = headingPara.addTextPart('Adventure Works');
        headingText.font.bold = true;
        headingText.font.fontSize = 40;
        headingText.font.color = '#ffffff';

        const subheading = slide1.shapes.addTextBox({
            name: 'Subtitle',
            bounds: { x: 265, y: 234, width: 480, height: 60 }
        });
        subheading.textBody.addParagraph();
        const subheadingPara = subheading.textBody.paragraphs[0];
        subheadingPara.horizontalAlignment = HorizontalAlignmentType.Left;
        const subheadingText = subheadingPara.addTextPart('A brief presentation');
        subheadingText.font.fontSize = 10;
        subheadingText.font.color = '#ffffff';

        // ============================================================
        // Slide 2: Centered image + heading box in top-left
        // ============================================================

        const slide2 = presentation.slides.add({
            layout: SlideLayoutType.Blank
        });

        // Heading text box anchored to the top-left corner
        const heading3 = slide2.shapes.addTextBox({
            name: 'Heading',
            bounds: { x: 40, y: 24, width: 300, height: 50 }
        });
        heading3.textBody.addParagraph();
        const heading3Para = heading3.textBody.paragraphs[0];
        const heading3Text = heading3Para.addTextPart('Our business model');
        heading3Text.font.bold = true;
        heading3Text.font.fontSize = 30;

        // Image centered on the slide
        const imgW = 700;
        const imgH = (306 / 1055) * imgW; // ≈ 203
        slide2.shapes.addPicture({
            data: imageBytes4,
            name: 'Center Image',
            bounds: {
                x: 130,
                y: 168.5,
                width: imgW,
                height: imgH
            }
        });

        // ============================================================
        // Save and Download
        // ============================================================

        await presentation.save(fileName);
    }
}
