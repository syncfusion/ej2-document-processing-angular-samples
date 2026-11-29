import { Component, AfterViewInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import {
    Presentation,
    SlideLayoutType,
    HorizontalAlignmentType,
    TextSpacingType
} from '@syncfusion/ej2-pptx';

@Component({
    selector: 'control-content',
    templateUrl: 'create-presentation.html'
})
export class CreatePresentationComponent implements AfterViewInit {

    private readonly IMAGE_URL1 =
        'https://document.syncfusion.com/content/powerpoint-resources/cycleLogo.jpg';

    private readonly IMAGE_URL2 =
        'https://document.syncfusion.com/content/powerpoint-resources/adventure.png';

    public ngAfterViewInit(): void {
        const button: Button = new Button();
        button.appendTo('#imageBtn');

        button.element.onclick = (): void => {
            void this.createAndDownloadPresentation('CreatePresentation.pptx');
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
     * Creates a presentation and downloads it.
     */
    private async createAndDownloadPresentation(
        fileName: string
    ): Promise<void> {

        const presentation = Presentation.create();

        // Fetch images
        const cycleLogo: Uint8Array = await this.fetchBytes(this.IMAGE_URL1);
        const adventure: Uint8Array = await this.fetchBytes(this.IMAGE_URL2);

        // ============================================================
        // Slide 1
        // ============================================================

        const firstSlide = presentation.slides.add({
            layout: SlideLayoutType.Blank
        });

        // Title
        const titleBox1 = firstSlide.shapes.addTextBox({
            bounds: {
                x: 55,
                y: 23,
                width: 853,
                height: 72
            }
        });

        const titlePara1 = titleBox1.textBody.addParagraph();
        titlePara1.horizontalAlignment =
            HorizontalAlignmentType.Center;

        const titleText1 =
            titlePara1.addTextPart('Adventure Works Cycles');

        titleText1.font.fontSize = 36;

        // Content
        const contentBox = firstSlide.shapes.addTextBox({
            bounds: {
                x: 66,
                y: 132,
                width: 543,
                height: 350
            }
        });

        const para1 = contentBox.textBody.addParagraph();
        para1.firstLineIndent = -22;
        para1.lineSpacing = {
            type: TextSpacingType.Points,
            value: 38
        };
        para1.spaceBefore = {
            type: TextSpacingType.Points,
            value: 10
        };
        para1.addTextPart(
            'Adventure Works Cycles, the fictitious company on which the Adventure Works sample databases are based, is a large, multinational manufacturing company.'
        );

        const para2 = contentBox.textBody.addParagraph();
        para2.firstLineIndent = -22;
        para2.lineSpacing = {
            type: TextSpacingType.Points,
            value: 38
        };
        para2.spaceBefore = {
            type: TextSpacingType.Points,
            value: 10
        };
        para2.addTextPart(
            'The company manufactures and sells metal and composite bicycles to North American, European, and Asian commercial markets. While its base operation is located in Bothell, Washington, with 290 employees, several regional sales teams are located throughout their market base.'
        );

        // Image
        firstSlide.shapes.addPicture({
            data: cycleLogo,
            bounds: {
                x: 620,
                y: 246,
                width: 328,
                height: 123
            }
        });

        // ============================================================
        // Slide 2
        // ============================================================

        const secondSlide = presentation.slides.add({
            layout: SlideLayoutType.Blank
        });

        const titleBox2 = secondSlide.shapes.addTextBox({
            bounds: {
                x: 62,
                y: 22,
                width: 830,
                height: 66
            }
        });

        const titlePara2 = titleBox2.textBody.addParagraph();
        titlePara2.horizontalAlignment =
            HorizontalAlignmentType.Center;

        const titleText2 =
            titlePara2.addTextPart('About Adventure Works Cycles');

        titleText2.font.fontName = 'Calibri';
        titleText2.font.fontSize = 40;

        secondSlide.shapes.addPicture({
            data: adventure,
            bounds: {
                x: 172,
                y: 155,
                width: 643,
                height: 256
            }
        });

        // ============================================================
        // Save and Download
        // ============================================================

        await presentation.save(fileName);
    }
}
