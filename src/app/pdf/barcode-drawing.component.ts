import { Component, OnInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { Pdf417Barcode, Pdf417ErrorCorrectionLevel, PdfBitmap, PdfBrush, PdfCodabarBarcode, PdfCode11Barcode, PdfCode32Barcode, PdfCode39Barcode, PdfCode39ExtendedBarcode, PdfCode93Barcode, PdfCode93ExtendedBarcode, PdfCode128ABarcode, PdfCode128BBarcode, PdfCode128CBarcode, PdfDataMatrixBarcode, PdfDataMatrixSize, PdfDocument, PdfEan13Barcode, PdfEan8Barcode, PdfFont, PdfFontFamily, PdfFontStyle, PdfGraphics, PdfPage, PdfPen, PdfQRBarcode, PdfQRErrorCorrectionLevel, PdfStandardFont, PdfUpcABarcode } from '@syncfusion/ej2-pdf';
// Shared black and white colors used by all barcodes.
const blackColor: { r: number, g: number, b: number } = { r: 0, g: 0, b: 0 };
const whiteColor: { r: number, g: number, b: number } = { r: 255, g: 255, b: 255 };
// Common left position for all barcodes and headings.
const barcodeX: number = 25;
// Common left position for the details text column.
const detailsX: number = 250;
const squareBarcodeSize: number = 100;
const qrLogoUrl: string = 'https://document.syncfusion.com/content/pdf-resources/qrlogo.png';

@Component({
    selector: 'barcode-drawing',
    templateUrl: './barcode-drawing.html',
    standalone: true,
})
export class BarcodeDrawingComponent implements OnInit {

    // Angular lifecycle hook (PDF generation is triggered manually from UI)
    ngOnInit(): void { }

    /**
     * Generates a PDF document containing 2D barcodes (QR, DataMatrix, PDF417)
     * and two pages of linear barcodes.
     */
    ngAfterViewInit(): void {
        let button: Button = new Button({}, '#generate-pdf');
        button.element.onclick = (): void => {
            void this.generateBarcodePdf();
        };
    }

    // Creates a document with one 2D barcode page and two 1D barcode pages.
    private async generateBarcodePdf(): Promise<void> {
        // Load the QR logo image used by the website QR barcode.
        const logoImage: PdfBitmap = new PdfBitmap(await this.readImageBytes(qrLogoUrl, 'qrlogo.png'));
        const pdfDocument: PdfDocument = new PdfDocument();
        const blackBrush: PdfBrush = new PdfBrush(blackColor);
        const separatorPen: PdfPen = new PdfPen(blackColor, 0.5);
        const titleFont: PdfFont = new PdfStandardFont(PdfFontFamily.helvetica, 15, PdfFontStyle.bold);
        const headingFont: PdfFont = new PdfStandardFont(PdfFontFamily.helvetica, 12, PdfFontStyle.bold);
        const contentFont: PdfFont = new PdfStandardFont(PdfFontFamily.timesRoman, 9, PdfFontStyle.regular);
        this.drawTwoDimensionalBarcodes(pdfDocument, blackBrush, separatorPen, titleFont, headingFont, contentFont, logoImage);
        this.drawLinearBarcodePageOne(pdfDocument, blackBrush, separatorPen, titleFont, headingFont, contentFont);
        this.drawLinearBarcodePageTwo(pdfDocument, blackBrush, separatorPen, titleFont, headingFont, contentFont);
        pdfDocument.save('Barcode.pdf');
        pdfDocument.destroy();
    }

    // Draws all 2D barcodes (QR, DataMatrix and PDF417) on a single page.
    private drawTwoDimensionalBarcodes(pdfDocument: PdfDocument, brush: PdfBrush, pen: PdfPen, titleFont: PdfFont, headingFont: PdfFont, contentFont: PdfFont, logoImage: PdfBitmap): void {
        const page: PdfPage = pdfDocument.addPage();
        const graphics: PdfGraphics = page.graphics;
        const pageWidth: number = graphics.clientSize.width;
        this.drawCenteredTitle(graphics, pageWidth, '2D Barcodes', titleFont, brush);
        this.drawQrBarcodeSection(page, graphics, pageWidth, brush, pen, headingFont, contentFont);
        this.drawWebsiteQrBarcodeSection(page, graphics, pageWidth, brush, pen, headingFont, contentFont, logoImage);
        this.drawSquareDataMatrixSection(page, graphics, pageWidth, brush, pen, headingFont, contentFont);
        this.drawRectangularDataMatrixSection(page, graphics, pageWidth, brush, pen, headingFont, contentFont);
        this.drawPdf417Section(page, graphics, pageWidth, brush, headingFont, contentFont);
    }

    // Draws the first QR barcode with binary input data.
    private drawQrBarcodeSection(page: PdfPage, graphics: PdfGraphics, pageWidth: number, brush: PdfBrush, pen: PdfPen, headingFont: PdfFont, contentFont: PdfFont): void {
        const encodedValue: string = 'Syncfusion Essential Studio Enterprise edition $995';
        this.drawText(graphics, 'QR Barcode', headingFont, brush, barcodeX, 65, 200, 20);
        const qrBarcode: PdfQRBarcode = new PdfQRBarcode(encodedValue, {
            errorCorrectionLevel: PdfQRErrorCorrectionLevel.High,
            xDimension: 2,
            foreColor: blackColor,
            backColor: whiteColor
        });
        qrBarcode.draw(page, { x: barcodeX, y: 95, width: squareBarcodeSize, height: squareBarcodeSize });
        this.drawText(graphics, 'Input Type : Eight Bit Binary', contentFont, brush, detailsX, 130, pageWidth - detailsX - 10, 15);
        this.drawText(graphics, `Encoded Data : ${encodedValue}`, contentFont, brush, detailsX, 145, pageWidth - detailsX - 10, 40);
        this.drawSeparator(graphics, pen, pageWidth, 205);
    }

    // Draws the website QR barcode with a centered logo image.
    private drawWebsiteQrBarcodeSection(page: PdfPage, graphics: PdfGraphics, pageWidth: number, brush: PdfBrush, pen: PdfPen, headingFont: PdfFont, contentFont: PdfFont, logoImage: PdfBitmap): void {
        const encodedValue: string = 'https://www.syncfusion.com';
        this.drawText(graphics, 'QR Barcode with Image', headingFont, brush, barcodeX, 220, 200, 20);
        const qrBarcode: PdfQRBarcode = new PdfQRBarcode(encodedValue, {
            errorCorrectionLevel: PdfQRErrorCorrectionLevel.High,
            xDimension: 2,
            foreColor: blackColor,
            backColor: whiteColor,
            logo: { data: logoImage, size: { width: 24, height: 24 } }
        });
        qrBarcode.draw(page, { x: barcodeX, y: 250, width: 80, height: 80 });
        this.drawText(graphics, `Encoded Data : ${encodedValue}`, contentFont, brush, detailsX, 285, pageWidth - detailsX - 10, 30);
        this.drawSeparator(graphics, pen, pageWidth, 340);
    }

    // Draws the DataMatrix barcode with a square symbol.
    private drawSquareDataMatrixSection(page: PdfPage, graphics: PdfGraphics, pageWidth: number, brush: PdfBrush, pen: PdfPen, headingFont: PdfFont, contentFont: PdfFont): void {
        const encodedValue: string = '5575235 Win7 4GB 64bit 7Jun2010';
        this.drawText(graphics, 'Data Matrix Barcode', headingFont, brush, barcodeX, 355, 200, 20);
        const dataMatrixBarcode: PdfDataMatrixBarcode = new PdfDataMatrixBarcode(encodedValue, {
            xDimension: 4,
            // Zero quiet zone keeps the symbol aligned with the other barcodes.
            quietZone: { all: 0 },
            foreColor: blackColor,
            backColor: whiteColor
        });
        dataMatrixBarcode.draw(page, { x: barcodeX, y: 385, width: squareBarcodeSize, height: squareBarcodeSize });
        this.drawText(graphics, 'Symbol Type : Square', contentFont, brush, detailsX, 405, pageWidth - detailsX - 10, 15);
        this.drawText(graphics, `Encoded Data : ${encodedValue}`, contentFont, brush, detailsX, 425, pageWidth - detailsX - 10, 30);
        this.drawSeparator(graphics, pen, pageWidth, 500);
    }

    // Draws the DataMatrix barcode with a rectangular symbol.
    private drawRectangularDataMatrixSection(page: PdfPage, graphics: PdfGraphics, pageWidth: number, brush: PdfBrush, pen: PdfPen, headingFont: PdfFont, contentFont: PdfFont): void {
        const encodedValue: string = 'TYPE 3523 - ETWS/N FE- SDFHW 06/08';
        this.drawText(graphics, 'Data Matrix Barcode', headingFont, brush, barcodeX, 515, 200, 20);
        const dataMatrixBarcode: PdfDataMatrixBarcode = new PdfDataMatrixBarcode(encodedValue, {
            xDimension: 3,
            // Fixed 16 x 48 module grid produces the rectangular symbol shape.
            symbolSize: PdfDataMatrixSize.Size16x48,
            quietZone: { all: 0 },
            foreColor: blackColor,
            backColor: whiteColor
        });
        dataMatrixBarcode.draw(page, { x: barcodeX, y: 545, width: squareBarcodeSize, height: squareBarcodeSize });
        this.drawText(graphics, 'Symbol Type : Rectangle', contentFont, brush, detailsX, 570, pageWidth - detailsX - 10, 15);
        this.drawText(graphics, `Encoded Data : ${encodedValue}`, contentFont, brush, detailsX, 590, pageWidth - detailsX - 10, 30);
        this.drawSeparator(graphics, pen, pageWidth, 625);
    }

    // Draws the PDF417 barcode with automatic error correction.
    private drawPdf417Section(page: PdfPage, graphics: PdfGraphics, pageWidth: number, brush: PdfBrush, headingFont: PdfFont, contentFont: PdfFont): void {
        const encodedValue: string = 'https://www.syncfusion.com/';
        this.drawText(graphics, 'PDF417 Barcode', headingFont, brush, barcodeX, 645, 200, 20);
        const pdf417Barcode: Pdf417Barcode = new Pdf417Barcode(encodedValue, {
            errorCorrectionLevel: Pdf417ErrorCorrectionLevel.Auto,
            xDimension: 1,
            foreColor: blackColor,
            backColor: whiteColor
        });
        pdf417Barcode.draw(page, { x: barcodeX, y: 675, width: 200, height: 50 });
        this.drawText(graphics, `Encoded Data : ${encodedValue}`, contentFont, brush, detailsX, 695, pageWidth - detailsX - 10, 30);
    }

    // Draws the first page of 1D barcodes (Code39, Code11, Codabar, Code32 and Code93).
    private drawLinearBarcodePageOne(pdfDocument: PdfDocument, brush: PdfBrush, pen: PdfPen, titleFont: PdfFont, headingFont: PdfFont, contentFont: PdfFont): void {
        const page: PdfPage = pdfDocument.addPage();
        const graphics: PdfGraphics = page.graphics;
        const pageWidth: number = graphics.clientSize.width;
        this.drawCenteredTitle(graphics, pageWidth, '1D/Linear Barcodes', titleFont, brush);
        this.drawText(graphics, 'Code39 Barcode', headingFont, brush, barcodeX, 55, 170, 20);
        const code39: PdfCode39Barcode = new PdfCode39Barcode('CODE39$', this.createLinearBarcodeOptions());
        code39.draw(page, { x: barcodeX, y: 80 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 80, 'Code39', '0-9, A-Z, -, ., $, /, +, %, SPACE');
        this.drawSeparator(graphics, pen, pageWidth, 150);
        this.drawText(graphics, 'Code39 Extended Barcode', headingFont, brush, barcodeX, 165, 190, 20);
        const code39Extended: PdfCode39ExtendedBarcode = new PdfCode39ExtendedBarcode('CODE39Ext', this.createLinearBarcodeOptions());
        code39Extended.draw(page, { x: barcodeX, y: 190 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 200, 'Code39 Extended', 'All 128 ASCII characters');
        this.drawSeparator(graphics, pen, pageWidth, 260);
        this.drawText(graphics, 'Code11 Barcode', headingFont, brush, barcodeX, 275, 170, 20);
        const code11: PdfCode11Barcode = new PdfCode11Barcode('012345678', this.createLinearBarcodeOptions());
        code11.draw(page, { x: barcodeX, y: 300 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 310, 'Code11', '0-9 and dash (-)');
        this.drawSeparator(graphics, pen, pageWidth, 370);
        this.drawText(graphics, 'Codabar Barcode', headingFont, brush, barcodeX, 385, 170, 20);
        const codabar: PdfCodabarBarcode = new PdfCodabarBarcode('0123', this.createLinearBarcodeOptions());
        codabar.draw(page, { x: barcodeX, y: 410 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 420, 'Codabar', '0-9, -, $, :, /, ., +');
        this.drawSeparator(graphics, pen, pageWidth, 480);
        this.drawText(graphics, 'Code32 Barcode', headingFont, brush, barcodeX, 495, 170, 20);
        const code32: PdfCode32Barcode = new PdfCode32Barcode('01234567', this.createLinearBarcodeOptions());
        code32.draw(page, { x: barcodeX, y: 520 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 530, 'Code32', '0-9');
        this.drawSeparator(graphics, pen, pageWidth, 590);
        this.drawText(graphics, 'Code93 Barcode', headingFont, brush, barcodeX, 605, 170, 20);
        const code93: PdfCode93Barcode = new PdfCode93Barcode('ABC 123456', this.createLinearBarcodeOptions());
        code93.draw(page, { x: barcodeX, y: 630 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 640, 'Code93', '0-9, A-Z, -, ., $, /, +, %, SPACE');
    }

    // Draws the second page of 1D barcodes (Code93 Extended, Code128 A/B/C, UPC-A, EAN-13 and EAN-8).
    private drawLinearBarcodePageTwo(pdfDocument: PdfDocument, brush: PdfBrush, pen: PdfPen, titleFont: PdfFont, headingFont: PdfFont, contentFont: PdfFont): void {
        const page: PdfPage = pdfDocument.addPage();
        const graphics: PdfGraphics = page.graphics;
        const pageWidth: number = graphics.clientSize.width;
        this.drawCenteredTitle(graphics, pageWidth, '1D/Linear Barcodes', titleFont, brush);
        this.drawText(graphics, 'Code93 Extended Barcode', headingFont, brush, barcodeX, 40, 190, 20);
        const code93Extended: PdfCode93ExtendedBarcode = new PdfCode93ExtendedBarcode('(abc) 123456', {
            barHeight: 45,
            narrowBarWidth: 0.7,
            textGap: 2,
            foreColor: blackColor,
            backColor: whiteColor
        });
        code93Extended.draw(page, { x: barcodeX, y: 65 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 65, 'Code93 Extended', 'All 128 ASCII characters');
        this.drawSeparator(graphics, pen, pageWidth, 135);
        this.drawText(graphics, 'Code128 A Barcode', headingFont, brush, barcodeX, 150, 170, 20);
        const code128A: PdfCode128ABarcode = new PdfCode128ABarcode('ABCD 12345', this.createLinearBarcodeOptions());
        code128A.draw(page, { x: barcodeX, y: 175 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 175, 'Code128 A', 'ASCII values 0 to 95');
        this.drawSeparator(graphics, pen, pageWidth, 235);
        this.drawText(graphics, 'Code128 B Barcode', headingFont, brush, barcodeX, 250, 170, 20);
        const code128B: PdfCode128BBarcode = new PdfCode128BBarcode('12345 abcd', this.createLinearBarcodeOptions());
        code128B.draw(page, { x: barcodeX, y: 275 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 275, 'Code128 B', 'ASCII values 32 to 127');
        this.drawSeparator(graphics, pen, pageWidth, 335);
        this.drawText(graphics, 'Code128 C Barcode', headingFont, brush, barcodeX, 350, 170, 20);
        const code128C: PdfCode128CBarcode = new PdfCode128CBarcode('001122334455', this.createLinearBarcodeOptions());
        code128C.draw(page, { x: barcodeX, y: 375 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 375, 'Code128 C', '0-9 in digit pairs');
        this.drawSeparator(graphics, pen, pageWidth, 435);
        // Drawing UPC-A barcode.
        this.drawText(graphics, 'UPC-A Barcode', headingFont, brush, barcodeX, 450, 170, 20);
        const upcBarcode: PdfUpcABarcode = new PdfUpcABarcode('01234567890', this.createLinearBarcodeOptions());
        upcBarcode.draw(page, { x: barcodeX, y: 475 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 475, 'UPC-A', '0-9');
        this.drawSeparator(graphics, pen, pageWidth, 535);
        this.drawText(graphics, 'EAN-13 Barcode', headingFont, brush, barcodeX, 550, 170, 20);
        const ean13: PdfEan13Barcode = new PdfEan13Barcode('012345678910', this.createLinearBarcodeOptions());
        ean13.draw(page, { x: barcodeX, y: 575 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 575, 'EAN-13', '0-9');
        this.drawSeparator(graphics, pen, pageWidth, 635);
        this.drawText(graphics, 'EAN-8 Barcode', headingFont, brush, barcodeX, 650, 170, 20);
        const ean8: PdfEan8Barcode = new PdfEan8Barcode('0123456', this.createLinearBarcodeOptions());
        ean8.draw(page, { x: barcodeX, y: 675 });
        this.drawBarcodeInformation(graphics, brush, contentFont, detailsX, 675, 'EAN-8', '0-9');
    }

    // Fetches an image file from the given URL as raw bytes.
    private async readImageBytes(fileUrl: string, fileName: string): Promise<Uint8Array> {
        const response: Response = await fetch(fileUrl, { cache: 'no-cache' });
        if (!response.ok) {
            throw new Error('Unable to load ' + fileName + ': ' + response.status + ' ' + response.statusText);
        }
        return new Uint8Array(await response.arrayBuffer());
    }

    // Creates the shared dimension options for all 1D barcodes.
    private createLinearBarcodeOptions(): { barHeight: number, narrowBarWidth: number, textGap: number, foreColor: { r: number, g: number, b: number }, backColor: { r: number, g: number, b: number } } {
        return {
            barHeight: 45,
            narrowBarWidth: 1,
            textGap: 2,
            foreColor: blackColor,
            backColor: whiteColor
        };
    }

    // Draws the type and allowed characters text beside a 1D barcode.
    private drawBarcodeInformation(graphics: PdfGraphics, brush: PdfBrush, font: PdfFont, x: number, y: number, barcodeType: string, allowedCharacters: string): void {
        this.drawText(graphics, `Type : ${barcodeType}`, font, brush, x, y, 265, 15);
        this.drawText(graphics, `Allowed Characters : ${allowedCharacters}`, font, brush, x, y + 20, 265, 35);
    }

    // Draws a horizontally centered page title.
    private drawCenteredTitle(graphics: PdfGraphics, pageWidth: number, text: string, font: PdfFont, brush: PdfBrush): void {
        const estimatedTextWidth: number = text.length * 8;
        const titleX: number = (pageWidth - estimatedTextWidth) / 2;
        graphics.drawString(text, font, { x: Math.max(0, titleX), y: 10, width: estimatedTextWidth + 20, height: 25 }, brush);
    }

    // Draws a single text line at the given bounds.
    private drawText(graphics: PdfGraphics, text: string, font: PdfFont, brush: PdfBrush, x: number, y: number, width: number, height: number): void {
        graphics.drawString(text, font, { x, y, width, height }, brush);
    }

    // Draws a horizontal separator line across the page.
    private drawSeparator(graphics: PdfGraphics, pen: PdfPen, pageWidth: number, y: number): void {
        graphics.drawLine(pen, { x: 0, y: y }, { x: pageWidth, y: y });
    }
}