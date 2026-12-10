import { AfterViewInit, Component } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { PdfBitmap, PdfBrush, PdfDocument, PdfFontFamily, PdfFontStyle, PdfListItemCollection, PdfNumberStyle, PdfOrderedList, PdfPen, PdfStringFormat, PdfUnorderedList, PdfUnorderedListStyle } from '@syncfusion/ej2-pdf';
@Component({
    selector: 'control-content',
    templateUrl: './bullets-and-lists.html',
    standalone: true
})
export class BulletsListsPdfComponent implements AfterViewInit {
    // Fetch image from URL and convert to Uint8Array
    private async fetchImageAsUint8Array(url: string): Promise<Uint8Array> {
        const response = await fetch(url);
        if (!response.ok) {
            throw new Error(`Failed to fetch the image from ${url}: ${response.status} ${response.statusText}`);
        }
        return new Uint8Array(await response.arrayBuffer());
    }
    // Initialize the Generate PDF button on component load
    public ngAfterViewInit(): void {
        const button = new Button();
        button.appendTo('#successbtn');
        button.element.onclick = async () => {
            button.disabled = true;
            const pdf = new PdfDocument();
            try {
                // Initialize page dimensions
                const page = pdf.addPage();
                const pageWidth = page.graphics.clientSize.width;
                const pageHeight = page.graphics.clientSize.height;
                const contentWidth = pageWidth - 70;

                // Define fonts for different text elements
                const titleFont = pdf.embedFont(PdfFontFamily.helvetica, 20, PdfFontStyle.bold);
                const subtitleFont = pdf.embedFont(PdfFontFamily.helvetica, 10, PdfFontStyle.regular);
                const sectionFont = pdf.embedFont(PdfFontFamily.helvetica, 12, PdfFontStyle.bold);
                const listFont = pdf.embedFont(PdfFontFamily.helvetica, 10, PdfFontStyle.regular);
                const nestedListFont = pdf.embedFont(PdfFontFamily.helvetica, 9, PdfFontStyle.italic);
                const badgeFont = pdf.embedFont(PdfFontFamily.helvetica, 8, PdfFontStyle.bold);
                const footerFont = pdf.embedFont(PdfFontFamily.helvetica, 8, PdfFontStyle.italic);
                // Define color brushes for PDF elements
                const whiteBrush = new PdfBrush({ r: 255, g: 255, b: 255 });
                const blackBrush = new PdfBrush({ r: 0, g: 0, b: 0 });
                const darkBlueBrush = new PdfBrush({ r: 24, g: 74, b: 124 });
                const tealBrush = new PdfBrush({ r: 0, g: 121, b: 107 });
                const darkGrayBrush = new PdfBrush({ r: 55, g: 55, b: 55 });
                const pageBackgroundBrush = new PdfBrush({ r: 248, g: 251, b: 250 });
                const headerBackgroundBrush = new PdfBrush({ r: 19, g: 78, b: 94 });
                const lightTealBrush = new PdfBrush({ r: 223, g: 242, b: 239 });
                const paleBlueBrush = new PdfBrush({ r: 230, g: 240, b: 248 });
                const footerBackgroundBrush = new PdfBrush({ r: 231, g: 243, b: 241 });
                const decorativeTealBrush = new PdfBrush({ r: 26, g: 148, b: 132 });
                const decorativeBlueBrush = new PdfBrush({ r: 54, g: 116, b: 166 });
                // Define pen styles for borders and lines
                const borderPen = new PdfPen({ r: 195, g: 219, b: 216 }, 0.75);
                const badgePen = new PdfPen({ r: 0, g: 121, b: 107 }, 0.5);
                // Draw brochure background and header design elements
                page.graphics.drawRectangle({ x: 0, y: 0, width: pageWidth, height: pageHeight }, undefined, pageBackgroundBrush);
                page.graphics.drawRectangle({ x: 0, y: 0, width: pageWidth, height: 100 }, undefined, headerBackgroundBrush);
                page.graphics.drawRectangle({ x: 0, y: 100, width: 8, height: pageHeight - 100 }, undefined, decorativeTealBrush);
                page.graphics.drawEllipse({ x: pageWidth - 88, y: -28, width: 112, height: 112 }, undefined, decorativeTealBrush);
                page.graphics.drawEllipse({ x: pageWidth - 51, y: 48, width: 46, height: 46 }, undefined, decorativeBlueBrush);
                page.graphics.drawEllipse({ x: pageWidth - 112, y: 63, width: 21, height: 21 }, undefined, lightTealBrush);
                page.graphics.drawRectangle({ x: 8, y: 100, width: pageWidth - 8, height: 4 }, undefined, decorativeTealBrush);
                // Draw header title and subtitle
                page.graphics.drawString('SMART TRAVEL PLANNER', titleFont,
                    { x: 28, y: 22, width: pageWidth - 155, height: 28 }, whiteBrush);
                page.graphics.drawString('Plan with confidence. Pack with purpose. Travel responsibly.', subtitleFont,
                    { x: 29, y: 58, width: pageWidth - 175, height: 20 }, lightTealBrush);
                // Configure list formatting and spacing
                const listFormat = new PdfStringFormat();
                listFormat.lineSpacing = 4;
                const sectionGap = 10;
                const sectionHeadingHeight = 24;

                // Helper function to draw styled section headings
                const drawSectionHeading = (sectionNumber: string, sectionTitle: string, y: number, backgroundBrush: PdfBrush) => {
                    page.graphics.drawRoundedRectangle({ x: 25, y: y, width: pageWidth - 50, height: sectionHeadingHeight }, 5, borderPen, backgroundBrush);
                    page.graphics.drawRoundedRectangle({ x: 30, y: y + 4, width: 28, height: 16 }, 4, badgePen, tealBrush);
                    page.graphics.drawString(sectionNumber, badgeFont, { x: 37, y: y + 7, width: 17, height: 10 }, whiteBrush);
                    page.graphics.drawString(sectionTitle, sectionFont, { x: 67, y: y + 5, width: contentWidth - 45, height: 16 }, darkBlueBrush);
                };

                // Track vertical position for content layout
                let currentY = 120;
                // Section 1: Before You Travel (Numbered list)
                drawSectionHeading('01', 'Before You Travel', currentY, paleBlueBrush);
                currentY += sectionHeadingHeight + 8;
                const preparationItems = new PdfListItemCollection([
                    'Choose the destination and confirm the travel dates.',
                    'Prepare a realistic budget for transport, accommodation, food, and activities.',
                    'Book transportation and accommodation in advance.',
                    'Verify identification documents, permits, and destination requirements.',
                    'Create a flexible itinerary and share it with a trusted contact.'
                ]);
                const preparationList = new PdfOrderedList(preparationItems, {
                    brush: blackBrush, font: listFont, format: listFormat, indent: 15, textIndent: 10, style: PdfNumberStyle.numeric
                });
                const preparationResult = preparationList.draw(page, { x: 42, y: currentY, width: pageWidth - 72, height: pageHeight - currentY });
                currentY = preparationResult.bounds.y + preparationResult.bounds.height + sectionGap;
                // Section 2: Packing Essentials (Bulleted list with nested items)
                drawSectionHeading('02', 'Packing Essentials', currentY, lightTealBrush);
                currentY += sectionHeadingHeight + 8;
                const packingCategories = new PdfListItemCollection(['Travel documents', 'Clothing and personal items', 'Technology and accessories']);
                const packingList = new PdfUnorderedList(packingCategories, {
                    brush: blackBrush, font: listFont, format: listFormat, indent: 15, textIndent: 10, style: PdfUnorderedListStyle.disk
                });

                // Add nested items for Travel documents
                const documentList = new PdfUnorderedList(
                    new PdfListItemCollection(['Passport, identification card, and required permits', 'Transportation and accommodation confirmations', 'Emergency contacts and travel insurance details']),
                    { brush: darkGrayBrush, font: nestedListFont, format: listFormat, indent: 22, textIndent: 10, style: PdfUnorderedListStyle.circle }
                );
                packingList.items.at(0).subList = documentList;

                // Add nested items for Clothing and personal items
                const clothingList = new PdfUnorderedList(
                    new PdfListItemCollection(['Weather-appropriate and comfortable clothing', 'Reusable water bottle and personal care essentials', 'Compact first-aid supplies and required medication']),
                    { brush: darkGrayBrush, font: nestedListFont, format: listFormat, indent: 22, textIndent: 10, style: PdfUnorderedListStyle.circle }
                );
                packingList.items.at(1).subList = clothingList;

                // Add nested items for Technology and accessories
                const technologyList = new PdfUnorderedList(
                    new PdfListItemCollection(['Mobile phone, charger, and portable power bank', 'Universal travel adapter and charging cables', 'Offline maps, digital tickets, and document backups']),
                    { brush: darkGrayBrush, font: nestedListFont, format: listFormat, indent: 22, textIndent: 10, style: PdfUnorderedListStyle.circle }
                );
                packingList.items.at(2).subList = technologyList;
                const packingResult = packingList.draw(page, { x: 42, y: currentY, width: pageWidth - 72, height: pageHeight - currentY });
                currentY = packingResult.bounds.y + packingResult.bounds.height + sectionGap;
                // Section 3: Travel Responsibly (Custom marker list with fallback)
                drawSectionHeading('03', 'Travel Responsibly', currentY, paleBlueBrush);
                currentY += sectionHeadingHeight + 8;
                const responsibleTravelItems = [
                    'Support local businesses, guides, markets, and community-based experiences.',
                    'Carry reusable essentials and avoid unnecessary single-use items.',
                    'Respect local customs, public spaces, wildlife, and natural environments.',
                    'Use public transportation, shared mobility, or walking whenever practical.'
                ];

                try {
                    // Attempt to use custom marker image
                    const imageData = await this.fetchImageAsUint8Array('https://document.syncfusion.com/content/pdf-resources/Travel-Marker.png');
                    const markerImage = new PdfBitmap(imageData);
                    const markerSize = 16;
                    const markerX = 46;
                    const textX = 70;
                    const itemHeight = 25;

                    // Render items with custom marker images
                    for (let i = 0; i < responsibleTravelItems.length; i++) {
                        page.graphics.drawImage(markerImage, { x: markerX, y: currentY, width: markerSize, height: markerSize });
                        page.graphics.drawString(responsibleTravelItems[i], listFont, { x: textX, y: currentY, width: pageWidth - textX - 24, height: itemHeight }, blackBrush);
                        currentY += itemHeight;
                    }
                } catch (imageError) {
                    // Fall back to default list if image fails
                    console.warn('The custom list marker could not be loaded. The default disk marker will be used.', imageError);
                    const fallbackList = new PdfUnorderedList(new PdfListItemCollection(responsibleTravelItems), {
                        brush: blackBrush, font: listFont, format: listFormat, indent: 18, textIndent: 12, style: PdfUnorderedListStyle.disk
                    });
                    const fallbackResult = fallbackList.draw(page, { x: 42, y: currentY, width: pageWidth - 72, height: pageHeight - currentY });
                    currentY = fallbackResult.bounds.y + fallbackResult.bounds.height;
                }
                // Draw footer with decorative border and message
                page.graphics.drawRectangle({ x: 8, y: pageHeight - 42, width: pageWidth - 8, height: 42 }, undefined, footerBackgroundBrush);
                page.graphics.drawRectangle({ x: 8, y: pageHeight - 42, width: pageWidth - 8, height: 1 }, undefined, decorativeTealBrush);
                page.graphics.drawString('Good planning creates more time for meaningful experiences.', footerFont,
                    { x: 28, y: pageHeight - 27, width: pageWidth - 90, height: 15 }, darkBlueBrush);

                // Save the generated PDF document
                pdf.save('SmartTravelPlanner.pdf');
            } catch (error) {
                console.error('An error occurred while generating the PDF document.', error);
            } finally {
                pdf.destroy();
                button.disabled = false;
            }
        };
    }
}