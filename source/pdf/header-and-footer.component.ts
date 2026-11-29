import { Component } from '@angular/core';
import { PdfBitmap, PdfBrush, PdfDocument, PdfFontFamily, PdfFontStyle, PdfPage, PdfPageTemplateElement, PdfPen, PdfStandardFont, PdfStringFormat, PdfTextAlignment, PdfVerticalAlignment, Rectangle } from '@syncfusion/ej2-pdf';
interface ContentLine {
  type: string;
  text: string;
}
@Component({
  selector: 'control-content',
  templateUrl: './header-and-footer.html',
  standalone: true
})
export class HeaderAndFooterComponent {
  /**
   * Returns the actual client bounds of the PDF page.
   *
   * @param page PDF page.
   * @returns Actual page bounds.
   */
  // Get the actual bounds of the PDF page
  private getClientBounds(page: PdfPage): Rectangle {
    const bounds = page._getActualBounds(page._pageSettings);
    return { x: bounds[0], y: bounds[1], width: bounds[2], height: bounds[3] };
  }
  /**
   * Fetches text content from the specified path.
   *
   * @param filePath Path of the text file.
   * @returns Text content loaded from the file.
   */
  // Fetch and return text content from the specified file path
  private async fetchTextContent(filePath: string): Promise<string> {
    const response = await fetch(filePath, { cache: 'no-cache' });
    if (!response.ok) {
      throw new Error(`Failed to load text from ${filePath}: ${response.status} ${response.statusText}`);
    }
    return response.text();
  }
  /**
   * Fetches an image and converts it into a Uint8Array.
   *
   * @param imagePath Path of the image file.
   * @returns Image data as a Uint8Array.
   */
  // Fetch image and convert it to Uint8Array format
  private async fetchImageAsUint8Array(imagePath: string): Promise<Uint8Array> {
    const response = await fetch(imagePath, { cache: 'no-cache' });
    if (!response.ok) {
      throw new Error(`Failed to load image from ${imagePath}: ${response.status} ${response.statusText}`);
    }
    return new Uint8Array(await response.arrayBuffer());
  }
  /**
   * Parses the fetched content into page sections.
   *
   * The content marker is removed and stored as the line type.
   * For example:
   * [PAGE_TITLE]Title becomes:
   * { type: 'PAGE_TITLE', text: 'Title' }
   *
   * @param content Text content to parse.
   * @returns Parsed content grouped by page.
   */
  // Parse content into sections separated by [PAGE] markers
  private parsePages(content: string): ContentLine[][] {
    return content
      .split('[PAGE]')
      .map(part => part.trim())
      .filter(part => part.length > 0)
      .map(part =>
        part.split(/\r?\n/)
          .map(line => line.trim())
          .filter(line => line.length > 0)
          .map(line => {
            const match = line.match(/^\[([A-Z_]+)\](.*)$/);
            return match ? { type: match[1], text: match[2].trim() } : { type: 'BODY', text: line };
          })
      );
  }
  /**
   * Creates and downloads the PDF document with headers
   * and footers.
   *
   * @returns Promise that resolves after PDF generation.
   */
  // Generate PDF document with headers, footers, and formatted content
  public async createHeadersAndFooters(): Promise<void> {
    const document = new PdfDocument();
    try {
      // Fetch image and text content from remote resources
      const baseUrl = 'https://document.syncfusion.com/content/pdf-resources/';
      const imageBytes = await this.fetchImageAsUint8Array(baseUrl + 'Organized_work.png');
      const content = await this.fetchTextContent(baseUrl + 'Organized_work.txt');
      const pageSections = this.parsePages(content);
      // Set document metadata
      document.setDocumentInformation({
        title: 'Effective Work Planning',
        author: 'Documentation Team',
        subject: 'Strategies for planning, coordination, and continuous improvement',
        keywords: 'planning, coordination, quality, risk, improvement',
        creator: 'PDF Header and Footer Sample',
        producer: 'PDF Document Generator',
        language: 'en-us'
      });

      // Initialize page dimensions and layout parameters
      const firstPage = document.addPage();
      const pageBounds = this.getClientBounds(firstPage);
      const pageWidth = pageBounds.width;
      const headerHeight = 72;
      const footerHeight = 42;
      // Define color brushes for PDF elements
      const navyBrush = new PdfBrush({ r: 28, g: 53, b: 86 });
      const blueBrush = new PdfBrush({ r: 35, g: 65, b: 110 });
      const orangeBrush = new PdfBrush({ r: 232, g: 142, b: 45 });
      const pageBrush = new PdfBrush({ r: 239, g: 244, b: 249 });
      const whiteBrush = new PdfBrush({ r: 255, g: 255, b: 255 });
      const blackBrush = new PdfBrush({ r: 25, g: 35, b: 45 });
      const grayBrush = new PdfBrush({ r: 85, g: 95, b: 105 });
      const lightBlueBrush = new PdfBrush({ r: 230, g: 238, b: 247 });
      const highlightBrush = new PdfBrush({ r: 250, g: 244, b: 232 });
      const headerSubtitleBrush = new PdfBrush({ r: 205, g: 218, b: 232 });
      // Define pen styles for borders and lines
      const whitePen = new PdfPen({ r: 255, g: 255, b: 255 }, 1);
      const bluePen = new PdfPen({ r: 35, g: 65, b: 110 }, 1);
      const checkpointPen = new PdfPen({ r: 35, g: 65, b: 110 }, 3);
      // Create header template for all pages
      const header = new PdfPageTemplateElement({ width: pageWidth, height: headerHeight });
      const headerTitleFont = new PdfStandardFont(PdfFontFamily.helvetica, 15, PdfFontStyle.bold);
      const headerSubtitleFont = new PdfStandardFont(PdfFontFamily.helvetica, 8);
      const headerFormat = new PdfStringFormat();
      headerFormat.alignment = PdfTextAlignment.left;
      headerFormat.lineAlignment = PdfVerticalAlignment.middle;
      // Draw header background and elements
      header.graphics.drawRectangle({ x: 0, y: 0, width: pageWidth, height: headerHeight }, navyBrush);
      header.graphics.drawRectangle({ x: pageWidth - 112, y: 0, width: 112, height: headerHeight }, orangeBrush);
      header.graphics.drawImage(new PdfBitmap(imageBytes), { x: pageWidth - 91, y: 7, width: 58, height: 58 });
      header.graphics.drawString('Effective Work Planning', headerTitleFont, 
        { x: 28, y: 13, width: pageWidth - 165, height: 24 }, whiteBrush, headerFormat);
      header.graphics.drawString('Strategies for Planning, Coordination, and Continuous Improvement', 
        headerSubtitleFont, { x: 28, y: 39, width: pageWidth - 165, height: 15 }, headerSubtitleBrush, headerFormat);
      header.graphics.drawLine(whitePen, { x: 28, y: headerHeight - 8 }, { x: pageWidth - 135, y: headerHeight - 8 });
      document.template.top = { template: header };
      // Create additional pages for content sections
      const pages: PdfPage[] = [firstPage];
      for (let i = 1; i < pageSections.length; i++) {
        pages.push(document.addPage());
      }

      // Define fonts for various text elements
      const footerFont = new PdfStandardFont(PdfFontFamily.helvetica, 8);
      const sectionFont = new PdfStandardFont(PdfFontFamily.helvetica, 8, PdfFontStyle.bold);
      const bodyFont = new PdfStandardFont(PdfFontFamily.helvetica, 10);
      const boldFont = new PdfStandardFont(PdfFontFamily.helvetica, 10, PdfFontStyle.bold);
      const italicFont = new PdfStandardFont(PdfFontFamily.helvetica, 10, PdfFontStyle.italic);
      const underlineFont = new PdfStandardFont(PdfFontFamily.helvetica, 10, PdfFontStyle.underline);
      const pageTitleFont = new PdfStandardFont(PdfFontFamily.helvetica, 17, PdfFontStyle.bold);
      const headingFont = new PdfStandardFont(PdfFontFamily.helvetica, 12, PdfFontStyle.bold);
      const checkpointFont = new PdfStandardFont(PdfFontFamily.helvetica, 9, PdfFontStyle.italic);
      const pageIndexFont = new PdfStandardFont(PdfFontFamily.helvetica, 12, PdfFontStyle.bold);
      // Define text alignment formats for different elements
      const pageNumberFormat = new PdfStringFormat();
      pageNumberFormat.alignment = PdfTextAlignment.right;
      pageNumberFormat.lineAlignment = PdfVerticalAlignment.middle;
      const bodyFormat = new PdfStringFormat();
      bodyFormat.alignment = PdfTextAlignment.justify;
      const leftFormat = new PdfStringFormat(PdfTextAlignment.left);

      // Draw background, page numbers, and footers on each page
      pages.forEach((currentPage, pageIndex) => {
        const graphics = currentPage.graphics;
        const clientWidth = graphics.clientSize.width;
        const clientHeight = graphics.clientSize.height;
        const footerY = clientHeight - footerHeight;

        // Draw page background
        graphics.drawRectangle({ x: 0, y: 0, width: clientWidth, height: clientHeight }, pageBrush);
        graphics.drawRectangle({ x: 20, y: 12, width: clientWidth - 40, height: footerY - 18 }, whiteBrush);
        graphics.drawRectangle({ x: 20, y: 12, width: 9, height: footerY - 18 }, navyBrush);
        graphics.drawRectangle({ x: clientWidth - 76, y: 12, width: 56, height: 25 }, orangeBrush);
        graphics.drawString(`0${pageIndex + 1}`, pageIndexFont, 
          { x: clientWidth - 66, y: 16, width: 36, height: 15 }, whiteBrush, leftFormat);
        // Draw footer background and elements
        graphics.drawRectangle({ x: 0, y: footerY, width: clientWidth, height: footerHeight }, navyBrush);
        graphics.drawRectangle({ x: 0, y: footerY, width: 10, height: footerHeight }, orangeBrush);
        graphics.drawString('Effective Work Planning', footerFont,
          { x: 25, y: footerY + 12, width: 190, height: 18 }, whiteBrush);
        graphics.drawString(`Page ${pageIndex + 1} of ${pages.length}`, footerFont,
          { x: clientWidth - 125, y: footerY + 12, width: 100, height: 18 }, whiteBrush, pageNumberFormat);
      });

      // Draw parsed content on each page
      pageSections.forEach((lines, pageIndex) => {
        const currentPage = pages[pageIndex];
        const contentX = 47;
        const contentWidth = pageWidth - 94;
        let y = 24;

        // Draw section header
        currentPage.graphics.drawRectangle({ x: contentX, y: y, width: 92, height: 18 }, orangeBrush);
        currentPage.graphics.drawString(`SECTION ${pageIndex + 1}`, sectionFont,
          { x: contentX + 8, y: y + 3, width: 76, height: 12 }, whiteBrush, leftFormat);
        y += 31;

        // Render each content line with appropriate formatting
        lines.forEach(line => {
          // Apply default text styles
          let font: PdfStandardFont = bodyFont;
          let brush: PdfBrush = blackBrush;
          let height: number = 38;
          let spacing: number = 7;
          let format: PdfStringFormat = bodyFormat;

          // Override styles based on content type
              switch (line.type) {
                case 'PAGE_TITLE':
                  font = pageTitleFont;
                  brush = blueBrush;
                  height = 30;
                  spacing = 10;
                  format = leftFormat;
                  break;
                case 'HEADING':
                  font = headingFont;
                  brush = blueBrush;
                  height = 23;
                  spacing = 5;
                  format = leftFormat;
                  break;
                case 'BOLD':
                  font = boldFont;
                  height = 30;
                  break;
                case 'ITALIC':
                  font = italicFont;
                  brush = grayBrush;
                  height = 30;
                  break;
                case 'UNDERLINE':
                  font = underlineFont;
                  height = 30;
                  break;
                case 'INTRO':
                  font = italicFont;
                  brush = grayBrush;
                  height = 42;
                  spacing = 11;
                  break;
                case 'CHECKPOINT':
                  font = checkpointFont;
                  brush = blueBrush;
                  height = 45;
                  spacing = 10;
                  break;
                default:
                  height = 42;
                  break;
              }
          // Render content based on line type
          if (line.type === 'HEADING') {
            currentPage.graphics.drawRectangle({ x: contentX, y: y + 2, width: 4, height: height - 4 }, orangeBrush);
            currentPage.graphics.drawString(line.text, font, 
              { x: contentX + 12, y: y, width: contentWidth - 12, height: height }, brush, format);
          } else if (line.type === 'CHECKPOINT') {
            currentPage.graphics.drawRectangle({ x: contentX, y: y, width: contentWidth, height: height }, lightBlueBrush);
            currentPage.graphics.drawLine(checkpointPen, { x: contentX, y: y }, { x: contentX, y: y + height });
            currentPage.graphics.drawString(line.text, font,
              { x: contentX + 13, y: y + 6, width: contentWidth - 26, height: height - 12 }, brush, format);
          } else if (line.type === 'BOLD') {
            currentPage.graphics.drawRectangle({ x: contentX, y: y, width: contentWidth, height: height }, highlightBrush);
            currentPage.graphics.drawString(line.text, font,
              { x: contentX + 11, y: y + 4, width: contentWidth - 22, height: height - 8 }, brush, format);
          } else {
            currentPage.graphics.drawString(line.text, font,
              { x: contentX, y: y, width: contentWidth, height: height }, brush, format);
          }
          y += height + spacing;
        });

        // Draw separator line at bottom of content
        const separatorY = currentPage.graphics.clientSize.height - footerHeight - 18;
        currentPage.graphics.drawLine(bluePen, { x: contentX, y: separatorY }, 
          { x: currentPage.graphics.clientSize.width - 47, y: separatorY });
      });
      // Save the generated PDF document
      document.save('HeadersAndFooters.pdf');
    } catch (error) {
      console.error('Failed to generate the report PDF:', error);
    } finally {
      document.destroy();
    }
  }
}