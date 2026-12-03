import { Component, OnInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { PdfDocument, PdfPage, PdfGraphics, PdfStandardFont, PdfBrush, PdfPen, PdfFontFamily, PdfFontStyle, PdfLineJoin, PdfShapeElement, PdfShapeType, PdfLayoutFormat, PdfLayoutType, PdfLayoutBreakType } from '@syncfusion/ej2-pdf';

@Component({
	selector: 'shapes-pdf',
	templateUrl: './shapes.html',
	standalone: true,
})
export class ShapesPdfComponent implements OnInit {

	// Angular lifecycle hook (PDF generation is triggered manually from UI)
	ngOnInit(): void { }

	/**
	 * Generates a PDF that demonstrates various drawing primitives:
	 * polygon, pie segments, arcs, rectangle, ellipses spanning pages,
	 * and transparent rectangles.
	 */
	ngAfterViewInit(): void {
		let button: Button = new Button({}, '#shapebtn');
		button.element.onclick = (): void => {
			// Create a new PDF document instance (in-memory)
			const doc = new PdfDocument();
			// Add the first page with default settings
			const page: PdfPage = doc.addPage();
			// Graphics context for drawing on page 1
			const g: PdfGraphics = page.graphics;
			// ---------- Fonts and brushes ----------
			const headerFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 14, PdfFontStyle.bold);
			const darkBlueBrush = new PdfBrush({ r: 0, g: 0, b: 139 });
			const greenBrush = new PdfBrush({ r: 0, g: 128, b: 0 });
			const brownBrush = new PdfBrush({ r: 165, g: 42, b: 42 });
			// Brown rounded pen used by the polygon and pie sections.
			const brownPen = new PdfPen({ r: 165, g: 42, b: 42 }, 10, { lineJoin: PdfLineJoin.round });
			// ---------- Polygon ----------
			// Compute vertex points for a regular 16-sided polygon
			const polygonPoints = this.makeRegularPolygon(140, 140, 100, 16);
			g.drawString('Polygon', headerFont, { x: 50, y: 0, width: 100, height: 100 }, darkBlueBrush);
			g.drawPolygon(polygonPoints, brownPen, greenBrush);
			// ---------- Pie ----------
			// Draw three pie slices forming a circle
			const pieBounds = { x: 20, y: 280, width: 200, height: 200 };
			g.drawString('Pie shape', headerFont, { x: 50, y: 250, width: 100, height: 100 }, darkBlueBrush);
			g.drawPie(pieBounds, 180, 60, brownPen, greenBrush);
			g.drawPie(pieBounds, 360 - 60, 60, brownPen, greenBrush);
			g.drawPie(pieBounds, 60, 60, brownPen, greenBrush);
			// ---------- Arcs ----------
			// Draw four arcs forming a circle with alternating colors
			g.drawString('Arcs', headerFont, { x: 330, y: 0, width: 100, height: 100 }, darkBlueBrush);
			const arcBounds = { x: 310, y: 40, width: 200, height: 200 };
			g.drawArc(arcBounds, 0, 90, new PdfPen({ r: 165, g: 42, b: 42 }, 11));
			g.drawArc({ x: arcBounds.x - 10, y: arcBounds.y, width: arcBounds.width, height: arcBounds.height }, 90, 90, new PdfPen({ r: 0, g: 100, b: 0 }, 11));
			g.drawArc({ x: arcBounds.x - 10, y: arcBounds.y - 10, width: arcBounds.width, height: arcBounds.height }, 180, 90, new PdfPen({ r: 165, g: 42, b: 42 }, 11));
			g.drawArc({ x: arcBounds.x, y: arcBounds.y - 10, width: arcBounds.width, height: arcBounds.height }, 270, 90, new PdfPen({ r: 0, g: 100, b: 0 }, 11));
			// ---------- Rectangle ----------
			// Draw a simple rectangle with brown stroke and green fill
			const rectBounds = { x: 310, y: 280, width: 200, height: 100 };
			g.drawString('Simple Rectangle', headerFont, { x: 310, y: 255, width: 150, height: 100 }, darkBlueBrush);
			g.drawRectangle(rectBounds, new PdfPen({ r: 165, g: 42, b: 42 }, 11), greenBrush);
			// ---------- Pagination & Ellipse ----------
			// Draw ellipses that paginate across exactly two pages
			g.drawString('Shape with pagination', headerFont, { x: 310, y: 395, width: 200, height: 30 }, darkBlueBrush);
			const layoutFormat: PdfLayoutFormat = new PdfLayoutFormat();
			layoutFormat.layout = PdfLayoutType.paginate;
			layoutFormat.break = PdfLayoutBreakType.fitPage;
			const brownEllipse: PdfShapeElement = {
				shape: { type: PdfShapeType.Ellipse, bounds: { x: 300, y: 430, width: 160, height: 1060 } },
				brush: brownBrush,
				layoutFormat: { layoutType: layoutFormat.layout, breakType: layoutFormat.break }
			};
			const greenEllipse: PdfShapeElement = {
				shape: { type: PdfShapeType.Ellipse, bounds: { x: 320, y: 460, width: 160, height: 1060 } },
				brush: greenBrush,
				layoutFormat: { layoutType: layoutFormat.layout, breakType: layoutFormat.break }
			};
			page.drawShapeElement(brownEllipse);
			page.drawShapeElement(greenEllipse);
			// ---------- Transparent Rectangles ----------
			// Draw overlapping transparent rectangles on the last page
			const page2 = doc.getPage(doc.pageCount - 1);
			const g2 = page2.graphics;
			g2.drawString('Transparent Rectangles', headerFont, { x: 50, y: 80, width: 200, height: 100 }, darkBlueBrush);
			// Start rectangle position and size (subsequent rectangles shift diagonally)
			let r = { x: 10, y: 150, width: 100, height: 100 };
			let p = new PdfPen({ r: 0, g: 0, b: 0 }, 1);
			g2.drawRectangle(r, p, new PdfBrush({ r: 0, g: 100, b: 0 }));
			// Layer rectangles with decreasing transparency
			r = { x: r.x + 20, y: r.y + 20, width: r.width, height: r.height };
			g2.setTransparency(0.7);
			g2.drawRectangle(r, new PdfPen({ r: 165, g: 42, b: 42 }, 1), new PdfBrush({ r: 165, g: 42, b: 42 }));
			r = { x: r.x + 20, y: r.y + 20, width: r.width, height: r.height };
			g2.setTransparency(0.5);
			g2.drawRectangle(r, p, new PdfBrush({ r: 0, g: 100, b: 0 }));
			r = { x: r.x + 20, y: r.y + 20, width: r.width, height: r.height };
			g2.setTransparency(0.25);
			g2.drawRectangle(r, new PdfPen({ r: 0, g: 0, b: 255 }, 1), new PdfBrush({ r: 128, g: 128, b: 128 }));
			r = { x: r.x + 20, y: r.y + 20, width: r.width, height: r.height };
			g2.setTransparency(0.1);
			g2.drawRectangle(r, p, new PdfBrush({ r: 0, g: 128, b: 0 }));
			// Save the final PDF and release resources
			doc.save('Shapes.pdf');
			doc.destroy();
		}
	}

	/**
	 * Generates vertex points for a regular polygon.
	 *
	 * @param cx - Center X coordinate
	 * @param cy - Center Y coordinate
	 * @param r - Radius (distance from center to each vertex)
	 * @param pointNum - Number of polygon vertices (e.g., 3 triangle, 5 pentagon)
	 * @returns Array of points that can be passed directly to drawPolygon()
	 */
	private makeRegularPolygon(
			cx: number,
			cy: number,
			r: number,
			pointNum: number
		): Array<{ x: number; y: number }> {

		// Collection to accumulate polygon vertices in order
		const pts: Array<{ x: number; y: number }> = [];

		// Convert degrees per step into radians per step
		const f = (360.0 / pointNum) * Math.PI / 180.0;

		// Compute each vertex using polar-to-Cartesian conversion
		for (let i = 0; i < pointNum; i++) {
			const theta = i * f;
			pts.push({
				x: Math.cos(theta) * r + cx,
				y: Math.sin(theta) * r + cy
			});
		}

		return pts;
	}
}