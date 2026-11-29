import { AfterViewInit, Component, ElementRef, OnDestroy, ViewChild } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { Button } from '@syncfusion/ej2-buttons';
import { DropDownList } from '@syncfusion/ej2-dropdowns';
import { PdfColumnInformation, PdfDocument, PdfFontFamily, PdfGrid, PdfGridBuiltinStyle, PdfLayoutFormat, PdfPage, PdfStandardFont } from '@syncfusion/ej2-pdf';

// Shape of a single order record from the Orders.json data source
interface OrderData {
    OrderID: number;
    CustomerID: string;
    ShipName: string;
    ShipAddress: string;
    ShipCity: string;
    ShipPostalCode: string | null;
    ShipCountry: string;
}
// Component that creates a PdfGrid from JSON data and exports it as a PDF
@Component({
    selector: 'control-content',
    templateUrl: './grid-drawing.html',
    standalone: true,
    imports: [FormsModule, CommonModule]
})
export class GridDrawingComponent implements AfterViewInit, OnDestroy {
    // Element where the style DropDownList is mounted
    @ViewChild('styleElement', { static: false })
    private styleElement!: ElementRef<HTMLInputElement>;
    // Element where the Generate PDF button is mounted
    @ViewChild('generateElement', { static: false })
    private generateElement!: ElementRef<HTMLButtonElement>;
    // Dropdown for selecting the built-in grid style
    private styleDropDown: DropDownList | null = null;
    // Button that triggers PDF generation
    private generateButton: Button | null = null;
    // Cached click handler so it can be removed in ngOnDestroy
    private generateHandler: (() => void) | null = null;
    // Dropdown data source built from the PdfGridBuiltinStyle enum
    private readonly styleData: { [key: string]: Object }[] =
        Object.keys(PdfGridBuiltinStyle)
            .filter((key: string): boolean => isNaN(Number(key)))
            .map((key: string): { [key: string]: Object } => {
                const enumValue: PdfGridBuiltinStyle = PdfGridBuiltinStyle[
                    key as keyof typeof PdfGridBuiltinStyle
                ] as PdfGridBuiltinStyle;
                return {
                    // Display text with a capitalized first letter
                    text: key.charAt(0).toUpperCase() + key.slice(1),
                    // Corresponding enum value for the dropdown
                    value: enumValue as unknown as Object
                };
            });
    // Initialize the DropDownList and the Generate button
    public ngAfterViewInit(): void {
        this.styleDropDown = new DropDownList({
            dataSource: this.styleData,
            fields: {
                text: 'text',
                value: 'value'
            },
            value: PdfGridBuiltinStyle.gridTable4,
            width: '260px',
            popupHeight: '300px',
            placeholder: 'Choose style'
        });
        this.styleDropDown.appendTo(this.styleElement.nativeElement);
        // Wire the Generate button to the async PDF creation flow
        this.generateButton = new Button();
        this.generateButton.appendTo(this.generateElement.nativeElement);
        this.generateHandler = (): void => {
            void this.generatePdf();
        };
        this.generateButton.element.addEventListener(
            'click',
            this.generateHandler
        );
    }
    // Fetch order data, build the styled grid, and export it as a PDF
    private async generatePdf(): Promise<void> {
        if (!this.generateButton || !this.styleDropDown) {
            return;
        }
        // Disable the button to prevent concurrent generation
        this.generateButton.disabled = true;
        try {
            // Load the remote order records used as the grid data source
            const dataSource: OrderData[] = await this.loadOrderData(
                'https://document.syncfusion.com/content/pdf-resources/Orders.json'
            );
            // Define grid columns (field order = column order)
            const columns: PdfColumnInformation[] = [
                { field: 'OrderID', headerText: 'Order ID' },
                { field: 'CustomerID', headerText: 'Customer ID' },
                { field: 'ShipName', headerText: 'Ship Name' },
                { field: 'ShipAddress', headerText: 'Ship Address' },
                { field: 'ShipCity', headerText: 'Ship City' },
                { field: 'ShipPostalCode', headerText: 'Postal Code' },
                { field: 'ShipCountry', headerText: 'Ship Country' }
            ];
            // Use the dropdown selection, falling back to gridTable4
            const selectedStyle: PdfGridBuiltinStyle =
                this.styleDropDown.value === null ||
                this.styleDropDown.value === undefined
                    ? PdfGridBuiltinStyle.gridTable4
                    : Number(this.styleDropDown.value) as PdfGridBuiltinStyle;
            // Create the grid with the selected style, padding, and font
            const grid: PdfGrid = new PdfGrid(
                dataSource,
                columns,
                {
                    builtInStyle: selectedStyle,
                    style: {
                        padding: {
                            left: 2,
                            right: 2
                        },
                        textProperties: {
                            font: new PdfStandardFont(
                                PdfFontFamily.helvetica,
                                7
                            )
                        }
                    }
                }
            );
            const document: PdfDocument = new PdfDocument();
            const page: PdfPage = document.addPage();
            // Draw the grid to fill the page, paginating onto new pages as needed
            grid.draw(
                page,
                {
                    x: 0,
                    y: 0,
                    width: page.graphics.clientSize.width,
                    height: page.graphics.clientSize.height
                },
                new PdfLayoutFormat()
            );
            // Save the file and release document resources
            document.save('GridDrawing.pdf');
            document.destroy();
        } catch (error) {
            // Report any fetch or generation failure to the user
            console.error('Unable to generate GridDrawing.pdf.', error);
            alert('Unable to load Orders.json or generate the PDF document.');
        } finally {
            // Always re-enable the button, even if generation failed
            if (this.generateButton) {
                this.generateButton.disabled = false;
            }
        }
    }
    // Fetch Orders.json and validate that it contains order records
    private async loadOrderData(jsonPath: string): Promise<OrderData[]> {
        const response: Response = await fetch(jsonPath, {
            cache: 'no-cache'
        });
        if (!response.ok) {
            throw new Error(
                'Failed to load ' + jsonPath + ': ' +
                response.status + ' ' + response.statusText
            );
        }
        // Ensure the payload is a non-empty array before returning it
        const orders: OrderData[] = await response.json() as OrderData[];
        if (!Array.isArray(orders) || orders.length === 0) {
            throw new Error('No order records were found in Orders.json.');
        }
        return orders;
    }
    // Clean up widgets and listeners to prevent memory leaks
    public ngOnDestroy(): void {
        if (this.generateButton && this.generateHandler) {
            this.generateButton.element.removeEventListener(
                'click',
                this.generateHandler
            );
        }
        if (this.styleDropDown) {
            this.styleDropDown.destroy();
            this.styleDropDown = null;
        }
        if (this.generateButton) {
            this.generateButton.destroy();
            this.generateButton = null;
        }
        this.generateHandler = null;
    }
}