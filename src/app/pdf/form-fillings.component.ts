import { Component } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { TextBoxModule } from '@syncfusion/ej2-angular-inputs';
import { DropDownListModule } from '@syncfusion/ej2-angular-dropdowns';
import { DatePickerModule } from '@syncfusion/ej2-angular-calendars';
import { CheckBoxModule } from '@syncfusion/ej2-angular-buttons';
import { PdfBarcodeField, PdfBarcodeSymbology, PdfBarcodeValueFormat, PdfBrush, PdfCheckBoxField, PdfComboBoxField, PdfDocument, PdfFontFamily, PdfFontStyle, PdfForm, PdfQRErrorCorrectionLevel, PdfRadioButtonListField, PdfStandardFont, PdfTextBoxField, Rectangle } from '@syncfusion/ej2-pdf';

// Remote template PDF that contains the form fields to fill.
const templateUrl = 'https://cdn.syncfusion.com/content/pdf-resources/form-filling-document.pdf';
// State options defined by the template's combo box field.
const stateOptions: string[] = ['Alabama', 'Alaska', 'Arizona', 'Arkansas', 'California', 'Colorado', 'Connecticut', 'Delaware', 'Florida', 'Georgia', 'Hawaii', 'Idaho', 'Illinois', 'Indiana', 'Iowa', 'Kansas', 'Kentucky', 'Louisiana', 'Maine', 'Maryland', 'Massachusetts', 'Michigan', 'Minnesota', 'Mississippi', 'Missouri', 'Montana', 'Nebraska', 'Nevada', 'New Jersey', 'New Mexico', 'New York', 'North Carolina', 'North Dakota', 'Ohio', 'Oklahoma', 'Oregon', 'Pennsylvania', 'South Carolina', 'South Dakota', 'Tennessee', 'Texas', 'Utah', 'Vermont', 'Virginia', 'Washington', 'West Virginia', 'Wisconsin', 'Wyoming'];

@Component({
    selector: 'control-content',

    // Standalone component: declares Angular module dependencies here
    standalone: true,
    imports: [CommonModule, FormsModule, TextBoxModule, DropDownListModule, DatePickerModule, CheckBoxModule],

    templateUrl: './form-fillings.html'
})
export class PdfFormFillComponent {
    // -------------------- Form Model (UI-bound values) --------------------
    // These values are bound to input controls in the template.
    name = 'John Milton';
    gender: 'Male' | 'Female' | 'Other' = 'Male';
    dobRaw = '2012-12-05'; // Stored as YYYY-MM-DD for the date picker
    email = 'john.milton@example.com';
    state = 'Alabama';
    barcodeSymbology: 'PDF417' | 'QR' | 'DataMatrix' = 'QR';
    newsletter = false;

    // -------------------- UI/Action Guards --------------------
    // Prevents repeated clicks from running the same async operation in parallel.
    private viewBusy = false;
    private fillBusy = false;

    /**
     * Downloads the unfilled template PDF for viewing.
     */
    async viewPdf(): Promise<void> {
        if (this.viewBusy) return;
        this.viewBusy = true;

        const bytes = await this.fetchAsUint8Array(templateUrl);
        this.download(new Blob([bytes.buffer as ArrayBuffer], { type: 'application/pdf' }), 'FormFillings.pdf');

        this.viewBusy = false;
    }

    /**
     * Downloads the template PDF, fills its form fields and adds both barcodes.
     * mode: 'fill' keeps fields editable; 'flatten' merges them into page content.
     */
    async fillPdf(mode: 'fill' | 'flatten'): Promise<void> {
        if (this.fillBusy) return;
        this.fillBusy = true;

        const pdfBytes = await this.fetchAsUint8Array(templateUrl);
        const values = this.getFormValues();
        const applicationId = this.createApplicationId();
        const pdf = new PdfDocument(pdfBytes);
        const form = pdf.form;
        this.fillTemplateFields(form, values);
        this.addApplicationTrackingSection(pdf, form, applicationId, values.barcodeSymbology);
        // Draw the form-data barcode directly on the PDF page before flattening.
        this.addFormDataBarcode(pdf, form, values);
        if (mode === 'flatten') {
            pdf.flatten = true;
        }
        pdf.save(mode === 'flatten' ? 'FormFillFlatten.pdf' : 'FormFillings.pdf');
        pdf.destroy();

        this.fillBusy = false;
    }

    /**
     * Writes the input values into the template form fields by name.
     */
    private fillTemplateFields(form: PdfForm, values: ReturnType<PdfFormFillComponent['getFormValues']>): void {
        // Name (TextBox)
        const nameField = this.findByName(form, 'name') as PdfTextBoxField | undefined;
        if (nameField) {
            nameField.text = values.name;
            nameField.setAppearance(true);
        }

        // Gender (Radio Button List)
        const genderField = this.findByName(form, 'gender') as PdfRadioButtonListField | undefined;
        if (genderField) {
            // Map the selection to the radio index (based on PDF field item order)
            genderField.selectedIndex =
                values.gender === 'Male' ? 0 : values.gender === 'Other' ? 1 : 2;
            genderField.setAppearance(true);
        }

        // Date of Birth (TextBox)
        const dobField = this.findByName(form, 'dob') as PdfTextBoxField | undefined;
        if (dobField) {
            dobField.text = values.dob;
            dobField.setAppearance(true);
        }

        // Email (TextBox)
        const emailField = this.findByName(form, 'email') as PdfTextBoxField | undefined;
        if (emailField) {
            emailField.text = values.email;
            emailField.setAppearance(true);
        }

        // State (ComboBox)
        const stateField = this.findByName(form, 'state') as PdfComboBoxField | undefined;
        if (stateField) {
            this.selectComboBoxValue(stateField, values.state);
            stateField.setAppearance(true);
        }

        // Newsletter (CheckBox)
        const newsField = this.findByName(form, 'newsletter') as PdfCheckBoxField | undefined;
        if (newsField) {
            newsField.checked = values.newsletter;
            newsField.setAppearance(true);
        }
    }

    /**
     * Adds the application ID text field and its independent square barcode.
     */
    private addApplicationTrackingSection(pdf: PdfDocument, form: PdfForm, applicationId: string, symbologyName: string): void {
        const page = pdf.getPage(0);
        const graphics = page.graphics;
        const labelX = 425;
        const valueX = 500;
        const applicationIdY = 268;
        const barcodeY = 295;
        const labelFont = new PdfStandardFont(PdfFontFamily.helvetica, 9, PdfFontStyle.bold);
        const valueFont = new PdfStandardFont(PdfFontFamily.helvetica, 9, PdfFontStyle.bold);
        const textBrush = new PdfBrush({ r: 0, g: 0, b: 0 });
        graphics.drawString('Application ID :', labelFont, { x: labelX, y: applicationIdY, width: 80, height: 20 }, textBrush);

        // The application ID field is always flattened into page content.
        const applicationIdField = new PdfTextBoxField(page, 'ApplicationId', {
            x: valueX,
            y: applicationIdY - 4,
            width: 50,
            height: 20
        });
        applicationIdField.text = applicationId;
        applicationIdField.font = valueFont;
        applicationIdField.border.width = 0;
        applicationIdField.readOnly = true;
        applicationIdField.setAppearance(true);
        applicationIdField.flatten = true;
        form.add(applicationIdField);


        // Keep the Application ID barcode square for every selected symbology.
        const barcodeSettings = this.getBarcodeSettings(symbologyName, 440, 280);
        const barcodeField = new PdfBarcodeField(page, 'ApplicationBarcode', barcodeSettings.bounds, {
            fields: ['ApplicationId'],
            valueFormat: PdfBarcodeValueFormat.TabDelimited,
            barcodeOptions: barcodeSettings.options
        });
        barcodeField.setAppearance(true);
        form.add(barcodeField);
    }

    /**
     * Adds a second barcode containing all current form values.
     */
    private addFormDataBarcode(pdf: PdfDocument, form: PdfForm, values: ReturnType<PdfFormFillComponent['getFormValues']>): void {
        const page = pdf.getPage(0);
        const graphics = page.graphics;
        const contentFont = new PdfStandardFont(PdfFontFamily.helvetica, 10);
        const brush = new PdfBrush({ r: 0, g: 0, b: 0 });
        const barcodeX = 225;
        const barcodeY = 670;
        const barcodeSize = 70;

        // Display the explanation beside the barcode as shown in the reference layout.
        graphics.drawString('Form data is encoded in this', contentFont, { x: 48, y: 676, width: 135, height: 12 }, brush);
        graphics.drawString('barcode. Scan to access', contentFont, { x: 48, y: 688, width: 135, height: 12 }, brush);
        graphics.drawString('the details.', contentFont, { x: 48, y: 700, width: 135, height: 12 }, brush);

        // QR, PDF417 and Data Matrix barcodes encode the values from the existing form fields.
        const barcodeSettings = this.getFormDataBarcodeSettings(values.barcodeSymbology, barcodeX, barcodeY);
        const formDataBarcode = new PdfBarcodeField(page, 'FormDataBarcode', barcodeSettings.bounds, {
            fields: ['name', 'gender', 'dob', 'email', 'state', 'newsletter'],
            valueFormat: PdfBarcodeValueFormat.TabDelimited,
            barcodeOptions: barcodeSettings.options
        });
        formDataBarcode.setAppearance(true);
        formDataBarcode.flatten = true;
        form.add(formDataBarcode);
    }

    /**
     * Returns square Application ID barcode bounds and options for the selected symbology.
     */
    private getBarcodeSettings(symbologyName: string, x: number, y: number) {
        if (symbologyName === 'PDF417') {
            return {
                bounds: { x: x - 22, y: y + 10, width: 120, height: 45 },
                options: { symbology: PdfBarcodeSymbology.PDF417, xDimention: 2 },
            };
        }
        if (symbologyName === 'DataMatrix') {
            return {
                bounds: { x: x, y: y + 5, width: 80, height: 80 },
                options: { symbology: PdfBarcodeSymbology.DataMatrix, xDimention: 4 },
            };
        }
        return {
            bounds: { x: x, y: y, width: 90, height: 90 },
            options: { symbology: PdfBarcodeSymbology.QR, xDimention: 4, errorCorrectionLevel: PdfQRErrorCorrectionLevel.Medium },
        };
    }

    /**
     * Returns the bounds and options for the form-data barcode.
     */
    private getFormDataBarcodeSettings(symbologyName: string, x: number, y: number): { bounds: Rectangle, options: { symbology: PdfBarcodeSymbology, xDimention: number, errorCorrectionLevel?: PdfQRErrorCorrectionLevel, includeFieldNames?: boolean } } {
        if (symbologyName === 'PDF417') {
            return {
                bounds: { x: x, y: y, width: 150, height: 65 },
                options: {
                    symbology: PdfBarcodeSymbology.PDF417,
                    xDimention: 1,
                    includeFieldNames: true,
                },
            };
        }
        if (symbologyName === 'DataMatrix') {
            return {
                bounds: { x: x - 5, y: 670, width: 80, height: 80 },
                options: {
                    symbology: PdfBarcodeSymbology.DataMatrix,
                    xDimention: 4,
                    includeFieldNames: true,
                },
            };
        }
        return {
            bounds: { x: x - 15, y: y - 2, width: 80, height: 80 },
            options: {
                symbology: PdfBarcodeSymbology.QR,
                xDimention: 2,
                errorCorrectionLevel: PdfQRErrorCorrectionLevel.Medium,
                includeFieldNames: true,
            },
        };
    }

    /**
     * Selects the combo box item matching the given value.
     */
    private selectComboBoxValue(field: PdfComboBoxField, value: string): void {
        const index = stateOptions.indexOf(value);
        if (index >= 0 && index < field.itemsCount) {
            field.selectedIndex = index;
        }
    }

    /**
     * Reads the current values of the bound input controls.
     */
    private getFormValues() {
        // Convert YYYY-MM-DD (date picker format) to MM/DD/YYYY expected by the PDF field
        let dob = '';
        if (this.dobRaw) {
            const parts = this.dobRaw.split('-');
            dob = `${parts[1]}/${parts[2]}/${parts[0]}`;
        }
        return {
            name: this.name || '',
            gender: this.gender || 'Male',
            dob,
            email: this.email || '',
            state: this.state || '',
            newsletter: this.newsletter,
            barcodeSymbology: this.barcodeSymbology || 'QR'
        };
    }

    /**
     * Creates a random six-digit application ID.
     */
    private createApplicationId(): string {
        return Math.floor(100000 + Math.random() * 900000).toString();
    }

    /**
     * Finds a form field by its name in the PDF form collection.
     */
    private findByName(form: PdfForm, name: string) {
        for (let index = 0; index < form.count; index++) {
            const field = form.fieldAt(index);
            if (field && field.name === name) {
                return field;
            }
        }
        return undefined;
    }

    /**
     * Fetches the template PDF and returns it as raw bytes.
     */
    private async fetchAsUint8Array(url: string): Promise<Uint8Array> {
        const res = await fetch(url, { cache: 'no-cache' });
        if (!res.ok) {
            throw new Error('Failed to fetch ' + url + ': ' + res.status + ' ' + res.statusText);
        }
        return new Uint8Array(await res.arrayBuffer());
    }

    /**
     * Browser download helper: creates an object URL and clicks an anchor element.
     */
    private download(blob: Blob, fileName: string): void {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = fileName;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
    }

    // DatePicker change handler to keep `dobRaw` as a YYYY-MM-DD string
    onDobChange(args: any): void {
        const val = args && args.value;
        if (val instanceof Date) {
            const y = val.getFullYear();
            const m = String(val.getMonth() + 1).padStart(2, '0');
            const d = String(val.getDate()).padStart(2, '0');
            this.dobRaw = `${y}-${m}-${d}`;
        } else if (typeof val === 'string') {
            this.dobRaw = val;
        }
    }
}