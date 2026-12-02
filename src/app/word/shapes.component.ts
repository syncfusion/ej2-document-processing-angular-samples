import { AfterViewInit, Component, OnInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { AutoShapeType, CharacterFormat, Color, HorizontalAlignment, ParagraphAlignment, HorizontalOrigin, VerticalOrigin, WordDocument } from '@syncfusion/ej2-docx';

@Component({
    selector: 'control-content',
    templateUrl: './shapes.html',
    standalone: true,
})
export class ShapesWordComponent implements OnInit, AfterViewInit {

    ngOnInit(): void { }

    ngAfterViewInit(): void {
        let button: Button = new Button();
        button.appendTo('#wordShapeBtn');
        button.element.onclick = async (): Promise<void> => {
            let doc = WordDocument.create();

            const addProcessShape = (verticalPosition: number, text: string, fillColor: Color): void => {
                let shape = doc.lastParagraph.appendShape(AutoShapeType.RoundedRectangle, 130, 45);
                shape.horizontalAlignment = HorizontalAlignment.Center;
                shape.horizontalOrigin = HorizontalOrigin.Page;
                shape.verticalOrigin = VerticalOrigin.Page;
                shape.verticalPosition = verticalPosition;
                shape.wrapFormat.allowOverlap = true;
                shape.fillFormat.color = fillColor;
                let para = shape.textBody.appendParagraph();
                para.paragraphFormat.horizontalAlignment = ParagraphAlignment.Center;
                let format = new CharacterFormat(para);
                format.assign({ bold: true, textColor: Color.White, fontSize: 12, fontName: 'Verdana' });
                para.appendText(text).applyCharacterFormat(format);
            };

            const addArrowShape = (verticalPosition: number): void => {
                let shape = doc.lastParagraph.appendShape(AutoShapeType.DownArrow, 45, 45);
                shape.horizontalAlignment = HorizontalAlignment.Center;
                shape.horizontalOrigin = HorizontalOrigin.Page;
                shape.verticalOrigin = VerticalOrigin.Page;
                shape.verticalPosition = verticalPosition;
                shape.wrapFormat.allowOverlap = true;
            };

            addProcessShape(50, 'Requirement', Color.Blue);
            addArrowShape(95);
            addProcessShape(140, 'Design', Color.Orange);
            addArrowShape(185);
            addProcessShape(230, 'Execution', Color.Blue);
            addArrowShape(275);
            addProcessShape(320, 'Testing', Color.Violet);
            addArrowShape(365);
            addProcessShape(410, 'Release', Color.PaleVioletRed);

            doc.save('Shapes.docx');
        };
    }
}
