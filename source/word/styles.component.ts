import { AfterViewInit, Component, OnInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { BorderStyle, Color, ListPatternType, ListType, WordDocument } from '@syncfusion/ej2-docx';

@Component({
    selector: 'control-content',
    templateUrl: './styles.html',
    standalone: true,
})
export class StylesWordComponent implements OnInit, AfterViewInit {

    ngOnInit(): void { }

    ngAfterViewInit(): void {
        let button: Button = new Button();
        button.appendTo('#wordStylesBtn');
        button.element.onclick = (): void => {
            let doc = WordDocument.create();
            let builtInStyle = document.getElementById('wordStylesRadio1') as HTMLInputElement;
            let section = doc.sections[0];
            if (builtInStyle && builtInStyle.checked) {
                for (let i: number = 1; i <= 6; i++) {
                    let para = section.paragraphs[section.paragraphs.count - 1];
                    para.applyStyle('Heading' + i);
                    para.appendText('Hello World. This para is written with style ' + para.styleId);
                    para = section.body.appendParagraph();
                }

                let browsers: string[] = ['Google Chrome', 'Mozilla Firefox', 'Internet Explorer', 'Microsoft Edge'];
                for (let i: number = 0; i < browsers.length; i++) {
                    let listParagraph = section.body.appendParagraph();
                    listParagraph.listFormat.applyDefBulletStyle();
                    listParagraph.appendText(browsers[i]);
                }
            } else {
                let style = doc.styles.addParagraphStyle('User_defined_style');
                style.paragraphFormat.backColor = Color.LightGray;
                style.paragraphFormat.afterSpacing = 18;
                style.paragraphFormat.beforeSpacing = 18;
                style.paragraphFormat.borders.borderType = BorderStyle.DotDash;
                style.paragraphFormat.borders.lineWidth = 0.5;
                style.paragraphFormat.lineSpacing = 15;
                style.characterFormat.fontName = 'Calibri';
                style.characterFormat.italic = true;

                let paragraph = section.paragraphs[0];
                paragraph.appendText('A new paragraph style is created and is applied to this paragraph.');
                paragraph.applyStyle('User_defined_style');

                let listStyle = doc.addListStyle(ListType.Numbered, 'User_defined_list');
                let level = listStyle.levels.getItem(0);
                level.patternType = ListPatternType.Arabic;
                level.startAt = 1;
                level.numberPrefix = '(';
                level.numberSuffix = ')';

                let listParagraph = section.body.appendParagraph();
                listParagraph.appendText('A custom list style is created and is applied to this paragraph.');
                listParagraph.listFormat.applyStyle('User_defined_list');
            }

            doc.save('Styles.docx');
        };
    }
}
