import { AfterViewInit, Component, OnInit } from '@angular/core';
import { Button } from '@syncfusion/ej2-buttons';
import { HorizontalAlignment, HorizontalOrigin, TextWrappingStyle, VerticalAlignment, VerticalOrigin, WordDocument } from '@syncfusion/ej2-docx';

const imageUrl: string = 'https://document.syncfusion.com/content/word-resources/Image.png';

function fetchImageBytes(url: string): Promise<Uint8Array> {
    return fetch(url, { cache: 'no-cache' })
        .then((res: Response) => {
            if (!res.ok) {
                throw new Error('Failed to fetch ' + url + ': ' + res.status + ' ' + res.statusText);
            }
            return res.arrayBuffer();
        })
        .then((buf: ArrayBuffer) => new Uint8Array(buf));
}

@Component({
    selector: 'control-content',
    templateUrl: './image-insertion.html',
    standalone: true,
})
export class ImageInsertionWordComponent implements OnInit, AfterViewInit {

    ngOnInit(): void { }

    ngAfterViewInit(): void {
        let button: Button = new Button();
        button.appendTo('#wordImageInsertionBtn');
        button.element.onclick = (): void => {
            fetchImageBytes(imageUrl).then((imageBytes: Uint8Array) => {
                let doc = WordDocument.create();
                let section = doc.sections[0];
                let paragraph = section.paragraphs[0];
                paragraph.appendText('This paragraph has picture. ');

                let picture = paragraph.appendImage(imageBytes);
                picture.textWrappingStyle = TextWrappingStyle.Square;
                picture.horizontalOrigin = HorizontalOrigin.Page;
                picture.verticalOrigin = VerticalOrigin.Paragraph;
                picture.width = 150;
                picture.height = 100;
                picture.horizontalPosition = 200;
                picture.verticalPosition = 150;
                picture.lockAspectRatio = true;
                picture.name = 'PictureName';
                picture.horizontalAlignment = HorizontalAlignment.Center;
                picture.verticalAlignment = VerticalAlignment.Bottom;
                picture.rotation = 45;
                
                doc.save('ImageInsertion.docx');
            }).catch((err: Error) => {
                console.error('Generate DOCX failed:', err);
            });
        };
    }
}
