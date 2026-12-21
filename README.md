# pub-to-word: convert Microsoft Publisher .pub files to editable Word (.docx)

Since October 2026, Microsoft 365 no longer opens `.pub` files, and almost nothing else does either.
LibreOffice can read them (through libmspub), but its reading of a newsletter is hard to use: every box of a
**linked text story gets the whole story**, so each article shows up two or three times, piled on top of each other.

This repo fixes that. It converts a `.pub` into a `.docx` where every text box is real, editable text at its
original position on the page, the linked boxes are **Word linked text boxes** again (the story flows from one
to the next), and pictures and coloured shapes are kept.

![Before: LibreOffice's reading with duplicated, overlapping stories. After: the rebuilt .docx](docs/SampleNewsletter-before-after.png)

Left: the `.pub` opened by LibreOffice. Right: the rebuilt `.docx` opened in a word processor. The headings
still overlap a bit because this machine didn't have the newsletter's fonts (see "Fonts" below).

## Use it (Docker)

```sh
git clone https://github.com/mlaass/pub-to-word && cd pub-to-word
docker build -t pub-to-word .
cd /folder/with/your/pub/files
docker run --rm -v "$PWD":/work pub-to-word            # every .pub in the folder
docker run --rm -v "$PWD":/work pub-to-word flyer.pub  # or name the files
```

You get `out/NAME.docx` (the rebuild) and `out/NAME.pdf` (LibreOffice's own reading, to compare against).
Nothing leaves your machine.

## Use it without Docker

You need LibreOffice and Python 3 with `python-docx` and `lxml`:

```sh
pip install python-docx==1.1.2 lxml
soffice --headless --convert-to odg flyer.pub
python3 odg2docx.py flyer.odg flyer.docx
```

## What it does

1. LibreOffice turns the `.pub` into an OpenDocument drawing (`.odg`): one page per Publisher page, every frame kept.
2. `odg2docx.py` reads that drawing and writes each frame as a Word shape anchored to the page at the same
   position and size: text boxes, images (JPEG, PNG, GIF, BMP, and WMF/EMF kept as native vector parts) and filled shapes.
3. It finds Publisher's linked stories: boxes on the same page that carry the identical text and whose frame
   is taller than its visible area (the text overflowed). It keeps the story once and links the boxes in Word.

The script prints what it found, for example:

```
Pages: 4; text boxes: 63; chains: 12; images: 10; shapes: 15; skipped: 0
```

## Just need the text and photos? (browser, no install)

`browser/pubextract.js` is a small dependency-free reader that runs in any browser or in Node. It opens the
`.pub` (an OLE compound file), reads the text stream (`Quill/QuillSub/CONTENTS`, chunk `TEXT`, UTF-16) and the
picture store (`Escher/EscherDelayStm`: JPEG, PNG and GIF pictures; clip-art metafiles are counted, not decoded).
It doesn't rebuild the layout. Try it without installing anything:
[free .pub text and picture extractor](https://pubtoword.netlify.app/pub-file-text-extractor.html?utm_source=github-own&utm_medium=content&utm_campaign=006-publisher-rescue)
(the file stays in your browser).

```js
const { extract } = require("./browser/pubextract.js");
const buf = require("fs").readFileSync("SampleNewsletter.pub");
const r = extract(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.length));
console.log(r.text);                         // all text, stories first
console.log(r.pictures.map(p => p.ext));     // [ 'jpg' ]; p.data is a Uint8Array
```

## Known limits

- **Text doesn't wrap around pictures.** libmspub drops Publisher's wrap outlines, so move or resize the box by hand.
- **Stories that continue on another page** become separate boxes ("continued on page 3" links are not rebuilt).
- **Shapes are rectangles.** Polygons become their bounding box; gradients and rotated objects are simplified.
- **One page size per document.** The first page's size and orientation are used for all pages.
- **Tested on Publisher 2003-era files.** libmspub reads Publisher 98–2013; newer files should work but are less tested.

## Fonts

Publisher templates use fonts like Franklin Gothic and Rockwell Condensed. The `.docx` keeps the original font
names, so it looks right on a PC that has them (any PC that had Office). Inside Docker, `fonts-subst.conf` maps
them to free look-alikes only for the PDF preview.

## If you'd rather not run this yourself

[PubToWord](https://pubtoword.netlify.app/?utm_source=github-own&utm_medium=content&utm_campaign=006-publisher-rescue)
runs this conversion and then fixes the leftovers by hand (wrapping, page-spanning stories, fonts):
$25 per publication, Word + PDF back. It's run by the same people who wrote this script.

There is also a free step-by-step guide for opening `.pub` files after Publisher:
[Open .pub files after Publisher](https://pubtoword.netlify.app/open-pub-files-after-publisher.html?utm_source=github-own&utm_medium=content&utm_campaign=006-publisher-rescue).

## Credits

- The sample screenshots are made from `SampleNewsletter.pub` and `SampleBrochure.pub` in Apache POI's test data
  (https://github.com/apache/poi/tree/trunk/test-data/publisher, Apache License 2.0).
- `.pub` reading is done by LibreOffice's libmspub (MPL 2.0).

Not affiliated with Microsoft. MIT licence, Top Focus LLC.
