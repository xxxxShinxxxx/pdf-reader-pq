# Third-party notices

## Runtime components

PDF Reader PQ requires Microsoft Excel for Windows, the Power Query PDF connector, and the Microsoft Mashup OLE DB provider. It also uses Windows Scripting Runtime objects through late binding. These components are supplied separately by Microsoft; this repository does not redistribute Excel, Power Query, providers, or COM DLLs. Their use remains subject to their own terms. Microsoft product names identify dependencies and do not imply endorsement.

PDF Reader PQ is licensed under the [MIT License](LICENSE). Third-party materials remain subject to their respective terms.

## Documentation output images

The five images under `docs/images` show the current module reading the synthetic public fixture `tests/fixtures/normal.pdf`. Excel exported the generated sheets to PDF; Poppler rendered those PDFs to PNG. They are exported output images. The table image displays `Tables(1)` on a separate sheet created by an example caller. These images contain no private owner PDF content.

## Sample PDF generation

The fixture-generation scripts use [ReportLab](https://www.reportlab.com/opensource/), a development dependency. The imported VBA module does not use ReportLab, and ReportLab's Python package is not bundled in this repository.

The three fictional invoice PDFs under `examples/fixtures/` contain embedded subsets of Bitstream Vera Sans Regular and Bold. They are generated from the `Vera.ttf` and `VeraBd.ttf` font files supplied with ReportLab. No standalone font files are distributed. The Japanese test PDFs reference standard or CID fonts without embedding their font programs.

The complete Vera copyright and permission notice below is reproduced from ReportLab's `fonts/bitstream-vera-license.txt`.

Sources:

- [ReportLab's Vera license file](https://hg.reportlab.com/hg-public/reportlab/file/d6c4b1b73f27/reportlab/fonts/bitstream-vera-license.txt)
- [Bitstream Vera Font License in the SPDX License List](https://spdx.org/licenses/Bitstream-Vera.html)
- [ReportLab documentation on fonts and embedding](https://docs.reportlab.com/reportlab/userguide/ch3_fonts/)

## Bitstream Vera license notice

Bitstream Vera Fonts Copyright

The fonts have a generous copyright, allowing derivative works (as
long as "Bitstream" or "Vera" are not in the names), and full
redistribution (so long as they are not *sold* by themselves). They
can be be bundled, redistributed and sold with any software.

The fonts are distributed under the following copyright:

Copyright
=========

Copyright (c) 2003 by Bitstream, Inc. All Rights Reserved. Bitstream
Vera is a trademark of Bitstream, Inc.

Permission is hereby granted, free of charge, to any person obtaining
a copy of the fonts accompanying this license ("Fonts") and associated
documentation files (the "Font Software"), to reproduce and distribute
the Font Software, including without limitation the rights to use,
copy, merge, publish, distribute, and/or sell copies of the Font
Software, and to permit persons to whom the Font Software is furnished
to do so, subject to the following conditions:

The above copyright and trademark notices and this permission notice
shall be included in all copies of one or more of the Font Software
typefaces.

The Font Software may be modified, altered, or added to, and in
particular the designs of glyphs or characters in the Fonts may be
modified and additional glyphs or characters may be added to the
Fonts, only if the fonts are renamed to names not containing either
the words "Bitstream" or the word "Vera".

This License becomes null and void to the extent applicable to Fonts
or Font Software that has been modified and is distributed under the
"Bitstream Vera" names.

The Font Software may be sold as part of a larger software package but
no copy of one or more of the Font Software typefaces may be sold by
itself.

THE FONT SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND,
EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO ANY WARRANTIES OF
MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT
OF COPYRIGHT, PATENT, TRADEMARK, OR OTHER RIGHT. IN NO EVENT SHALL
BITSTREAM OR THE GNOME FOUNDATION BE LIABLE FOR ANY CLAIM, DAMAGES OR
OTHER LIABILITY, INCLUDING ANY GENERAL, SPECIAL, INDIRECT, INCIDENTAL,
OR CONSEQUENTIAL DAMAGES, WHETHER IN AN ACTION OF CONTRACT, TORT OR
OTHERWISE, ARISING FROM, OUT OF THE USE OR INABILITY TO USE THE FONT
SOFTWARE OR FROM OTHER DEALINGS IN THE FONT SOFTWARE.

Except as contained in this notice, the names of Gnome, the Gnome
Foundation, and Bitstream Inc., shall not be used in advertising or
otherwise to promote the sale, use or other dealings in this Font
Software without prior written authorization from the Gnome Foundation
or Bitstream Inc., respectively. For further information, contact:
fonts at gnome dot org.
