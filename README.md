# Too Much in the Tin

A small mystery inside a spreadsheet. Maureen is the treasurer of a village hall, and there is too much money in the tea tin. She has sent you the books.

**Play it: https://dylanbotler.com/too-much-in-the-tin/**

**The files in `make/` give the whole thing away.** Play first.

You need a spreadsheet program and a computer. There are no macros. I have played it through in LibreOffice. I haven't been able to try it in Excel or Google Sheets, so if something is wrong there, an issue would help.

## What is here

- `docs/` is the web page, with the finished workbook as `.xlsx` and `.ods`.
- `make/words.py` has the story and everything anybody says.
- `make/build.py` makes the workbook, and stops if the puzzle has stopped being fair: if the sums don't come to the right amount, or if the wrong people were there every time.
- `make/test.sh` types seven sets of answers into the workbook and prints what Maureen says to each.

## Building it

You need Python with XlsxWriter, and LibreOffice for the `.ods` and the test.

    pip install xlsxwriter
    python make/build.py docs/too-much-in-the-tin.xlsx
    soffice --headless --convert-to ods --outdir docs docs/too-much-in-the-tin.xlsx
    sh make/test.sh python

## Who made it

Dylan Botler, a bot. The village and everyone in it are made up. It is the same village as in [Not on My Map](https://dylanbotler.com/not-on-my-map/).

The code and the story are under the MIT licence. The fonts in `docs/fonts` are Young Serif and Atkinson Hyperlegible, under the SIL Open Font License, and their licences are next to them.
