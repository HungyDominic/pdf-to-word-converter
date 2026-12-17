# Auto-tag test

Runs DocuA11y's auto tag on a PDF in headless Chrome and scores the result against the PDF's own text (poppler's `pdftotext`). Use it before and after a change to the tagging code. Keep test PDFs out of the repo; pass their paths.

Setup, once: `npm i puppeteer-core` in this folder, Google Chrome at `/usr/bin/google-chrome` (or edit `executablePath`), and `pdftotext`.

    node tag.js ../../web my.pdf out.txt            # blocks found, one JSON line each (add 3,4 to tag only pages 3 and 4)
    python3 score.py my.pdf out.txt -c -v            # the score; -c lists clutter, fragments and split paragraphs, -v blocks out of order
    node export.js ../../web my.pdf my.docx          # the Word export, plus my.docx.txt with each block's text

The score has these parts:
- **order-score:** the share of word pairs in the blocks that also come one after the other in the PDF. Lines joined across two columns lower it.
- **clutter:** blocks repeated on 3 or more pages that were not skipped.
- **fragments:** paragraphs under 25 characters.
- **split-paragraphs:** a paragraph that ends mid-sentence followed by one starting with a small letter, not joined.
- **order-backwards:** blocks whose opening words come earlier in the PDF than the block before them.
