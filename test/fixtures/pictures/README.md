# Picture fixtures

`pictures.json` holds 62 small synthetic GIF and TIFF pictures, with the pixels
that Pillow and libtiff decode from them. For the 27 whose name has `kind`,
which Pillow mostly does not read, the script works the pixels out itself.
`scripts/make-picture-fixtures.py` draws and writes them; no outside artwork is
used. License: Apache-2.0, as the
rest of the repository.
