# Text encoding

OTSoft saves downloaded files in the same encoding as the input file you loaded.

## Input files

OTSoft reads input files in either of two encodings:

- **UTF-8**, with or without a byte-order mark (BOM). Most modern editors save this by default.
- **Windows-1252**, the encoding the original Windows version of OTSoft used. Files saved as "Text (Tab delimited)" from older Excel on Windows are usually in this encoding.

OTSoft detects the encoding automatically. A file that is valid UTF-8 is read as UTF-8; anything else is read as Windows-1252. Files with only plain ASCII characters are the same in both.

## Downloaded files

| Input file | Downloads |
|------------|-----------|
| Windows-1252 | Windows-1252, as the original OTSoft wrote them |
| UTF-8 | UTF-8. A BOM is added if the file has any non-ASCII characters (e.g. IPA symbols); plain ASCII files have no BOM |

HTML downloads declare the same encoding, so browsers display them correctly.

The BOM is there so that Excel recognizes the file as UTF-8. Without it, Excel often shows characters like `É™` in place of `ə`.

## Reading downloads in R

Tell R the encoding when reading a file:

```r
# UTF-8 files (the BOM is removed so it doesn't end up in the first column name)
read.delim(file, fileEncoding = "UTF-8-BOM")

# Windows-1252 files
read.delim(file, fileEncoding = "windows-1252")
```

`"UTF-8-BOM"` also works for UTF-8 files that have no BOM.
