# Test files from elsewhere

`standard_libreoffice.docx` is `tests/inputs/ecma376standard_password.docx` of
[msoffcrypto-tool](https://github.com/nolze/msoffcrypto-tool), saved by LibreOffice 6. Its licence:

```
MIT License

Copyright (c) 2015 nolze

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

`standard_aes192.xlsx`, `standard_aes256.pptx` and `standard_default_password.xlsx` are `chart_column.xlsx` and
`notes.pptx` of this folder, encrypted with Apache POI 5.4.1.

`xor_abc.xls` is `test-data/spreadsheet/xor-encryption-abc.xls` of [Apache POI](https://github.com/apache/poi), under the
[Apache License 2.0](https://www.apache.org/licenses/LICENSE-2.0). `xor_default_password.xls` is that file locked with
Excel's default password instead. `xor_word97.doc` is `mau_word97.doc` of this
folder, locked with the XOR array that Apache POI makes; `rc4_default_password.xls` was written by Apache POI.
