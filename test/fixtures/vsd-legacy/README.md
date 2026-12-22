# Binary Visio version 5 and 6 samples

Unchanged files from two openly licensed test suites. They are used by tests only and are not
part of the npm package.

| File | Source | Licence |
| --- | --- | --- |
| `Visio5PlanWithDimensions.vsd`, `.wmf` | [libvisio](https://github.com/LibreOffice/libvisio/tree/master/src/test/data) | MPL-2.0 |
| `Visio6PlanWithDimensions.vsd`, `.wmf` | [libvisio](https://github.com/LibreOffice/libvisio/tree/master/src/test/data) | MPL-2.0 |
| `v5_Connection_Types.vsd` | [Apache POI](https://github.com/apache/poi/tree/trunk/test-data/diagram) | Apache-2.0 |
| `v6-non-utf16le.vsd` | [Apache POI](https://github.com/apache/poi/tree/trunk/test-data/diagram) | Apache-2.0 |

The metafiles are renderings of the drawings beside them, recorded by a Windows program through
GDI. That was presumably Visio, but the files do not name it. They are evidence of what the drawings
hold that does not depend on this package. `vsd-legacy.test.ts` compares outlines, fonts
and colours with them.

SHA-256:

```text
7ca19851d2aab6b30b1e6a11f1d95f4e05c00d1557e4594d63a9a9cf22126b02  Visio5PlanWithDimensions.vsd
e2369c41a0d7b25c4e3f7167033684fc436b3662ba78d08c1e3f8fe97a23f640  Visio6PlanWithDimensions.vsd
c289c529db8d49781012a0ea49447ab1b4962d3cbf0cb72ddcd35eef20456d2c  v5_Connection_Types.vsd
69182932c96c2cd4e93f539d04f79a992b252e7dda008e742d8ac4a0582c38f1  v6-non-utf16le.vsd
b8d61c040ee3450be1fb3017e14545b02efd4839aac5fa4277a54838e279c1c4  Visio5PlanWithDimensions.wmf
15ff0db0ecc211a1f526ca7544d38b09294f3c0cf8dac781ae2b18a7a52b2d96  Visio6PlanWithDimensions.wmf
```
