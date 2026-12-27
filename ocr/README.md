# Files for "Photo to text"

The app downloads these the first time someone reads text from a picture (`src/core/ocr.js`), so they are not part of
the app or of an in-app update. `ocr.js` holds the size and SHA-256 of each file: change both when a file changes.

| File | From | Licence |
| --- | --- | --- |
| `core.gz` | `tesseract.js-core@7.0.0`, `tesseract-core-simd-lstm.wasm.js`, gzipped | Apache-2.0 |
| `mar.gz`, `hin.gz`, `eng.gz` | `@tesseract.js-data/{mar,hin,eng}`, `4.0.0_best_int/*.traineddata.gz` | data Apache-2.0, packaging MIT |

`core.gz` must have the same version as `tesseract.js` in `package.json`.
