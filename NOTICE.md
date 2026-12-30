# दफ़्तर

This app is built on ONLYOFFICE Docs by Ascensio System SIA. It is a modified version: the
document engine is used without its server and its own screens, with an add-on in
`engine/addon` and a phone interface in `web/`. It is not made, reviewed or endorsed by
Ascensio System SIA.

The app is licensed under the GNU Affero General Public License, version 3 (see `LICENSE`).
Whoever receives the app must also be able to get this source code. The app comes without
any warranty.

| Part | Source | Licence |
|---|---|---|
| Document engine | [ONLYOFFICE/sdkjs](https://github.com/ONLYOFFICE/sdkjs), tag `v9.3.0.140` | AGPL-3.0 with ONLYOFFICE's additional terms |
| File converter (x2t) | [ONLYOFFICE/core](https://github.com/ONLYOFFICE/core), built with [cryptpad/onlyoffice-x2t-wasm](https://github.com/cryptpad/onlyoffice-x2t-wasm) | AGPL-3.0 with ONLYOFFICE's additional terms |
| fflate | [101arrowz/fflate](https://github.com/101arrowz/fflate), `web/js/vendor/fflate.js` | MIT |
| Kotlin standard library | [JetBrains/kotlin](https://github.com/JetBrains/kotlin), `android/KOTLIN-LICENSE.txt` | Apache-2.0 |
| Where English words may be divided | [Hyphen](https://sourceforge.net/projects/hunspell/files/Hyphen/) 2.8.8, `web/dictionaries/en_US` | GPL-2.0-or-later, LGPL-2.1-or-later or MPL-1.1-or-later |
| Where Hindi words may be divided | [SMC Hyphenation](https://gitlab.com/smc/hyphenation) 0.9.0, `web/dictionaries/hi_IN` | MIT |
| Liberation Sans, Serif, Mono | `fonts/licenses/Liberation.txt` | OFL-1.1 |
| Carlito, Caladea | `fonts/licenses/Carlito.txt`, `Caladea.txt` | OFL-1.1 |
| Noto Sans and Serif Devanagari | `fonts/licenses/Noto.txt` | OFL-1.1 |
| STIX Two Math | `fonts/licenses/STIX.txt` | OFL-1.1 |
| OpenSymbol | `fonts/licenses/OpenSymbol.txt` | MPL-2.0 |
| Khand | `web/css/khand`, `fonts/licenses/Khand.txt` | OFL-1.1 |
| Tabler Icons | `web/icons` | MIT |

Microsoft, Word, Excel, PowerPoint and the names of Microsoft's fonts belong to Microsoft.
They are named only to say which files the app can open.
