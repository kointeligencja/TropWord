# THIRD-PARTY-NOTICES

Zależności runtime dodane w rundzie R0 (podmiana silnika .docx na folio). Pełne teksty licencji znajdują się w paczkach w `node_modules/` (pliki `LICENSE`, `NOTICE.md`, `licenses/*.txt`) i są dołączane do każdej dystrybucji aplikacji. Wersje przypięte dokładnie w `package.json` (`dependencies`, `overrides`) i `package-lock.json`.

## Pakiety @stll (Apache-2.0)

| Pakiet | Wersja | Licencja |
| --- | --- | --- |
| @stll/folio-core | 0.100.0 | Apache-2.0 |
| @stll/folio-react | 0.50.0 | Apache-2.0 |
| @stll/docx-core | 0.59.1 | Apache-2.0 |
| @stll/template-conditions | 0.7.0 | Apache-2.0 |
| @stll/conditions | 0.4.1 | Apache-2.0 |
| @stll/utf8-boundaries | 0.2.0 | Apache-2.0 |
| @stll/folio-fonts | 0.3.1 | kod Apache-2.0; czcionki OFL-1.1 i Apache-2.0 (niżej) |

Tekst licencji Apache-2.0: `node_modules/@stll/folio-core/LICENSE` oraz w Dodatku A poniżej (kopia słowo w słowo). Pliki `LICENSE` pakietów `folio-core`, `folio-react`, `docx-core`, `utf8-boundaries` i `folio-fonts` są identyczne (to standardowy tekst Apache-2.0 bez wpisanej linii praw autorskich). Paczki `@stll/conditions` i `@stll/template-conditions` nie zawierają pliku `LICENSE` ani `NOTICE`; ich licencja `Apache-2.0` wynika wyłącznie z pola `license` w `package.json` (nie ustalono lokalnie linii praw autorskich tych dwóch paczek).

## Notatka o pochodzeniu kodu (NOTICE paczek folio-core, folio-react, docx-core, utf8-boundaries)

Ta sama treść `NOTICE.md` jest w czterech paczkach: `@stll/folio-core`, `@stll/folio-react`, `@stll/docx-core` i `@stll/utf8-boundaries` (pliki sprawdzone porównaniem; `utf8-boundaries@0.2.0` ma identyczny `NOTICE.md`).

This package contains code originally from [Eigenpal docx-editor](https://github.com/eigenpal/docx-editor).
The upstream Eigenpal code was originally licensed under the MIT License;
the original license text is reproduced below.

### Original MIT License

MIT License

Copyright (c) 2025 Eigenpal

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

## Czcionki (@stll/folio-fonts, SIL Open Font License 1.1 i Apache-2.0)

Paczka redystrybuuje 12 rodzin czcionek bez zmian (10 rodzin tekstowych oraz 2 rodziny zastępcze dla brakujących symboli i znaków matematycznych): 11 rodzin na licencji **SIL OFL-1.1** oraz `Caladea` na licencji **Apache-2.0**. Pełny tekst licencji każdej rodziny: `node_modules/@stll/folio-fonts/licenses/<katalog>.txt` (oraz kopia `fonts/<katalog>/LICENSE`); noty autorskie: `node_modules/@stll/folio-fonts/THIRD_PARTY_NOTICES.md`.

| Family | Directory | Source | Licence | Stands in for |
| --- | --- | --- | --- | --- |
| Amiri | `fonts/amiri` | https://github.com/aliftype/amiri | OFL-1.1 | Arabic script in every family without an Arabic face of its own |
| Arimo | `fonts/arimo` | https://github.com/googlefonts/arimo | OFL-1.1 | Arial, and the generic sans-serif |
| Caladea | `fonts/caladea` | https://commondatastorage.googleapis.com/chromeos-localmirror/distfiles/crosextrafonts-20130214.tar.gz | Apache-2.0 | Cambria |
| Carlito | `fonts/carlito` | https://github.com/googlefonts/carlito | OFL-1.1 | Calibri |
| Cousine | `fonts/cousine` | https://github.com/googlefonts/cousine | OFL-1.1 | Courier New, and the generic monospace |
| Lato | `fonts/lato` | https://www.latofonts.com | OFL-1.1 | Aptos and Aptos Display |
| Montserrat | `fonts/montserrat` | https://github.com/JulietaUla/Montserrat | OFL-1.1 | Montserrat and Verdana |
| Noto Sans Arabic | `fonts/noto-sans-arabic` | https://github.com/notofonts/arabic | OFL-1.1 | Dubai |
| Source Sans 3 | `fonts/source-sans-3` | https://github.com/adobe-fonts/source-sans | OFL-1.1 | Segoe UI |
| Tinos | `fonts/tinos` | https://github.com/googlefonts/tinos | OFL-1.1 | Times New Roman, and the generic serif |
| Noto Sans Symbols 2 | `fonts/noto-sans-symbols-2` | https://github.com/notofonts/symbols | OFL-1.1 | no authored family; every family falls back to it for the symbols its own subsets lack |
| Noto Sans Math | `fonts/noto-sans-math` | https://github.com/notofonts/math | OFL-1.1 | no authored family; every family falls back to it for the symbols its own subsets lack |

### Noty praw autorskich 12 rodzin (z `node_modules/@stll/folio-fonts/THIRD_PARTY_NOTICES.md`, sekcja Attribution; jedna nota na rodzinę)

Każda rodzina ma też zapis w `licenses/<katalog>.txt`; dla rodzin z wieloma plikami `.ttf` ta sama nota jest powtórzona w paczce przy każdym pliku (poniżej podano notę raz, a w przypadku Lato wszystkie warianty mają identyczną treść). Pełny tekst Apache-2.0 (`Caladea`) jest w Dodatku A, a pełny tekst OFL-1.1 (pozostałe 11 rodzin) w Dodatku B.

- **Amiri** (z `@fontsource/amiri` 5.3.1): Copyright 2010-2022 The Amiri Project Authors (https://github.com/aliftype/amiri)
- **Arimo** (z `@fontsource/arimo` 5.3.1): Copyright 2020 The Arimo Project Authors (https://github.com/googlefonts/arimo)
- **Caladea** (z `crosextrafonts-20130214` 1.002, Apache-2.0): Copyright (c) 2012 Huerta Tipografia. Caladea 1.002 (crosextrafonts-20130214), Apache-2.0.
- **Carlito** (z `@fontsource/carlito` 5.3.1): Copyright 2013 The Carlito Project Authors (https://github.com/googlefonts/carlito)
- **Cousine** (z `@fontsource/cousine` 5.3.1): Copyright 2026 The Cousine Project Authors (https://github.com/googlefonts/cousine)
- **Lato** (z `@fontsource/lato` 5.3.1): Copyright (c) 2010-2011 by tyPoland Lukasz Dziedzic (team@latofonts.com) with Reserved Font Name "Lato". Licensed under the SIL Open Font License, Version 1.1.
- **Montserrat** (z `@fontsource/montserrat` 5.3.1): Copyright 2011 The Montserrat Project Authors (https://github.com/JulietaUla/Montserrat)
- **Noto Sans Arabic** (z `@fontsource/noto-sans-arabic` 5.3.1): Copyright 2022 The Noto Project Authors (https://github.com/notofonts/arabic)
- **Source Sans 3** (z `@fontsource/source-sans-3` 5.3.2): Google Inc.
- **Tinos** (z `@fontsource/tinos` 5.3.1): Copyright 2026 The Tinos Project Authors (https://github.com/googlefonts/tinos)
- **Noto Sans Symbols 2** (z `@fontsource/noto-sans-symbols-2` 5.3.1): Copyright 2022 The Noto Project Authors (https://github.com/notofonts/symbols)
- **Noto Sans Math** (z `@fontsource/noto-sans-math` 5.3.1): Copyright 2022 Google LLC. All Rights Reserved.

Uwaga: nota Source Sans 3 w paczce brzmi tylko „Google Inc.”; pełnej linii praw autorskich Adobe nie ma w plikach dostępnych lokalnie, więc jej tu nie dopisano.

## Docxodus (MIT)

Dodany w rundzie R6a jako lokalny silnik porównywania wersji `.docx` (WebAssembly, wyłącznie za strażnikiem otwartych zmian LexDocx; importowany leniwie z `docxodus/core`).

| Pakiet | Wersja | Licencja |
| --- | --- | --- |
| docxodus | 17.1.0 | MIT |

Tekst licencji: `node_modules/docxodus/LICENSE`.

```text
The MIT License (MIT)

Copyright (c) Microsoft Corporation
Copyright (c) 2025-2026 John Scrudato IV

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

## Czcionki własne aplikacji (SIL OFL-1.1)

Poza czcionkami z `@stll/folio-fonts` (dokumenty w oknie edytora) interfejs LexDocx używa trzech rodzin OFL-1.1, redystrybuowanych w `dist/` bez zmian (pliki `.woff2`). Pełny tekst OFL-1.1: Dodatek B.

| Rodzina | Skąd | Wersja | Licencja | Nota praw autorskich (z pliku licencji) |
| --- | --- | --- | --- | --- |
| Source Serif 4 | pakiet `@fontsource/source-serif-4` (zależność bezpośrednia, importowana w `src/index.css`) | 5.3.1 | OFL-1.1 | Google Inc. (`node_modules/@fontsource/source-serif-4/LICENSE`) |
| Rubik | lokalne pliki `src/fonts/Rubik-latin-400.woff2`, `Rubik-latin-500.woff2`, `Rubik-latin-ext-400.woff2`, `Rubik-latin-ext-500.woff2` (reguły `@font-face` w `src/fonts/fonts.css`) | podzbiór `.woff2` (wersja źródłowa nie jest zapisana w repozytorium) | OFL-1.1 | Copyright 2015 The Rubik Project Authors (https://github.com/googlefonts/rubik) (`public/fonts/OFL.txt`) |
| IBM Plex Mono | lokalne pliki `src/fonts/IBMPlexMono-latin-400.woff2` i `IBMPlexMono-latin-ext-400.woff2` | podzbiór `.woff2` (wersja źródłowa nie jest zapisana w repozytorium) | OFL-1.1 | Copyright 2017 IBM Corp. All rights reserved. (`public/fonts/OFL.txt`) |

Plik `public/fonts/OFL.txt` (nota praw autorskich Rubik i IBM Plex Mono oraz pełny tekst OFL-1.1) jest kopiowany przez Vite do `dist/fonts/OFL.txt`, więc trafia do każdego zbudowanego pakietu. Źródła, z którego pobrano pliki `.woff2` (np. paczki Fontsource), nie ma w repozytorium i nie zweryfikowano go lokalnie. Treść licencji w `@fontsource/source-serif-4/LICENSE` jest, poza nagłówkiem z notą, identyczna z tekstem w `public/fonts/OFL.txt` (sprawdzone porównaniem plików).

## Zależności runtime pierwszego planu

Wersje, licencje i noty praw autorskich odczytane z `node_modules/<pakiet>/package.json` i z pliku `LICENSE` każdej paczki (wersje zgadzają się z `package-lock.json`). Linia praw autorskich jest przepisana z pliku licencji paczki. Pakiety `@stll/*`, `docxodus` i czcionki opisano w osobnych sekcjach. Pełne teksty: MIT (Dodatek C), ISC (Dodatek D).

| Pakiet | Wersja | Licencja | Nota praw autorskich (z pliku licencji paczki) |
| --- | --- | --- | --- |
| react | 19.3.1 | MIT | Copyright (c) Meta Platforms, Inc. and affiliates. |
| react-dom | 19.3.1 | MIT | Copyright (c) Meta Platforms, Inc. and affiliates. |
| express | 4.22.3 | MIT | Copyright (c) 2009-2014 TJ Holowaychuk; (c) 2013-2014 Roman Shtylman; (c) 2014-2015 Douglas Christopher Wilson |
| ws | 8.23.1 | MIT | Copyright (c) 2011 Einar Otto Stangvik; (c) 2013 Arnout Kazemier and contributors; (c) 2016 Luigi Pinca and contributors |
| @modelcontextprotocol/server | 2.5.0 | Apache-2.0 (z przejściową częścią MIT) | Copyright (c) 2024-2025 Model Context Protocol a Series of LF Projects, LLC (plik `LICENSE` zawiera pełną treść Apache-2.0 dla nowych i przelicencjonowanych wkładów oraz MIT dla wcześniejszych wkładów) |
| @modelcontextprotocol/core | 2.5.0 | Apache-2.0 (z przejściową częścią MIT) | zależność przechodnia `@modelcontextprotocol/server`; Copyright (c) 2024-2025 Model Context Protocol a Series of LF Projects, LLC; paczka nie zawiera pliku `NOTICE` |
| @opentelemetry/api | 1.9.1 | Apache-2.0 | zależność przechodnia `@modelcontextprotocol/server`; Copyright The OpenTelemetry Authors; paczka nie zawiera pliku `NOTICE` |
| zod | 4.6.7 | MIT | Copyright (c) 2025 Colin McDonnell |
| saxes | 6.0.0 | ISC | brak pliku `LICENSE` w paczce; `package.json` deklaruje licencję `ISC` i autora Louis-Dominique Dubeau; linii praw autorskich nie ma w plikach lokalnych (nie dopisano jej) |
| lucide-react | 0.546.0 | ISC | Copyright (c) for portions of Lucide are held by Cole Bemis 2013-2023 as part of Feather (MIT). All other copyright (c) for Lucide are held by Lucide Contributors 2025. Fragmenty z Feather: MIT, Copyright (c) 2013-2023 Cole Bemis |
| temporal-spec | 1.0.1 | Apache-2.0 | Copyright 2026 Adam Shaw; część kodu pochodzi z projektu TypeScript (Copyright (c) Microsoft Corporation, Apache-2.0) |
| temporal-polyfill | 1.0.8 | MIT | Copyright (c) 2026 Adam Shaw |
| jszip | 3.10.2 | (MIT OR GPL-3.0-or-later), **wybrano MIT** | Copyright (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger, António Afonso |
| pako | 1.0.11 | (MIT AND Zlib) | Copyright (C) 2014-2017 by Vitaly Puzrin and Andrei Tuputcyn; kod zlib: (C) 1995-2013 Jean-loup Gailly and Mark Adler |
| motion | 12.43.0 | MIT | Copyright (c) 2024 Motion B.V. |
| yjs | 13.6.33 | MIT | Copyright (c) 2023 Kevin Jahns; Chair of Computer Science 5 (Databases & Information Systems), RWTH Aachen University, Germany |
| y-protocols | 1.0.7 | MIT | Copyright (c) 2019 Kevin Jahns |
| use-intl | 4.15.1 | MIT | Copyright (c) 2024 Jan Amann |
| prosemirror-commands 1.7.2, -dropcursor 1.8.4, -gapcursor 1.4.1, -history 1.5.2, -keymap 1.2.3, -model 1.25.13, -state 1.4.4, -transform 1.12.7, -view 1.44.0 | jak obok | MIT | Copyright (C) 2015-2017 by Marijn Haverbeke and others |
| prosemirror-tables | 1.8.5 | MIT | Copyright (C) 2015-2016 by Marijn Haverbeke and others |
| vite (budowanie, tryb `--dev`) | 8.4.0 | MIT | Copyright (c) 2019-present, VoidZero Inc. and Vite contributors |
| @tailwindcss/vite (budowanie) | 4.3.5 | MIT | Copyright (c) Tailwind Labs, Inc. |
| @vitejs/plugin-react (budowanie) | 6.3.0 | MIT | Copyright (c) 2019-present, Yuxi (Evan) You and Vite contributors |
| @types/ws (typy) | 8.18.2 | MIT | Copyright (c) Microsoft Corporation. |

Adresy e-mail autorów, które występują w plikach licencji niektórych paczek (np. express, prosemirror, yjs), pominięto w tabeli; pełne linie są w plikach `LICENSE` tych paczek.

W tym pliku nie przepisano tekstów licencji BSD-3-Clause (`qs`, `fast-uri`, `intl-messageformat`), BlueOak-1.0.0 (`graceful-fs`), MPL-2.0 (`lightningcss`, tylko etap budowania), CC-BY-4.0 (`caniuse-lite`, tylko `dev`) ani 0BSD (`tslib`). Ich teksty i noty są w plikach `LICENSE` odpowiednich paczek w `node_modules/` (lista z licencjami: `package-lock.json`).

### jszip: wybór licencji MIT

`jszip@3.10.2` jest licencjonowany podwójnie: „(MIT OR GPL-3.0-or-later)”. Plik `node_modules/jszip/LICENSE.markdown` zaczyna się od zdania: „JSZip is dual licensed. At your choice you may use it under the MIT license *or* the GPLv3 license.” **LexDocx jawnie wybiera licencję MIT dla `jszip`** i nie korzysta z niego na warunkach GPL-3.0-or-later. Nota MIT: Copyright (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger, António Afonso (tekst MIT: Dodatek C).

### pako: MIT AND Zlib

`pako@1.0.11` (przez `jszip` i `utif2`) jest licencjonowany łącznie na MIT (dodatki napisane w JavaScript, Copyright (C) 2014-2017 by Vitaly Puzrin and Andrei Tuputcyn) i Zlib (port kodu zlib 1.2.8, (C) 1995-2013 Jean-loup Gailly and Mark Adler). Obowiązują oba warunki jednocześnie. Tekst MIT: Dodatek C. Tekst licencji zlib, słowo w słowo z `node_modules/pako/lib/zlib/README` (wraz z jego wstępem):

```text
This port is based on zlib 1.2.8.

This port is under zlib license (see below) with contribution and addition of javascript
port under expat license (see LICENSE at root of project)

Copyright:
(C) 1995-2013 Jean-loup Gailly and Mark Adler
(C) 2014-2017 Vitaly Puzrin and Andrey Tupitsin


From zlib's README
=============================================================================

Acknowledgments:

  The deflate format used by zlib was defined by Phil Katz.  The deflate and
  zlib specifications were written by L.  Peter Deutsch.  Thanks to all the
  people who reported problems and suggested various improvements in zlib; they
  are too numerous to cite here.

Copyright notice:

 (C) 1995-2013 Jean-loup Gailly and Mark Adler

Copyright (c) <''year''> <''copyright holders''>

This software is provided 'as-is', without any express or implied
warranty. In no event will the authors be held liable for any damages
arising from the use of this software.

Permission is granted to anyone to use this software for any purpose,
including commercial applications, and to alter it and redistribute it
freely, subject to the following restrictions:

1. The origin of this software must not be misrepresented; you must not
   claim that you wrote the original software. If you use this software
   in a product, an acknowledgment in the product documentation would be
   appreciated but is not required.
2. Altered source versions must be plainly marked as such, and must not be
   misrepresented as being the original software.
3. This notice may not be removed or altered from any source distribution.


  Jean-loup Gailly        Mark Adler
  jloup@gzip.org          madler@alumni.caltech.edu
```

(Nazwisko jednego z autorów `pako` jest w pliku `LICENSE` zapisane „Andrei Tuputcyn”, a w `lib/zlib/README` „Andrey Tupitsin”; oba zapisy podano tak, jak występują w plikach paczki.)

## Docxodus: komponenty .NET / WebAssembly

Pakiet `docxodus@17.1.0` (MIT, Copyright (c) Microsoft Corporation i Copyright (c) 2025-2026 John Scrudato IV; tekst w sekcji „Docxodus (MIT)” wyżej) zawiera w `dist/wasm/_framework/` skompilowane do WebAssembly środowisko uruchomieniowe .NET oraz biblioteki: 36 plików `.wasm` (m.in. `dotnet.native.wasm`, `System.Private.CoreLib.wasm`, pozostałe `System.*.wasm`, `DocumentFormat.OpenXml.wasm`, `DocumentFormat.OpenXml.Framework.wasm`, `Docxodus.wasm`, `DocxodusWasm.wasm`) oraz skrypty `dotnet.js`, `dotnet.native.js`, `dotnet.runtime.js`, `dotnet.boot.js`. README paczki mówi: „Built on Docxodus, a .NET library for document manipulation based on OpenXML-PowerTools.”, a jego sekcja License brzmi „MIT”.

Ustalenia ze sprawdzenia paczki w `node_modules/` (2026-12-08):

- Paczka zawiera jeden plik licencji (`LICENSE`, MIT, powyżej). **Nie zawiera** pliku `NOTICE` ani zestawienia licencji dla dołączonych komponentów .NET.
- Licencji poszczególnych komponentów .NET w tych plikach `.wasm` **nie zweryfikowano lokalnie**. Zakłada się (NIEZWERYFIKOWANE), że środowisko uruchomieniowe .NET (`dotnet.*`, `System.*`) i Open XML SDK (`DocumentFormat.OpenXml*`) są wydawane przez Microsoft / .NET Foundation na licencji MIT; w paczce nie ma na to dowodu. Przed publikacją należy to potwierdzić w źródłach tych projektów (dotnet/runtime, dotnet/Open-XML-SDK) i, jeśli wymagają tego ich licencje, dopisać tutaj ich noty.

## Fikstury testowe z projektów open source (`tests/fixtures/word/`)

Trzy pliki `.docx` używane wyłącznie w testach pochodzą z publicznych repozytoriów na wolnych licencjach. Pliki są w repozytorium bez zmian treści (jedyna zmiana: `dc:creator` i `cp:lastModifiedBy` w `docProps/core.xml` zastąpiono wartościami „Autor” i „Redaktor”); źródło, data pobrania (2026-12-05) i sumy kontrolne: `tests/fixtures/word/OPIS.md`. Pliki są redystrybuowane razem z repozytorium.

| Plik w repozytorium | Projekt źródłowy i ścieżka | Licencja | Nota praw autorskich |
| --- | --- | --- | --- |
| `zmiany-sledzone-oxpt.docx` | Open-Xml-PowerTools (https://github.com/OpenXmlDev/Open-Xml-PowerTools), `TestFiles/RA001-Tracked-Revisions-01.docx` | MIT | Copyright (c) Microsoft Corporation |
| `komentarz-poi.docx` | Apache POI (https://github.com/apache/poi), `test-data/document/testComment.docx` | Apache-2.0 | NIEZWERYFIKOWANE lokalnie: w repozytorium nie ma linii praw autorskich ani treści `NOTICE` Apache POI; projekt jest wydawany przez The Apache Software Foundation (do potwierdzenia w jego pliku `NOTICE`) |
| `pole-tekstowe-mammoth.docx` | mammoth.js (https://github.com/mwilliamson/mammoth.js), `test/test-data/text-box.docx` | BSD-2-Clause | Copyright (c) 2013, Michael Williamson |

Skąd te noty:

- Open-Xml-PowerTools: licencja MIT i „Copyright Microsoft Corporation” są zapisane w `tests/fixtures/word/OPIS.md`; linię „Copyright (c) Microsoft Corporation” potwierdzono dodatkowo odczytem pliku `LICENSE` z gałęzi vNext tego projektu w sieci 2026-12-08 (pliku nie ma lokalnie).
- mammoth.js: pliku `LICENSE` nie ma w repozytorium ani w `node_modules/`; poniższy tekst i linię praw autorskich odczytano z publicznego pliku `LICENSE` na gałęzi master projektu 2026-12-08, a nie z pliku lokalnego.
- Apache POI: nie odczytano ani pliku `LICENSE`, ani `NOTICE` (pobranie `NOTICE` z podanego adresu zwróciło 404). Obowiązuje tekst Apache-2.0 z Dodatku A.

Licencja mammoth.js (BSD-2-Clause), tekst z publicznego pliku `LICENSE` projektu:

```text
Copyright (c) 2013, Michael Williamson
All rights reserved.

Redistribution and use in source and binary forms, with or without
modification, are permitted provided that the following conditions are met: 

1. Redistributions of source code must retain the above copyright notice, this
   list of conditions and the following disclaimer. 
2. Redistributions in binary form must reproduce the above copyright notice,
   this list of conditions and the following disclaimer in the documentation
   and/or other materials provided with the distribution. 

THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND
ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED
WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE
DISCLAIMED. IN NO EVENT SHALL THE COPYRIGHT OWNER OR CONTRIBUTORS BE LIABLE FOR
ANY DIRECT, INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES
(INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES;
LOSS OF USE, DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND
ON ANY THEORY OF LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT
(INCLUDING NEGLIGENCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF THIS
SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.
```

Teksty MIT (Open-Xml-PowerTools) i Apache-2.0 (Apache POI) są w Dodatkach C i A. Pięć pozostałych plików w `tests/fixtures/word/` to publiczne wzory i akty urzędowe, a nie materiały na licencji open source; ich podstawa prawna jest opisana (i oznaczona jako nieustalona tam, gdzie tak jest) w `tests/fixtures/word/OPIS.md`.

## Pozostałe nowe zależności przechodnie

- MIT: @base-ui/react, @floating-ui/*, @formatjs/*, better-result, lib0, marked, prosemirror-* (Marijn Haverbeke i współautorzy), react-compiler-runtime, reselect, temporal-polyfill, use-intl, utif2, valibot, y-protocols, yjs i inne wskazane w `package-lock.json`.
- ISC: hyphen, lucide-react 1.73.0 (zagnieżdżone w folio-react).
- BSD-3-Clause: intl-messageformat.
- MPL-2.0 OR Apache-2.0 (wybrana Apache-2.0): dompurify.

Pełna lista z wersjami: `package-lock.json` (pole `license` każdego wpisu).

---

# Dodatki: pełne teksty licencji

Teksty poniżej skopiowano słowo w słowo z plików obecnych w `node_modules/` lub w tym repozytorium (źródło podano przy każdym). Żadnego tekstu nie wpisano z pamięci. Jeżeli tekstu licencji nie było lokalnie, napisano o tym wprost (patrz sekcja o fiksturach open source wyżej: tekst licencji mammoth.js pobrano z sieci).

## Dodatek A. Apache License, Version 2.0

Źródło: `node_modules/@stll/folio-core/LICENSE` (identyczny z `LICENSE` pakietów `folio-react`, `docx-core`, `utf8-boundaries`, `folio-fonts`). Dotyczy pakietów `@stll/*`, czcionki `Caladea` (`node_modules/@stll/folio-fonts/licenses/caladea.txt`, `crosextrafonts-20130214` 1.002), `temporal-spec` (jego plik `LICENSE` ma własny krótki nagłówek z linią Copyright 2026 Adam Shaw), `dompurify` (wybrana Apache-2.0) i fikstury Apache POI. Standardowy dodatek „APPENDIX: How to apply the Apache License to your work” na końcu to część oryginalnego tekstu.

```text

                                 Apache License
                           Version 2.0, January 2004
                        http://www.apache.org/licenses/

   TERMS AND CONDITIONS FOR USE, REPRODUCTION, AND DISTRIBUTION

   1. Definitions.

      "License" shall mean the terms and conditions for use, reproduction,
      and distribution as defined by Sections 1 through 9 of this document.

      "Licensor" shall mean the copyright owner or entity authorized by
      the copyright owner that is granting the License.

      "Legal Entity" shall mean the union of the acting entity and all
      other entities that control, are controlled by, or are under common
      control with that entity. For the purposes of this definition,
      "control" means (i) the power, direct or indirect, to cause the
      direction or management of such entity, whether by contract or
      otherwise, or (ii) ownership of fifty percent (50%) or more of the
      outstanding shares, or (iii) beneficial ownership of such entity.

      "You" (or "Your") shall mean an individual or Legal Entity
      exercising permissions granted by this License.

      "Source" form shall mean the preferred form for making modifications,
      including but not limited to software source code, documentation
      source, and configuration files.

      "Object" form shall mean any form resulting from mechanical
      transformation or translation of a Source form, including but
      not limited to compiled object code, generated documentation,
      and conversions to other media types.

      "Work" shall mean the work of authorship, whether in Source or
      Object form, made available under the License, as indicated by a
      copyright notice that is included in or attached to the work
      (an example is provided in the Appendix below).

      "Derivative Works" shall mean any work, whether in Source or Object
      form, that is based on (or derived from) the Work and for which the
      editorial revisions, annotations, elaborations, or other modifications
      represent, as a whole, an original work of authorship. For the purposes
      of this License, Derivative Works shall not include works that remain
      separable from, or merely link (or bind by name) to the interfaces of,
      the Work and Derivative Works thereof.

      "Contribution" shall mean any work of authorship, including
      the original version of the Work and any modifications or additions
      to that Work or Derivative Works thereof, that is intentionally
      submitted to Licensor for inclusion in the Work by the copyright owner
      or by an individual or Legal Entity authorized to submit on behalf of
      the copyright owner. For the purposes of this definition, "submitted"
      means any form of electronic, verbal, or written communication sent
      to the Licensor or its representatives, including but not limited to
      communication on electronic mailing lists, source code control systems,
      and issue tracking systems that are managed by, or on behalf of, the
      Licensor for the purpose of discussing and improving the Work, but
      excluding communication that is conspicuously marked or otherwise
      designated in writing by the copyright owner as "Not a Contribution."

      "Contributor" shall mean Licensor and any individual or Legal Entity
      on behalf of whom a Contribution has been received by Licensor and
      subsequently incorporated within the Work.

   2. Grant of Copyright License. Subject to the terms and conditions of
      this License, each Contributor hereby grants to You a perpetual,
      worldwide, non-exclusive, no-charge, royalty-free, irrevocable
      copyright license to reproduce, prepare Derivative Works of,
      publicly display, publicly perform, sublicense, and distribute the
      Work and such Derivative Works in Source or Object form.

   3. Grant of Patent License. Subject to the terms and conditions of
      this License, each Contributor hereby grants to You a perpetual,
      worldwide, non-exclusive, no-charge, royalty-free, irrevocable
      (except as stated in this section) patent license to make, have made,
      use, offer to sell, sell, import, and otherwise transfer the Work,
      where such license applies only to those patent claims licensable
      by such Contributor that are necessarily infringed by their
      Contribution(s) alone or by combination of their Contribution(s)
      with the Work to which such Contribution(s) was submitted. If You
      institute patent litigation against any entity (including a
      cross-claim or counterclaim in a lawsuit) alleging that the Work
      or a Contribution incorporated within the Work constitutes direct
      or contributory patent infringement, then any patent licenses
      granted to You under this License for that Work shall terminate
      as of the date such litigation is filed.

   4. Redistribution. You may reproduce and distribute copies of the
      Work or Derivative Works thereof in any medium, with or without
      modifications, and in Source or Object form, provided that You
      meet the following conditions:

      (a) You must give any other recipients of the Work or
          Derivative Works a copy of this License; and

      (b) You must cause any modified files to carry prominent notices
          stating that You changed the files; and

      (c) You must retain, in the Source form of any Derivative Works
          that You distribute, all copyright, patent, trademark, and
          attribution notices from the Source form of the Work,
          excluding those notices that do not pertain to any part of
          the Derivative Works; and

      (d) If the Work includes a "NOTICE" text file as part of its
          distribution, then any Derivative Works that You distribute must
          include a readable copy of the attribution notices contained
          within such NOTICE file, excluding those notices that do not
          pertain to any part of the Derivative Works, in at least one
          of the following places: within a NOTICE text file distributed
          as part of the Derivative Works; within the Source form or
          documentation, if provided along with the Derivative Works; or,
          within a display generated by the Derivative Works, if and
          wherever such third-party notices normally appear. The contents
          of the NOTICE file are for informational purposes only and
          do not modify the License. You may add Your own attribution
          notices within Derivative Works that You distribute, alongside
          or as an addendum to the NOTICE text from the Work, provided
          that such additional attribution notices cannot be construed
          as modifying the License.

      You may add Your own copyright statement to Your modifications and
      may provide additional or different license terms and conditions
      for use, reproduction, or distribution of Your modifications, or
      for any such Derivative Works as a whole, provided Your use,
      reproduction, and distribution of the Work otherwise complies with
      the conditions stated in this License.

   5. Submission of Contributions. Unless You explicitly state otherwise,
      any Contribution intentionally submitted for inclusion in the Work
      by You to the Licensor shall be under the terms and conditions of
      this License, without any additional terms or conditions.
      Notwithstanding the above, nothing herein shall supersede or modify
      the terms of any separate license agreement you may have executed
      with Licensor regarding such Contributions.

   6. Trademarks. This License does not grant permission to use the trade
      names, trademarks, service marks, or product names of the Licensor,
      except as required for reasonable and customary use in describing the
      origin of the Work and reproducing the content of the NOTICE file.

   7. Disclaimer of Warranty. Unless required by applicable law or
      agreed to in writing, Licensor provides the Work (and each
      Contributor provides its Contributions) on an "AS IS" BASIS,
      WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or
      implied, including, without limitation, any warranties or conditions
      of TITLE, NON-INFRINGEMENT, MERCHANTABILITY, or FITNESS FOR A
      PARTICULAR PURPOSE. You are solely responsible for determining the
      appropriateness of using or redistributing the Work and assume any
      risks associated with Your exercise of permissions under this License.

   8. Limitation of Liability. In no event and under no legal theory,
      whether in tort (including negligence), contract, or otherwise,
      unless required by applicable law (such as deliberate and grossly
      negligent acts) or agreed to in writing, shall any Contributor be
      liable to You for damages, including any direct, indirect, special,
      incidental, or consequential damages of any character arising as a
      result of this License or out of the use or inability to use the
      Work (including but not limited to damages for loss of goodwill,
      work stoppage, computer failure or malfunction, or any and all
      other commercial damages or losses), even if such Contributor
      has been advised of the possibility of such damages.

   9. Accepting Warranty or Additional Liability. While redistributing
      the Work or Derivative Works thereof, You may choose to offer,
      and charge a fee for, acceptance of support, warranty, indemnity,
      or other liability obligations and/or rights consistent with this
      License. However, in accepting such obligations, You may act only
      on Your own behalf and on Your sole responsibility, not on behalf
      of any other Contributor, and only if You agree to indemnify,
      defend, and hold each Contributor harmless for any liability
      incurred by, or claims asserted against, such Contributor by reason
      of your accepting any such warranty or additional liability.

   END OF TERMS AND CONDITIONS

   APPENDIX: How to apply the Apache License to your work.

      To apply the Apache License to your work, attach the following
      boilerplate notice, with the fields enclosed by brackets "[]"
      replaced with your own identifying information. (Don't include
      the brackets!)  The text should be enclosed in the appropriate
      comment syntax for the file format. We also recommend that a
      file or class name and description of purpose be included on the
      same "printed page" as the copyright notice for easier
      identification within third-party archives.

   Copyright [yyyy] [name of copyright owner]

   Licensed under the Apache License, Version 2.0 (the "License");
   you may not use this file except in compliance with the License.
   You may obtain a copy of the License at

       http://www.apache.org/licenses/LICENSE-2.0

   Unless required by applicable law or agreed to in writing, software
   distributed under the License is distributed on an "AS IS" BASIS,
   WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
   See the License for the specific language governing permissions and
   limitations under the License.
```

## Dodatek B. SIL Open Font License, Version 1.1

Źródło: `public/fonts/OFL.txt` w tym repozytorium (nagłówek z notami praw autorskich Rubik i IBM Plex Mono oraz pełny tekst licencji). Ten sam tekst licencji (po nagłówku) jest w `node_modules/@fontsource/source-serif-4/LICENSE` i w 11 plikach OFL-1.1 w `node_modules/@stll/folio-fonts/licenses/*.txt` (wszystkie poza `caladea.txt`, która jest na Apache-2.0; każdy plik ma własną notę praw autorskich danej rodziny, patrz sekcja „Czcionki (@stll/folio-fonts, SIL Open Font License 1.1 i Apache-2.0)”).

```text
Rubik: Copyright 2015 The Rubik Project Authors (https://github.com/googlefonts/rubik)
IBM Plex Mono: Copyright 2017 IBM Corp. All rights reserved.

These Font Software files are licensed under the SIL Open Font License, Version 1.1.
This license is copied below, and is also available with a FAQ at:
https://openfontlicense.org


-----------------------------------------------------------
SIL OPEN FONT LICENSE Version 1.1 - 26 February 2007
-----------------------------------------------------------

PREAMBLE
The goals of the Open Font License (OFL) are to stimulate worldwide
development of collaborative font projects, to support the font creation
efforts of academic and linguistic communities, and to provide a free and
open framework in which fonts may be shared and improved in partnership
with others.

The OFL allows the licensed fonts to be used, studied, modified and
redistributed freely as long as they are not sold by themselves. The
fonts, including any derivative works, can be bundled, embedded,
redistributed and/or sold with any software provided that any reserved
names are not used by derivative works. The fonts and derivatives,
however, cannot be released under any other type of license. The
requirement for fonts to remain under this license does not apply
to any document created using the fonts or their derivatives.

DEFINITIONS
"Font Software" refers to the set of files released by the Copyright
Holder(s) under this license and clearly marked as such. This may
include source files, build scripts and documentation.

"Reserved Font Name" refers to any names specified as such after the
copyright statement(s).

"Original Version" refers to the collection of Font Software components as
distributed by the Copyright Holder(s).

"Modified Version" refers to any derivative made by adding to, deleting,
or substituting -- in part or in whole -- any of the components of the
Original Version, by changing formats or by porting the Font Software to a
new environment.

"Author" refers to any designer, engineer, programmer, technical
writer or other person who contributed to the Font Software.

PERMISSION & CONDITIONS
Permission is hereby granted, free of charge, to any person obtaining
a copy of the Font Software, to use, study, copy, merge, embed, modify,
redistribute, and sell modified and unmodified copies of the Font
Software, subject to the following conditions:

1) Neither the Font Software nor any of its individual components,
in Original or Modified Versions, may be sold by itself.

2) Original or Modified Versions of the Font Software may be bundled,
redistributed and/or sold with any software, provided that each copy
contains the above copyright notice and this license. These can be
included either as stand-alone text files, human-readable headers or
in the appropriate machine-readable metadata fields within text or
binary files as long as those fields can be easily viewed by the user.

3) No Modified Version of the Font Software may use the Reserved Font
Name(s) unless explicit written permission is granted by the corresponding
Copyright Holder. This restriction only applies to the primary font name as
presented to the users.

4) The name(s) of the Copyright Holder(s) or the Author(s) of the Font
Software shall not be used to promote, endorse or advertise any
Modified Version, except to acknowledge the contribution(s) of the
Copyright Holder(s) and the Author(s) or with their explicit written
permission.

5) The Font Software, modified or unmodified, in part or in whole,
must be distributed entirely under this license, and must not be
distributed under any other license. The requirement for fonts to
remain under this license does not apply to any document created
using the Font Software.

TERMINATION
This license becomes null and void if any of the above conditions are
not met.

DISCLAIMER
THE FONT SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND,
EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO ANY WARRANTIES OF
MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT
OF COPYRIGHT, PATENT, TRADEMARK, OR OTHER RIGHT. IN NO EVENT SHALL THE
COPYRIGHT HOLDER BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY,
INCLUDING ANY GENERAL, SPECIAL, INDIRECT, INCIDENTAL, OR CONSEQUENTIAL
DAMAGES, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING
FROM, OUT OF THE USE OR INABILITY TO USE THE FONT SOFTWARE OR FROM
OTHER DEALINGS IN THE FONT SOFTWARE.
```

## Dodatek C. Licencja MIT

Źródło: treść licencji z `node_modules/zod/LICENSE` (bez linii nagłówka i linii „Copyright (c) 2025 Colin McDonnell”, która należy do pakietu `zod`). Ten sam tekst (słowo w słowo) mają pozostałe pakiety MIT z tabeli wyżej; linię praw autorskich każdego z nich podano w tabeli. Linię „Copyright (c) <rok> <posiadacz>” należy wstawić przed poniższym tekstem zgodnie z tabelą.

```text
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

## Dodatek D. Licencja ISC

Źródło: `node_modules/lucide-react/LICENSE` (pierwszy blok, z linią praw autorskich Lucide). Pakiet `saxes` deklaruje licencję ISC w `package.json` bez pliku licencji; obowiązuje tekst ISC, ale jego linii praw autorskich nie ustalono lokalnie. Drugi blok pliku (MIT dla fragmentów z Feather) jest uwzględniony w tabeli i w Dodatku C.

```text
ISC License

Copyright (c) for portions of Lucide are held by Cole Bemis 2013-2023 as part of Feather (MIT). All other copyright (c) for Lucide are held by Lucide Contributors 2025.

Permission to use, copy, modify, and/or distribute this software for any
purpose with or without fee is hereby granted, provided that the above
copyright notice and this permission notice appear in all copies.

THE SOFTWARE IS PROVIDED "AS IS" AND THE AUTHOR DISCLAIMS ALL WARRANTIES
WITH REGARD TO THIS SOFTWARE INCLUDING ALL IMPLIED WARRANTIES OF
MERCHANTABILITY AND FITNESS. IN NO EVENT SHALL THE AUTHOR BE LIABLE FOR
ANY SPECIAL, DIRECT, INDIRECT, OR CONSEQUENTIAL DAMAGES OR ANY DAMAGES
WHATSOEVER RESULTING FROM LOSS OF USE, DATA OR PROFITS, WHETHER IN AN
ACTION OF CONTRACT, NEGLIGENCE OR OTHER TORTIOUS ACTION, ARISING OUT OF
OR IN CONNECTION WITH THE USE OR PERFORMANCE OF THIS SOFTWARE.
```

## Teksty niedostępne lokalnie

- Licencja i `NOTICE` projektu Apache POI: nie było ich lokalnie ani nie udało się ich pobrać (patrz sekcja o fikstury open source).
- Licencje komponentów .NET i Open XML SDK w plikach `.wasm` w `docxodus`: nie ma ich w paczce (patrz sekcja „Docxodus: komponenty .NET / WebAssembly”).
- Linia praw autorskich `saxes`, `@stll/conditions`, `@stll/template-conditions`: nie ma jej w plikach lokalnych.
