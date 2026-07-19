
TXT File Creator & Validator for MCV (ady, kbd)
============================

**Design and Development:** [nemerko](https://github.com/nemerko)

**Version:** 1.2<br>
**Release Date:** 2025-11-09<br>
**License:** This software is released under the Nemerko Limited Open License (NLO License). It is source-visible and may be used under the following conditions:

1. The source code may be viewed and used for personal or educational purposes.
2. No modifications, forks, or derivative works are permitted.
3. Redistribution is allowed only in its original, unmodified form.
4. Commercial use—including integration into paid products, services, or platforms—requires prior written permission from the author.
5. Author attribution and this license text must remain intact in all copies.
6. The software is provided "as is", without any warranty or guarantee of performance.

Copyright © [2025] NEMERKO LTD. / M. Ugur Nemlioglu
circassian-transliterate (circ.py):  © [2025] [@bozden](https://github.com/HarikalarKutusu)

This license is inspired by the MIT License but introduces restrictions on modification and commercial deployment to preserve the integrity of the original work.

#### Description:

TXT File Creator & Validator is a VBA application designed to classify Adyghean and Kabardian (Circassian Languages) sentences into topics, save them in **_.txt_** format with UTF-8 encoding, validate these files, compute statistics, and perform Turkish letter transliterations efficiently and error-free.

#### Details:

This VBA application was developed to classify the sentences prepared for the purpose of creating Adyghe and Kabardian datasets within the scope of the **Mozilla Common Voice (MCV)** project, check their conformity, calculate some statistics and make them available for loading into the MCV system.

Special thanks to [@bozden](https://github.com/HarikalarKutusu) for the following works that provided the infrastructure and the idea behind this application:

*   **circassian-transliterate (circ.py):** Developed by [@bozden](https://github.com/HarikalarKutusu).
*   An Excel file customized for sentence preparation for MCV Adyghe and Kabardian (\[ISO:639-II\]: ady, kbd).

The **circassian-transliterate** tool uses Turkish transliteration tables for Adyghe (ady->tr) and Kabardian (kbd->tr) developed by [@nemerko](https://github.com/nemerko), while providing additional functions like sentence analysis and statistical reporting.

TXT File creator & Validator for MCV Application was developed by [nemerko](https://github.com/nemerko) for the following purposes:

*   To place sentences tagged according to their topics in .txt files.
*   To easily validate the prepared sentences according to the given parameters using the circassian-transliterate application in the background, and to ensure that they can be loaded into the MCV system in bulk and without any problems..

#### Gains:

Unlike other common languages, creating and saving Adyghe and Kabardian sentences directly in the MCV system can cause various problems. In short, these are problems such as character and spelling problems, and the fact that most of the native speakers of this language, which is in the status of a language that is on the verge of extinction, are not literate in this language.

With this application, the sentences are first prepared in an excel file, labeled according to their fields, and then classified quickly and without errors, and made practically uploadable to the MCV system. The application provides the following functions:

*   Checking the appropriateness of sentences before sending them to the MCV portal.
*   Classifying sentences by topic.
*   Correcting invalid characters.
*   Calculating statistics.
*   Performing ady->tr and kbd-tr transliterations.

The application is designed with an interactive and user-friendly interface for these operations.

#### Output File Formats:

*   .txt (UTF-8)
*   .tsv (UTF-8)

1.  **Grouped Sentences (Primary Output):**
    *   **Filename Format:** `{yyyy}-{mm}-{dd}-{selected_variant(sheet_name)}-d1~d2~d3.txt`
2.  **Additional Files from `circ.py`:**
    *   Validation/Statistics: `{yyyy}-{mm}-{dd}-{selected_variant(sheet_name)}-d1~d2~d3_{val/inval/chars/words}.tsv`
    *   Transliteration: `{yyyy}-{mm}-{dd}-{selected_variant(sheet_name)}-d1~d2~d3_latin.txt`

#### Requirements:

*   **Python v3.12.9**
*   **Excel 2021**
*   **Microsoft ActiveX Data Objects 6.1 Library**
*   **circassian-transliterate app**

The program creates `.txt` and `.tsv` files in the designated "Destination Folder" and organizes them by filename. The ease of grouping and domain-based file naming accelerates preparation for the MCV project. Additional details about parameters are available at the [circassian-transliterate repository](https://github.com/HarikalarKutusu/circassian-transliterate).

_______________________________________________________________________________________________________
#### Version History:
v1.12: Released 2025-11-09
	Added feature to automatically group sentences according to variants.

v1.11: Released 2025-09-09
	Minor bug fixed.

v1.10: Released 2025-08-15
	Added more error handling and user prompts.

v1.01: Released 2025-07-21
	circ.py paused for go on next file.

v1.00: Released 2025-04-30
	.xlsx file replaced with .xlmx
	.VBA form added.