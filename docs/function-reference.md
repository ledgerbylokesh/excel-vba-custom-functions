# Function reference

All identifier examples below are fabricated format exercises, not verified registrations. A TRUE result is not proof of issuance, active registration, identity or bank branch existence. GSTIN structure checks do not validate state codes against a registry.

| Function | Example formula | Expected behavior |
| --- | --- | --- |
| MultipleLookup | `=MultipleLookup("A",A2:B5,2)` | Comma-delimited values in input order; case-sensitive; #N/A if missing |
| FuzzyLookup | `=FuzzyLookup("Demo PVT LTD",D2:D4,75)` | Best normalized match; first on tie; #N/A if below threshold |
| InputMonth | `=InputMonth(DATE(2026,4,1))` | 1 (April); March is 12 |
| GetMonthName | `=GetMonthName(12)` | March; #VALUE! outside 1-12 |
| IsPANNumber | `=IsPANNumber("ZZZPZ0000Z")` | TRUE for the supported format only |
| IsGSTNumber | `=IsGSTNumber("99ZZZPZ0000Z1ZZ")` | TRUE for syntax only |
| IsGSTChecksumValid | `=IsGSTChecksumValid("99ZZZPZ0000Z1ZZ")` | TRUE for syntax and checksum; prefix 99 is intentionally fictional, not an assigned-state check |
| IsTANNumber | `=IsTANNumber("ZZZZ00000Z")` | TRUE for syntax only |
| IsIFSCCode | `=IsIFSCCode("ZZZZ0DEMO00")` | TRUE for syntax only |
| ConvertToINRWords | `=ConvertToINRWords(123456.78)` | One Lakh Twenty Three Thousand Four Hundred Fifty Six Rupees and Seventy Eight Paise |
| WordCount | `=WordCount(F2)` | Counts space-separated words; tabs, newlines and nonbreaking spaces normalized |
| WorksheetCount | `=WorksheetCount()` | Count all sheets (including chart sheets) in formula's workbook |

`WorksheetCount("Book1.xlsx")` addresses an already-open workbook; #REF! if not found. Recalculate after sheet changes. `ConvertToINRWords` rounds to two decimal places, supports signed amounts and absolute rounded values through 999,999,999.99; larger values return #NUM!. `FuzzyLookup` accepts a one-dimensional range, uses normalized Levenshtein similarity from 0 to 100, and expands PVT/LTD. Limit lookup ranges to populated rows; fuzzy similarity is not proof that two entities are identical. `MultipleLookup` is comma-delimited (not a spill array or escaped CSV). Use the correct formula separator for your Excel locale.
