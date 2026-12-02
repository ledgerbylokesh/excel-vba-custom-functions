"""Check the releasable source tree. Excel runs the separate VBA tests."""
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parents[1]
FUNCTIONS = set(
    "MultipleLookup FuzzyLookup InputMonth GetMonthName IsPANNumber IsGSTNumber "
    "IsGSTChecksumValid IsTANNumber IsIFSCCode ConvertToINRWords WordCount WorksheetCount".split()
)
MODULES = {
    "FinancialMonths", "FuzzyLookupFormula", "GSTCheckSum", "INRNumbertoWords",
    "IdentifierValidation", "LookupFunctions", "TextAndWorkbook",
}
PROCEDURES = re.compile(r"^(?:Public |Private )?(Function|Sub)\b", re.M | re.I)
STARTUP_OR_EXTERNAL = re.compile(
    r"\b(?:Auto_Open|Auto_Close|Workbook_Open|Shell|CreateObject|GetObject|"
    r"Declare|MacScript|AppleScriptTask|SaveAddIn|URLDownloadToFile)\b",
    re.I,
)
PERSONAL_DATA = re.compile(
    r"[\w.+-]+@[\w.-]+\.[A-Za-z]{2,}|/Users/|[A-Z]:\\Users\\|"
    r"https?://[^\s]+sharepoint\.com|\bBDO(?:India|Global)?\b",
    re.I,
)
BINARY_EXTENSIONS = {".xlsm", ".xlsx", ".xlsb", ".xlam", ".bin", ".xls", ".xla", ".zip"}


def inspect_module(path):
    text = path.read_text(encoding="ascii")
    assert re.search(r'^Attribute VB_Name = "' + path.stem + r'"$', text, re.M), path
    assert re.search(r"^Option Explicit$", text, re.M), path
    for kind in ("function", "sub"):
        declarations = [x for x in PROCEDURES.findall(text) if x.lower() == kind]
        assert len(declarations) == len(re.findall(r"^End " + kind + r"\s*$", text, re.M | re.I)), path
    code = "\n".join(line for line in text.splitlines() if not line.lstrip().startswith("'"))
    assert not STARTUP_OR_EXTERNAL.search(code), path
    return text


def main():
    files = sorted((ROOT / "src").glob("*.bas"))
    assert {p.stem for p in files} == MODULES
    declarations = [name for p in files for name in re.findall(r"^Public Function (\w+)", inspect_module(p), re.M)]
    assert set(declarations) == FUNCTIONS and len(declarations) == len(FUNCTIONS)
    test = inspect_module(ROOT / "tests/TestFunctions.bas")
    assert len(re.findall(r"^    Check\s+.+, \"[^\"]+\"$", test, re.M)) == 25
    for path in ROOT.rglob("*"):
        if path == Path(__file__).resolve() or not path.is_file() or {".git", "__pycache__"} & set(path.parts):
            continue
        assert not path.is_symlink(), path
        assert path.suffix.lower() not in BINARY_EXTENSIONS, path
        assert not PERSONAL_DATA.search(path.read_text(encoding="utf-8")), path
    print("Static source verification passed: 7 modules, 12 functions and 25 assertions discovered.")
    print("The assertion count is static; Excel executes the assertions separately.")


if __name__ == "__main__":
    main()
