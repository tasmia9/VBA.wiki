    Sheets("Formatted").Select
   Range("A1").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.Copy
    Sheets("BKRSSTPF").Select
    Range("A1").Select
    ActiveSheet.Paste