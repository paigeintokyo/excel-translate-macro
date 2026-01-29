# Excel Translate Macro

A VBA macro that translates all text in an Excel worksheet to another language using Excel's built-in `TRANSLATE()` function.

## Requirements

- **Microsoft 365** with the `TRANSLATE()` function available
- The `TRANSLATE()` function may require Microsoft 365 Insider channels or a recent Excel version

## Features

- Translates all text cells in the active sheet to a new sheet
- Supports auto-detection of source language
- Preserves original sheet formatting and layout
- Option to keep formulas or convert to static values
- Handles locale-specific list separators (comma vs semicolon)
- Progress logging via Debug.Print (visible in VBA Immediate Window)

## Installation

1. Open your Excel workbook
2. Press `Alt + F11` to open the VBA Editor
3. Right-click on your project in the Project Explorer
4. Select **Import File...** and choose `TranslateSheet.bas`

Or manually:
1. Press `Alt + F11` to open the VBA Editor
2. Insert a new module: **Insert > Module**
3. Copy and paste the code from `TranslateSheet.bas`

## Usage

1. Select the worksheet you want to translate
2. Run the macro:
   - Press `Alt + F8`
   - Select `TranslateActiveSheetToNewSheet`
   - Click **Run**
3. Enter the source language code (or leave blank for auto-detect)
4. Enter the target language code (required)
5. Enter a name for the new sheet (or use the default)
6. Choose whether to convert formulas to values

## Supported Language Codes

| Code | Language |
|------|----------|
| `en` | English |
| `ja` | Japanese |
| `ko` | Korean |
| `fr` | French |
| `de` | German |
| `es` | Spanish |
| `zh-Hans` | Chinese (Simplified) |
| `zh-Hant` | Chinese (Traditional) |

See [Microsoft's TRANSLATE function documentation](https://support.microsoft.com/en-us/office/translate-function-d34f71c7-2ffe-409a-9a63-5eb5e91aa3dd) for a complete list of supported languages.

## How It Works


1. Creates a copy of the active sheet (preserving formatting)
2. Identifies all cells containing text constants
3. Replaces each text cell with a `=TRANSLATE()` formula referencing the original
4. Optionally converts the formula results to static values

### YouTube
[![Excel VBA: Auto-Translate a Worksheet to a New Sheet using TRANSLATE](https://github.com/user-attachments/assets/d38829a4-9dc1-46cf-b688-6bb50c8b1a44)](https://www.youtube.com/watch?v=dTq9r5KzsKo)


## Troubleshooting

### "TRANSLATE() is not available" error

The `TRANSLATE()` function requires:
- Microsoft 365 subscription
- Recent Excel version (check for updates)
- Try Microsoft 365 Insider channels for early access

### Slow performance with large sheets

- The macro processes cells in batches and shows progress every 200 cells
- Check the Immediate Window (`Ctrl + G` in VBA Editor) for progress logs

## License

MIT License
