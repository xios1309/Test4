# Arabic DOCX Translation Pipeline

Complete automated pipeline to build Arabic DOCX from English source + Darija translations.

## Quick Start

### Requirements
- Python 3.7+
- Libraries: `python-docx`, `lxml`

Install with:
```bash
pip install python-docx lxml
```

### Usage

1. **Place input files in this folder:**
   - `C1.docx` (English source document)
   - `C1_tr_segments_P0-P921.txt` (Full translated segments with format: `=== P#.S# ===\ntext`)

2. **Run the pipeline:**
   ```bash
   python pipeline_runner.py
   ```

3. **Get output:**
   - `C1-ar.docx` (Final Arabic document with RTL formatting)

## What It Does

The pipeline automatically:

### Step 1: Split Translated Segments
- Reads the full `C1_tr_segments_P0-P921.txt` file
- Splits into chunks (~50 segments per file)
- Creates `translated/` folder with chunks like:
  - `C1_tr_segments_P0-P49.txt`
  - `C1_tr_segments_P50-P99.txt`
  - etc.

### Step 2: Build Translation Dictionaries
- Parses each segment chunk
- Creates Python dictionaries in `tr/` folder:
  - `translations_1.py`
  - `translations_2.py`
  - etc.
- Each file maps `(paragraph_id, segment_id)` → Arabic text

### Step 3: Build Arabic DOCX
- Loads original `C1.docx`
- Applies Arabic text from all translation dictionaries
- Sets RTL formatting:
  - Arabic language tag (`ar-MA`)
  - RTL text direction
  - Arial font for complex script
- Saves as `C1-ar.docx`

## Expected Segment Format

Input file `C1_tr_segments_P0-P921.txt` should be formatted as:

```
=== P0.S0 ===
Arabic text for paragraph 0, segment 0

=== P0.S1 ===
Arabic text for paragraph 0, segment 1

=== P1.S0 ===
Arabic text for paragraph 1, segment 0

...
```

## Output Files

After running, you'll have:

```
.
├── C1-ar.docx                    ✓ FINAL OUTPUT
├── translated/                   (can delete after)
│   ├── C1_tr_segments_P0-P49.txt
│   ├── C1_tr_segments_P50-P99.txt
│   └── ...
├── tr/                           (can delete after)
│   ├── translations_1.py
│   ├── translations_2.py
│   └── ...
└── pipeline_runner.py
```

The `translated/` and `tr/` folders are temporary and can be deleted after `C1-ar.docx` is created.

## Troubleshooting

**Error: "C1.docx not found"**
- Make sure `C1.docx` is in the same folder as `pipeline_runner.py`

**Error: "C1_tr_segments_P0-P921.txt not found"**
- Make sure the translation file is in the same folder with the exact name
- Check that segments are formatted correctly with `=== P#.S# ===` headers

**Missing translations in output**
- Some paragraphs may not have translations if keys don't match
- Check that paragraph IDs (P#) and segment IDs (S#) are correct

## Requirements for Input Segments

The translation file must:
1. Be named exactly `C1_tr_segments_P0-P921.txt`
2. Use format: `=== P#.S# ===\n<text>\n` for each segment
3. Be valid UTF-8 with Arabic characters
4. Contain all 921 segments (if fewer, output DOCX will have partial translations)

## Equation Handling

The pipeline keeps LaTeX equations in the translated text:
- Equations appear as LaTeX format (e.g., `\widehat{y^{\left(i\right)}}`)
- This ensures the DOCX file remains valid and opens without errors
- Equations can be converted to Word format manually if needed
- All content is fully editable in Microsoft Word

## Notes

- The pipeline preserves all original formatting from `C1.docx`
- RTL direction is automatically applied to all translated text
- Arabic font (Arial) is set for complex script support
- Equations are preserved as LaTeX text for document integrity
- The output DOCX is fully editable and error-free in Microsoft Word
