"""Generate translation files structure."""
import os
from pathlib import Path

# Create translation directory
trans_dir = Path('./translation_c1v2')
trans_dir.mkdir(exist_ok=True)

# Create an empty translations file that the script can load
translations_file = trans_dir / 'translations_001.py'

content = """# Translation dictionary for C1_v2.docx paragraphs
# Keys are tuples: (paragraph_index, segment_index)
# Values are translated text strings in Arabic/Darija

T = {
    # Add your translations here in this format:
    # (0, 0): "مرحبا بكم",  # Paragraph 0, Segment 0
    # (1, 0): "هذا نص مترجم",
    # (2, 0): "المزيد من المحتوى",
}
"""

with open(translations_file, 'w', encoding='utf-8') as f:
    f.write(content)

print(f"Created {translations_file}")
print("Translation directory structure created successfully!")
