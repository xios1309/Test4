import re
from pathlib import Path

# Input and output directories
inp_dir = Path("translated")
out_dir = Path("tr")

# Create output directory if it doesn't exist
out_dir.mkdir(exist_ok=True)

def wrap_text(text, width=80):
    """Wrap text to specified width."""
    words = text.split()
    lines = []
    current = ""

    for word in words:
        if len(current) + len(word) + 1 <= width:
            current = f"{current} {word}".strip()
        else:
            lines.append(current)
            current = word

    if current:
        lines.append(current)

    return lines


# Find all C1_tr_segments_P*.txt files in translated folder
segment_files = sorted(inp_dir.glob("C1_tr_segments_P*.txt"))

if not segment_files:
    print(f"No segment files found in {inp_dir}")
    exit(1)

print(f"Found {len(segment_files)} segment files in {inp_dir}\n")

total_segments = 0

# Process each segment file
for i, inp_file in enumerate(segment_files, 1):
    out_file = out_dir / f"translations_{i}.py"
    
    print(f"[{i}/{len(segment_files)}] Processing {inp_file.name}...")
    
    try:
        with open(inp_file, "r", encoding="utf-8") as f:
            txt = f.read()

        # Extract segments with format: === P#.S# ===\ntext
        parts = re.findall(
            r"=== P(\d+)\.S(\d+) ===\n(.*?)(?=\n=== P\d+\.S\d+|\Z)",
            txt,
            flags=re.DOTALL
        )

        if not parts:
            print(f"  ⚠ No segments found")
            continue

        with open(out_file, "w", encoding="utf-8") as out_f:
            out_f.write("T = {}\n\n")

            for p, s, content in parts:
                content = content.strip()

                if len(content) < 100:
                    content = content.replace("\\", "\\\\").replace('"', '\\"')
                    out_f.write(f'T[({p}, {s})] = "{content}"\n\n')
                else:
                    out_f.write(f"T[({p}, {s})] = (\n")

                    for line in wrap_text(content):
                        line = line.replace("\\", "\\\\").replace('"', '\\"')
                        out_f.write(f'    "{line} "\n')

                    out_f.write(")\n\n")

        print(f"  ✓ Created translations_{i}.py ({len(parts)} segments)")
        total_segments += len(parts)

    except Exception as e:
        print(f"  ✗ Error: {e}")

print(f"\n✓ Successfully processed {len(segment_files)} files")
print(f"✓ Total segments converted: {total_segments}")
print(f"✓ Output files saved to {out_dir}/")
