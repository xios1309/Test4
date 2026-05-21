"""
Split C1_segments_P0-P921.txt into chunks and format with headers
Creates files like: C1_segments_P0-P50.txt, C1_segments_P51-P100.txt, etc.
"""

from pathlib import Path
import re

# Read the formatted segments file
input_file = 'C1_tr_segments_P0-P921.txt'
with open(input_file, 'r', encoding='utf-8') as f:
    content = f.read()

# Parse segments - split by "=== P#.S# ===" headers
segment_pattern = r'=== (P\d+\.S\d+) ===\n(.*?)(?=\n=== P\d+\.S\d+ ===|\Z)'
segments = re.findall(segment_pattern, content, re.DOTALL)

total_segments = len(segments)
print(f"Total segments found: {total_segments}\n")

# Determine chunk size
chunk_size = 50  # segments per file

# Create chunks
chunks = []
for i in range(0, len(segments), chunk_size):
    chunk = segments[i:i+chunk_size]
    chunks.append(chunk)

print(f"Creating {len(chunks)} chunk files with ~{chunk_size} segments each\n")

# Write each chunk to a file
for chunk_num, chunk in enumerate(chunks):
    if not chunk:
        continue
    
    # Get first and last segment IDs
    first_seg_id = chunk[0][0]  # e.g., "P0.S0"
    last_seg_id = chunk[-1][0]   # e.g., "P50.S0"
    
    # Extract P numbers for filename
    first_match = re.search(r'P(\d+)', first_seg_id)
    last_match = re.search(r'P(\d+)', last_seg_id)
    
    if first_match and last_match:
        first_p = int(first_match.group(1))
        last_p = int(last_match.group(1))
        output_filename = f"C1_segments_P{first_p}-P{last_p}.txt"
    else:
        output_filename = f"C1_segments_chunk_{chunk_num}.txt"
    
    # Write chunk with headers
    with open(output_filename, 'w', encoding='utf-8') as f:
        for seg_id, text in chunk:
            f.write(f"=== {seg_id} ===\n")
            f.write(f"{text.strip()}\n")
            f.write("\n")
    
    print(f"Created: {output_filename} ({len(chunk)} segments, P{first_p}-P{last_p})")

print(f"\n✓ Successfully split {input_file} into {len(chunks)} files")
