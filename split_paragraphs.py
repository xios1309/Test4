"""
Split C1_paragraphs_1-672.txt into 10 equal files.
"""

from pathlib import Path

# Read the file
input_file = 'C1_paragraphs_1-672.txt'
with open(input_file, 'r', encoding='utf-8') as f:
    lines = f.readlines()

total_lines = len(lines)
chunk_size = total_lines // 10
remainder = total_lines % 10

print(f"Total lines: {total_lines}")
print(f"Lines per chunk: {chunk_size}")
print(f"Remainder: {remainder}\n")

# Split into 10 files
start_idx = 0
for chunk_num in range(1, 11):
    end_idx = start_idx + chunk_size
    
    # Distribute remainder lines to first few chunks
    if chunk_num <= remainder:
        end_idx += 1
    
    chunk_lines = lines[start_idx:end_idx]
    
    # Extract paragraph numbers from first and last line
    first_para = chunk_lines[0].split('[')[1].split(']')[0] if '[' in chunk_lines[0] else '?'
    last_para = chunk_lines[-1].split('[')[1].split(']')[0] if '[' in chunk_lines[-1] else '?'
    
    # Create output filename
    output_file = f"C1_part_{chunk_num:02d}_paragraphs_{first_para}-{last_para}.txt"
    
    # Write chunk
    with open(output_file, 'w', encoding='utf-8') as f:
        f.writelines(chunk_lines)
    
    print(f"Created: {output_file} ({len(chunk_lines)} lines)")
    
    start_idx = end_idx

print(f"\n✓ Successfully split into 10 files")
