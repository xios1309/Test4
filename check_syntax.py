#!/usr/bin/env python
"""Quick syntax check for pipeline_runner.py"""

import sys
from pathlib import Path

try:
    import ast
    with open('pipeline_runner.py', 'r', encoding='utf-8') as f:
        code = f.read()
    ast.parse(code)
    print("✓ Syntax is valid!")
    sys.exit(0)
except SyntaxError as e:
    print(f"✗ Syntax error: {e}")
    sys.exit(1)
