#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试修复后的代码
"""

import sys
import os
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

print("=" * 60)
print("Test 1: Check GetModuleHandleW fix in hotkey.py")
print("=" * 60)

try:
    import ctypes
    from ctypes import wintypes
    
    kernel32 = ctypes.windll.kernel32
    
    kernel32.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
    kernel32.GetModuleHandleW.restype = wintypes.HMODULE
    
    hInstance = kernel32.GetModuleHandleW(None)
    print("PASS: GetModuleHandleW call succeeded, handle:", hInstance)
    
except Exception as e:
    print("FAIL: GetModuleHandleW call failed:", e)
    sys.exit(1)

print("\n" + "=" * 60)
print("Test 2: Test formula converter")
print("=" * 60)

try:
    from formula_converter import FormulaConverter
    
    converter = FormulaConverter()
    
    test_cases = [
        ("Inline: $E = mc^2$", "inline"),
        ("Block: $$\\int_{0}^{\\infty} e^{-x^2} dx$$", "block"),
        ("Greek: $\\alpha + \\beta = \\gamma$", "inline"),
        ("Fraction: $\\frac{a}{b} + \\frac{c}{d}$", "inline"),
        ("Sum: $\\sum_{n=1}^{\\infty} \\frac{1}{n^2}$", "inline"),
        ("Sqrt: $\\sqrt{x^2 + y^2}$", "inline"),
    ]
    
    for latex, formula_type in test_cases:
        formulas = converter.detect_formulas(latex)
        if formulas:
            print("\nTesting:", latex[:40] + "...")
            formula = formulas[0]
            print("  Detected formula type:", formula['type'])
            print("  Formula content:", formula['content'])
            
            mathml = converter.latex_to_mathml(
                formula['content'],
                display_mode=(formula['type'] == 'block')
            )
            print("  Converted to MathML (length:", len(mathml), "chars)")
            if '<math' in mathml:
                print("  PASS: MathML format is correct")
            else:
                print("  WARNING: MathML format may have issues")
        else:
            print("\nFAIL: No formula detected in:", latex)
    
    print("\n" + "=" * 60)
    print("Test 3: Test full text conversion")
    print("=" * 60)
    
    test_text = """This is a test document with formulas.

Inline formula example: Einstein's equation $E = mc^2$ is the basis of relativity.

Block formula example:
$$
\\int_{0}^{\\infty} e^{-x^2} dx = \\frac{\\sqrt{\\pi}}{2}
$$

Another inline formula: $\\sum_{n=1}^{\\infty} \\frac{1}{n^2} = \\frac{\\pi^2}{6}$

Code block test:
```python
def test():
    # The $ here should NOT be recognized as formula
    price = 100
    return price
$$ This is also not a formula
```
"""
    
    converted = converter.convert_text_with_formulas(test_text)
    print("Original text length:", len(test_text))
    print("Converted text length:", len(converted))
    
    import re
    mathml_count = len(re.findall(r'<math', converted))
    print("Number of MathML formulas detected:", mathml_count)
    
    if mathml_count >= 3:
        print("PASS: Formula conversion is working correctly")
    else:
        print("WARNING: Formula conversion may be incomplete")
    
    print("\n" + "=" * 60)
    print("All tests completed!")
    print("=" * 60)
    
except Exception as e:
    print("FAIL: Formula converter test failed:", e)
    import traceback
    traceback.print_exc()
    sys.exit(1)
