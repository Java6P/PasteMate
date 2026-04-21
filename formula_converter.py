#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
公式转换器
将LaTeX公式转换为Word/WPS可识别的格式（MathML或Office兼容格式）
"""

import re
import logging
import html


class FormulaConverter:
    """LaTeX公式转换器类"""
    
    def __init__(self):
        """初始化公式转换器"""
        self._init_latex_to_mathml_mappings()
        
    def _init_latex_to_mathml_mappings(self):
        """初始化LaTeX到MathML的映射表"""
        self.greek_letters = {
            'alpha': 'α', 'beta': 'β', 'gamma': 'γ', 'delta': 'δ',
            'epsilon': 'ε', 'zeta': 'ζ', 'eta': 'η', 'theta': 'θ',
            'iota': 'ι', 'kappa': 'κ', 'lambda': 'λ', 'mu': 'μ',
            'nu': 'ν', 'xi': 'ξ', 'pi': 'π', 'rho': 'ρ',
            'sigma': 'σ', 'tau': 'τ', 'upsilon': 'υ', 'phi': 'φ',
            'chi': 'χ', 'psi': 'ψ', 'omega': 'ω',
            'Gamma': 'Γ', 'Delta': 'Δ', 'Theta': 'Θ', 'Lambda': 'Λ',
            'Xi': 'Ξ', 'Pi': 'Π', 'Sigma': 'Σ', 'Phi': 'Φ',
            'Psi': 'Ψ', 'Omega': 'Ω',
        }
        
        self.operators = {
            'times': '×', 'div': '÷', 'pm': '±', 'mp': '∓',
            'cdot': '·', 'circ': '∘', 'oplus': '⊕', 'otimes': '⊗',
            'leq': '≤', 'geq': '≥', 'neq': '≠', 'approx': '≈',
            'equiv': '≡', 'propto': '∝', 'sim': '∼', 'simeq': '≃',
            'in': '∈', 'notin': '∉', 'subset': '⊂', 'supset': '⊃',
            'subseteq': '⊆', 'supseteq': '⊇', 'cup': '∪', 'cap': '∩',
            'wedge': '∧', 'vee': '∨', 'neg': '¬', 'forall': '∀',
            'exists': '∃', 'infty': '∞', 'partial': '∂', 'nabla': '∇',
            'sum': '∑', 'prod': '∏', 'int': '∫', 'oint': '∮',
            'sqrt': '√', 'pm': '±', 'mp': '∓', 'cdot': '·',
            'langle': '⟨', 'rangle': '⟩', 'lfloor': '⌊', 'rfloor': '⌋',
            'lceil': '⌈', 'rceil': '⌉', '|': '|', '\\|': '∥',
        }
        
        self.functions = [
            'sin', 'cos', 'tan', 'cot', 'sec', 'csc',
            'sinh', 'cosh', 'tanh', 'coth',
            'arcsin', 'arccos', 'arctan', 'arcsec', 'arccsc',
            'log', 'ln', 'lg', 'exp',
            'lim', 'liminf', 'limsup',
            'sup', 'inf', 'max', 'min',
            'det', 'gcd', 'lcm', 'mod',
        ]
        
    def detect_formulas(self, text):
        """
        检测文本中的LaTeX公式
        
        Args:
            text: 输入文本
            
        Returns:
            包含公式位置和类型的列表
        """
        formulas = []
        
        block_pattern = re.compile(r'\$\$([\s\S]+?)\$\$')
        for match in block_pattern.finditer(text):
            formulas.append({
                'start': match.start(),
                'end': match.end(),
                'content': match.group(1).strip(),
                'type': 'block',
                'original': match.group(0)
            })
        
        inline_pattern = re.compile(r'(?<!\$)\$([^$\n]+?)\$(?!\$)')
        for match in inline_pattern.finditer(text):
            formulas.append({
                'start': match.start(),
                'end': match.end(),
                'content': match.group(1).strip(),
                'type': 'inline',
                'original': match.group(0)
            })
        
        bracket_block_pattern = re.compile(r'\\\[([\s\S]+?)\\\]')
        for match in bracket_block_pattern.finditer(text):
            formulas.append({
                'start': match.start(),
                'end': match.end(),
                'content': match.group(1).strip(),
                'type': 'block',
                'original': match.group(0)
            })
        
        bracket_inline_pattern = re.compile(r'\\\((.+?)\\\)')
        for match in bracket_inline_pattern.finditer(text):
            formulas.append({
                'start': match.start(),
                'end': match.end(),
                'content': match.group(1).strip(),
                'type': 'inline',
                'original': match.group(0)
            })
        
        formulas.sort(key=lambda x: x['start'])
        return formulas
    
    def latex_to_mathml(self, latex_content, display_mode=False):
        """
        将LaTeX公式转换为MathML格式
        
        Args:
            latex_content: LaTeX公式内容
            display_mode: 是否为显示模式（块级公式）
            
        Returns:
            MathML格式的字符串
        """
        try:
            mathml = self._parse_latex_to_mathml(latex_content, display_mode)
            return mathml
        except Exception as e:
            logging.error(f"Error converting LaTeX to MathML: {e}")
            return self._fallback_conversion(latex_content, display_mode)
    
    def _parse_latex_to_mathml(self, latex, display_mode):
        """
        解析LaTeX并生成MathML
        
        Args:
            latex: LaTeX公式内容
            display_mode: 是否为显示模式
            
        Returns:
            MathML字符串
        """
        latex = latex.strip()
        
        display = 'block' if display_mode else 'inline'
        
        parts = self._tokenize_latex(latex)
        mathml_content = self._tokens_to_mathml(parts)
        
        mathml = f'''<math xmlns="http://www.w3.org/1998/Math/MathML" display="{display}">
{mathml_content}
</math>'''
        
        return mathml
    
    def _tokenize_latex(self, latex):
        """
        将LaTeX公式分解为token
        
        Args:
            latex: LaTeX公式内容
            
        Returns:
            token列表
        """
        latex = re.sub(r'\s+', ' ', latex)
        latex = latex.strip()
        
        tokens = []
        i = 0
        n = len(latex)
        
        while i < n:
            if latex[i] == '\\':
                if i + 1 < n:
                    if latex[i + 1].isalpha():
                        j = i + 1
                        while j < n and latex[j].isalpha():
                            j += 1
                        cmd = latex[i:j]
                        tokens.append(('command', cmd))
                        i = j
                    else:
                        tokens.append(('symbol', latex[i:i + 2]))
                        i += 2
                else:
                    i += 1
            elif latex[i] == '^':
                tokens.append(('superscript', '^'))
                i += 1
            elif latex[i] == '_':
                tokens.append(('subscript', '_'))
                i += 1
            elif latex[i] == '{':
                tokens.append(('lbrace', '{'))
                i += 1
            elif latex[i] == '}':
                tokens.append(('rbrace', '}'))
                i += 1
            elif latex[i] == '[':
                tokens.append(('lbracket', '['))
                i += 1
            elif latex[i] == ']':
                tokens.append(('rbracket', ']'))
                i += 1
            elif latex[i] == '(':
                tokens.append(('lparen', '('))
                i += 1
            elif latex[i] == ')':
                tokens.append(('rparen', ')'))
                i += 1
            elif latex[i] == '&':
                tokens.append(('align', '&'))
                i += 1
            elif latex[i:i + 2] == '\\\\':
                tokens.append(('newline', '\\\\'))
                i += 2
            elif latex[i].isspace():
                j = i
                while j < n and latex[j].isspace():
                    j += 1
                tokens.append(('whitespace', latex[i:j]))
                i = j
            else:
                j = i
                while j < n and not self._is_special_char(latex[j]):
                    j += 1
                if j > i:
                    tokens.append(('text', latex[i:j]))
                i = j
        
        return tokens
    
    def _is_special_char(self, c):
        """检查字符是否为LaTeX特殊字符"""
        return c in '\\^_{}[]()&%$'
    
    def _tokens_to_mathml(self, tokens):
        """
        将token列表转换为MathML内容
        
        Args:
            tokens: token列表
            
        Returns:
            MathML内容字符串
        """
        result_parts = []
        i = 0
        n = len(tokens)
        
        while i < n:
            token_type, token_value = tokens[i]
            
            if token_type == 'command':
                mathml = self._handle_command(tokens, i)
                if mathml:
                    result_parts.append(mathml['content'])
                    i = mathml['next_index']
                else:
                    i += 1
            elif token_type == 'superscript':
                if i + 1 < n:
                    base = result_parts.pop() if result_parts else '<mi>x</mi>'
                    super_info = self._get_script_content(tokens, i + 1)
                    result_parts.append(f'<msup>{base}{super_info["content"]}</msup>')
                    i = super_info['next_index']
                else:
                    i += 1
            elif token_type == 'subscript':
                if i + 1 < n:
                    base = result_parts.pop() if result_parts else '<mi>x</mi>'
                    sub_info = self._get_script_content(tokens, i + 1)
                    result_parts.append(f'<msub>{base}{sub_info["content"]}</msub>')
                    i = sub_info['next_index']
                else:
                    i += 1
            elif token_type == 'text':
                for char in token_value:
                    if char.isalpha():
                        result_parts.append(f'<mi>{html.escape(char)}</mi>')
                    elif char.isdigit():
                        result_parts.append(f'<mn>{html.escape(char)}</mn>')
                    else:
                        result_parts.append(f'<mo>{html.escape(char)}</mo>')
                i += 1
            elif token_type == 'symbol':
                result_parts.append(f'<mo>{html.escape(token_value[1])}</mo>')
                i += 1
            elif token_type == 'lparen':
                result_parts.append('<mo>(</mo>')
                i += 1
            elif token_type == 'rparen':
                result_parts.append('<mo>)</mo>')
                i += 1
            elif token_type == 'lbracket':
                result_parts.append('<mo>[</mo>')
                i += 1
            elif token_type == 'rbracket':
                result_parts.append('<mo>]</mo>')
                i += 1
            elif token_type == 'align':
                result_parts.append('<mo>&nbsp;</mo>')
                i += 1
            elif token_type == 'newline':
                i += 1
            else:
                i += 1
        
        return '\n'.join(result_parts)
    
    def _handle_command(self, tokens, index):
        """
        处理LaTeX命令
        
        Args:
            tokens: token列表
            index: 当前索引
            
        Returns:
            包含处理结果和下一个索引的字典
        """
        if index >= len(tokens):
            return None
        
        token_type, cmd = tokens[index]
        if token_type != 'command':
            return None
        
        cmd_name = cmd[1:]
        
        if cmd_name in self.greek_letters:
            return {
                'content': f'<mi>{self.greek_letters[cmd_name]}</mi>',
                'next_index': index + 1
            }
        
        if cmd_name in self.operators:
            return {
                'content': f'<mo>{self.operators[cmd_name]}</mo>',
                'next_index': index + 1
            }
        
        if cmd_name in self.functions:
            return {
                'content': f'<mi mathvariant="normal">{cmd_name}</mi>',
                'next_index': index + 1
            }
        
        if cmd_name == 'frac':
            return self._handle_frac(tokens, index)
        
        if cmd_name == 'sqrt':
            return self._handle_sqrt(tokens, index)
        
        if cmd_name in ['sum', 'prod', 'int', 'lim']:
            return self._handle_large_op(tokens, index, cmd_name)
        
        if cmd_name == 'mathbf':
            return self._handle_font_command(tokens, index, 'bold')
        
        if cmd_name == 'mathit':
            return self._handle_font_command(tokens, index, 'italic')
        
        if cmd_name == 'mathcal':
            return self._handle_font_command(tokens, index, 'script')
        
        if cmd_name in ['left', 'right']:
            return self._handle_left_right(tokens, index)
        
        return {
            'content': f'<mi>{html.escape(cmd_name)}</mi>',
            'next_index': index + 1
        }
    
    def _handle_frac(self, tokens, index):
        """处理\\frac命令"""
        if index + 3 >= len(tokens):
            return None
        
        num_info = self._get_brace_content(tokens, index + 1)
        if not num_info:
            return None
        
        den_info = self._get_brace_content(tokens, num_info['next_index'])
        if not den_info:
            return None
        
        return {
            'content': f'<mfrac>{num_info["content"]}{den_info["content"]}</mfrac>',
            'next_index': den_info['next_index']
        }
    
    def _handle_sqrt(self, tokens, index):
        """处理\\sqrt命令"""
        if index + 1 >= len(tokens):
            return None
        
        next_idx = index + 1
        degree = None
        
        if next_idx < len(tokens) and tokens[next_idx][0] == 'lbracket':
            degree_info = self._get_bracket_content(tokens, next_idx)
            if degree_info:
                degree = degree_info['content']
                next_idx = degree_info['next_index']
        
        content_info = self._get_brace_content(tokens, next_idx)
        if not content_info:
            return None
        
        if degree:
            return {
                'content': f'<mroot>{content_info["content"]}{degree}</mroot>',
                'next_index': content_info['next_index']
            }
        else:
            return {
                'content': f'<msqrt>{content_info["content"]}</msqrt>',
                'next_index': content_info['next_index']
            }
    
    def _handle_large_op(self, tokens, index, op_name):
        """处理大型运算符（sum, prod, int, lim等）"""
        op_symbols = {
            'sum': '∑',
            'prod': '∏',
            'int': '∫',
            'lim': 'lim'
        }
        
        content = f'<mo>{op_symbols.get(op_name, op_name)}</mo>'
        next_idx = index + 1
        
        if next_idx < len(tokens):
            if tokens[next_idx][0] == 'subscript':
                sub_info = self._get_script_content(tokens, next_idx + 1)
                if sub_info:
                    content = f'<munder>{content}{sub_info["content"]}</munder>'
                    next_idx = sub_info['next_index']
            
            if next_idx < len(tokens) and tokens[next_idx][0] == 'superscript':
                super_info = self._get_script_content(tokens, next_idx + 1)
                if super_info:
                    if '<munder>' in content:
                        content = content.replace('<munder>', '<munderover>').replace('</munder>', f'{super_info["content"]}</munderover>')
                    else:
                        content = f'<mover>{content}{super_info["content"]}</mover>'
                    next_idx = super_info['next_index']
        
        return {
            'content': content,
            'next_index': next_idx
        }
    
    def _handle_font_command(self, tokens, index, font_style):
        """处理字体命令（\\mathbf, \\mathit等）"""
        if index + 2 >= len(tokens):
            return None
        
        content_info = self._get_brace_content(tokens, index + 1)
        if not content_info:
            return None
        
        mathvariant = {
            'bold': 'bold',
            'italic': 'italic',
            'script': 'script'
        }.get(font_style, 'normal')
        
        return {
            'content': f'<mstyle mathvariant="{mathvariant}">{content_info["content"]}</mstyle>',
            'next_index': content_info['next_index']
        }
    
    def _handle_left_right(self, tokens, index):
        """处理\\left和\\right命令"""
        if index + 1 >= len(tokens):
            return None
        
        token_type, token_value = tokens[index]
        cmd_name = token_value[1:]
        
        next_idx = index + 1
        if next_idx < len(tokens):
            next_type, next_value = tokens[next_idx]
            if next_type == 'symbol':
                delimiter = next_value[1]
                if delimiter == '.':
                    return {
                        'content': '',
                        'next_index': next_idx + 1
                    }
                return {
                    'content': f'<mo stretchy="true">{html.escape(delimiter)}</mo>',
                    'next_index': next_idx + 1
                }
            elif next_value in ['(', ')', '[', ']', '{', '}']:
                return {
                    'content': f'<mo stretchy="true">{html.escape(next_value)}</mo>',
                    'next_index': next_idx + 1
                }
        
        return {
            'content': '',
            'next_index': index + 1
        }
    
    def _get_brace_content(self, tokens, index):
        """获取花括号{}内的内容"""
        if index >= len(tokens) or tokens[index][0] != 'lbrace':
            return None
        
        content_parts = []
        brace_count = 1
        i = index + 1
        
        while i < len(tokens) and brace_count > 0:
            token_type, token_value = tokens[i]
            if token_type == 'lbrace':
                brace_count += 1
                content_parts.append(('lbrace', '{'))
            elif token_type == 'rbrace':
                brace_count -= 1
                if brace_count > 0:
                    content_parts.append(('rbrace', '}'))
            else:
                content_parts.append(tokens[i])
            i += 1
        
        content = self._tokens_to_mathml(content_parts)
        return {
            'content': content,
            'next_index': i
        }
    
    def _get_bracket_content(self, tokens, index):
        """获取方括号[]内的内容"""
        if index >= len(tokens) or tokens[index][0] != 'lbracket':
            return None
        
        content_parts = []
        bracket_count = 1
        i = index + 1
        
        while i < len(tokens) and bracket_count > 0:
            token_type, token_value = tokens[i]
            if token_type == 'lbracket':
                bracket_count += 1
                content_parts.append(('lbracket', '['))
            elif token_type == 'rbracket':
                bracket_count -= 1
                if bracket_count > 0:
                    content_parts.append(('rbracket', ']'))
            else:
                content_parts.append(tokens[i])
            i += 1
        
        content = self._tokens_to_mathml(content_parts)
        return {
            'content': content,
            'next_index': i
        }
    
    def _get_script_content(self, tokens, index):
        """获取上标或下标内容"""
        if index >= len(tokens):
            return None
        
        token_type, token_value = tokens[index]
        if token_type == 'lbrace':
            return self._get_brace_content(tokens, index)
        else:
            content = self._tokens_to_mathml([tokens[index]])
            return {
                'content': content,
                'next_index': index + 1
            }
    
    def _fallback_conversion(self, latex_content, display_mode):
        """
        回退转换方案：使用Word兼容的格式
        
        Args:
            latex_content: LaTeX公式内容
            display_mode: 是否为显示模式
            
        Returns:
            兼容格式的HTML
        """
        display = 'block' if display_mode else 'inline'
        
        return f'''<math xmlns="http://www.w3.org/1998/Math/MathML" display="{display}">
  <mtext class="latex-formula">{html.escape(latex_content)}</mtext>
</math>'''
    
    def convert_text_with_formulas(self, text):
        """
        转换文本中的所有公式
        
        Args:
            text: 包含LaTeX公式的文本
            
        Returns:
            转换后的文本（公式已替换为MathML）
        """
        formulas = self.detect_formulas(text)
        
        if not formulas:
            return text
        
        result = []
        last_end = 0
        
        for formula in formulas:
            result.append(text[last_end:formula['start']])
            
            mathml = self.latex_to_mathml(
                formula['content'], 
                display_mode=(formula['type'] == 'block')
            )
            
            if formula['type'] == 'block':
                result.append(f'\n<div class="formula-block" style="text-align: center; margin: 10px 0;">\n{mathml}\n</div>\n')
            else:
                result.append(f'<span class="formula-inline">{mathml}</span>')
            
            last_end = formula['end']
        
        result.append(text[last_end:])
        
        return ''.join(result)
    
    def convert_formulas_to_office_format(self, text):
        """
        将公式转换为Office兼容的格式
        
        Args:
            text: 包含LaTeX公式的文本
            
        Returns:
            转换后的文本，使用Office兼容的公式格式
        """
        formulas = self.detect_formulas(text)
        
        if not formulas:
            return text
        
        result = []
        last_end = 0
        
        for formula in formulas:
            result.append(text[last_end:formula['start']])
            
            latex_content = formula['content']
            
            if formula['type'] == 'block':
                result.append(f'\n[EQN:{latex_content}]\n')
            else:
                result.append(f'[EQN-INLINE:{latex_content}]')
            
            last_end = formula['end']
        
        result.append(text[last_end:])
        
        return ''.join(result)
