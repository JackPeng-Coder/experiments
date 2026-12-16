# -*- coding: utf-8 -*-
"""将数据文本中的公式/化学方程式自动识别并转换为 LaTeX（$...$），
再由 OMML 管线渲染为 Word 原生公式。"""
import re
import html
import latex2mathml.converter as latex2mathml
from lxml import etree

MML2OMML_XSL = r'C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL'
_xslt = None
_omml_cache = {}

SUBS = str.maketrans('₀₁₂₃₄₅₆₇₈₉₊₋ₙₓₖₘᵣₜₛₚᵢⱼ', '0123456789+-nxkmrtspij')
SUPS = str.maketrans('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻', '0123456789+-')

GREEK = {
    'α': r'\alpha ', 'β': r'\beta ', 'γ': r'\gamma ', 'δ': r'\delta ', 'ε': r'\varepsilon ',
    'ζ': r'\zeta ', 'η': r'\eta ', 'θ': r'\theta ', 'ι': r'\iota ', 'κ': r'\kappa ',
    'λ': r'\lambda ', 'μ': r'\mu ', 'ν': r'\nu ', 'ξ': r'\xi ', 'π': r'\pi ',
    'ρ': r'\rho ', 'σ': r'\sigma ', 'τ': r'\tau ', 'υ': r'\upsilon ', 'φ': r'\varphi ',
    'χ': r'\chi ', 'ψ': r'\psi ', 'ω': r'\omega ', 'Γ': r'\Gamma ', 'Δ': r'\Delta ',
    'Θ': r'\Theta ', 'Λ': r'\Lambda ', 'Ξ': r'\Xi ', 'Π': r'\Pi ', 'Σ': r'\Sigma ',
    'Φ': r'\Phi ', 'Ψ': r'\Psi ', 'Ω': r'\Omega ',
}

ELEMENTS = set('H He Li Be B C N O F Ne Na Mg Al Si P S Cl Ar K Ca Sc Ti V Cr Mn Fe Co Ni Cu Zn Ga Ge As Se Br Kr Rb Sr Y Zr Nb Mo Tc Ru Rh Pd Ag Cd In Sn Sb Te I Xe Cs Ba La Ce Pr Nd Pm Sm Eu Gd Tb Dy Ho Er Tm Yb Lu Hf Ta W Re Os Ir Pt Au Hg Tl Pb Bi Po At Rn Fr Ra Ac Th Pa U Np Pu Am Cm Bk Cf Es Fm Md No Lr'.split())
METALS = set('Li Na K Mg Ca Al Fe Cu Zn Ag Ba Mn Pb Co Ni Cr Sn Hg Pt Au'.split())

# 化学式侧（仅在括号内允许中文，如“浓”“胶体”“白”）
_PAREN = r'[\(（](?:[A-Za-z0-9₀-₉⁰-⁹¹²³⁺⁻·.]{1,10}|浓|稀|胶体|白|黄|黑|红褐|固|液|气)[\)）]'
_CHEM_CHAR = r'[A-Za-z0-9₀-₉⁰-⁹¹²³⁺⁻·.＋+＝=↑↓]'
CHEM_SIDE = rf'(?:{_CHEM_CHAR}|{_PAREN}|[ \t])+'

def _clean_side(s):
    s = s.strip(' \t＋+=＝')
    # 去掉行首的（1）/(1) 等题号
    s = re.sub(r'^\([0-9一二三四五六七八九十]{1,2}\)\s*', '', s)
    s = re.sub(r'^（[0-9一二三四五六七八九十]{1,2}）\s*', '', s)
    return s.strip()

def _has_chinese(s):
    return re.search(r'[\u4e00-\u9fff]', s) is not None

def _count_real_elements(s):
    # 去掉括号中的中文说明，再统计元素符号
    s2 = re.sub(r'[\(（][^()（）]{0,10}[\)）]', lambda m: '' if _has_chinese(m.group(0)) else m.group(0), s)
    toks = re.findall(r'[A-Z][a-z]?', s2)
    return sum(1 for t in toks if t in ELEMENTS), toks

CHEM_CORE = {'H', 'C', 'N', 'O', 'S', 'Cl', 'Na', 'K', 'Ca', 'Mg', 'Al', 'Fe', 'Cu', 'Zn', 'Ag', 'Ba', 'Mn', 'Br', 'Si', 'Li', 'Pb', 'Hg', 'Sn', 'Cr', 'Ni', 'Co', 'Au', 'Pt'}

def _core_tokens(s):
    toks = re.findall(r'[A-Z][a-z]?', s)
    return [t for t in toks if t in CHEM_CORE]

def is_chem_equation(lhs, rhs, arrow=None):
    s = lhs + rhs
    if arrow in ('⇌',):
        return True
    if '↑' in s or '↓' in s or '⇌' in s or '→' in s:
        return True
    # 离子/带电粒子：核心元素 + 电荷
    toks = _core_tokens(s)
    if re.search(r'[⁰-⁹]?[⁺⁻]', s) and toks:
        return True
    # 典型酸碱盐/有机物关键词
    for kw in ['NaOH', 'NaCl', 'HCl', 'H₂O', 'CO₂', 'NH₃', 'SO₂', 'H₂SO₄', 'HNO₃', 'Ca(OH)₂', 'Na₂CO₃', 'NaHCO₃', 'CuSO₄', 'FeCl₃', 'FeCl₂', 'KMnO₄', 'KSCN', 'AgCl', 'AgI', 'Ag₂S', 'BaSO₄', 'BaCl₂', 'Na₂O₂', 'Na₂S', 'H₂O₂', 'CH₄', 'C₂H₄', 'C₂H₂', 'CH₃', 'C₂H₅', 'CaC₂', 'CaCO₃', 'Na₂SO₄', 'Na₂S₂O₃', 'Na₂SO₃', 'NaNO₂', 'NaNO₃', 'CH₃COOH', 'CH₃CHO', 'Al(OH)₃', 'Al₂O₃', 'Fe(OH)', 'Fe₂O₃', 'Fe₃O₄', 'CuCl₂', 'CuO']:
        if kw in s:
            return True
    # 至少两个核心元素且带下标/数字（或核心元素分居两侧）
    if len(toks) >= 2:
        has_digit = bool(re.search(r'[₀-₉0-9]', s))
        if has_digit or (arrow == '→' and _core_tokens(lhs) and _core_tokens(rhs)):
            return True
    # 一个核心元素 + 明确下标 + 多元素
    if len(toks) >= 1 and re.search(r'[₀-₉]', s) and len(re.findall(r'[A-Z][a-z]?', s)) >= 3:
        return True
    return False

def _condition_tex(cond):
    cond = cond.strip()
    # 处理“Δ,xxx”“xxx,Δ”“xxx或Δ”等
    parts = re.split(r'[,，]', cond)
    parts = [p.strip() for p in parts if p.strip()]
    delta = False
    others = []
    for p in parts:
        if p in ('Δ', '△'):
            delta = True
        else:
            others.append(p)
    def tok_tex(t):
        t = t.replace('Δ', r'\Delta ').replace('△', r'\Delta ')
        # 混合：光照或Δ
        def repl(m):
            return r'\mathrm{' + m.group(0) + '}'
        if _has_chinese(t):
            # 将非中文片段保留
            t2 = t
            # 简单处理：“光照或Δ”
            t = re.sub(r'[\u4e00-\u9fff或、]+', lambda m: r'\mathrm{' + m.group(0) + '}', t)
            return t.strip()
        return r'\mathrm{' + t + '}' if len(t) > 1 else t
    if delta and others:
        above = ' '.join(tok_tex(x) for x in others)
        return r'\xrightarrow[\Delta]{' + above + '}'
    if delta:
        return r'\xrightarrow{\Delta}'
    above = ' '.join(tok_tex(x) for x in others)
    return r'\xrightarrow{' + above + '}'

def uni_to_tex(expr, chem=False):
    """把 Unicode 数学/化学式转换为 LaTeX 片段（不含 $）。"""
    s = expr.strip()
    if not s:
        return ''
    s = s.replace('（', '(').replace('）', ')').replace('，', ',').replace('；', ';')
    # 箭头/条件（以防通用文本里残留）
    s = s.replace('⇌', r'\rightleftharpoons ')
    s = s.replace('→', r'\rightarrow ')
    s = s.replace('↑', r'\uparrow ').replace('↓', r'\downarrow ')
    # 根号
    s = re.sub(r'√\(([^()]*)\)', r'\\sqrt{\1}', s)
    s = re.sub(r'√([A-Za-z0-9]+)', r'\\sqrt{\1}', s)
    # 常见分数符号
    s = s.replace('½', r'\frac{1}{2}').replace('¼', r'\frac{1}{4}').replace('¾', r'\frac{3}{4}')
    # 温度单位
    s = s.replace('℃', r'^{\circ}\mathrm{C}').replace('°', r'^{\circ}')
    s = s.replace('′', "'").replace('″', "''")
    # 上下标（连续串）
    def sub_repl(m):
        return '_{' + m.group(0).translate(SUBS) + '}'
    s = re.sub(r'[₀₁₂₃₄₅₆₇₈₉₊₋ₙₓₖₘᵣₜₛₚᵢⱼ]+', sub_repl, s)
    def sup_repl(m):
        return '^{' + m.group(0).translate(SUPS) + '}'
    s = re.sub(r'[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+', sup_repl, s)
    # 希腊字母
    for k, v in GREEK.items():
        s = s.replace(k, v)
    # 运算/关系符
    repl = {
        '＝': '=', '＋': '+', '－': '-', '−': '-', '×': r'\times ', '÷': r'\div ', '·': r'\cdot ',
        '∝': r'\propto ', '≈': r'\approx ', '≠': r'\neq ', '≤': r'\le ', '≥': r'\ge ',
        '＜': '<', '＞': '>', '∶': ':', '％': r'\%', '%': r'\%',
    }
    for k, v in repl.items():
        s = s.replace(k, v)
    # ASCII 数字下标/电荷（化学式、物理量符号）
    if chem:
        # 常见多原子离子整体处理
        for a, b in [('SO42-', r'SO_{4}^{2-}'), ('CO32-', r'CO_{3}^{2-}'), ('PO43-', r'PO_{4}^{3-}'), ('SO32-', r'SO_{3}^{2-}'),
                     ('NH4+', r'NH_{4}^{+}'), ('HCO3-', r'HCO_{3}^{-}'), ('NO3-', r'NO_{3}^{-}'), ('MnO4-', r'MnO_{4}^{-}'),
                     ('ClO-', r'ClO^{-}'), ('OH-', r'OH^{-}'), ('Fe(CN)63-', r'Fe(CN)_{6}^{3-}'), ('Fe(CN)64-', r'Fe(CN)_{6}^{4-}')]:
            s = s.replace(a, b)
        # 金属阳离子：Fe3+ -> Fe^{3+}
        s = re.sub(r'(?<![A-Za-z])(Fe|Cu|Al|Mg|Ca|Ba|Zn|Ag|Mn|Cr|Ni|Co|Pb|Sn|Hg|Pt|Au)([0-9])([+-])(?![A-Za-z0-9])', r'\1^{\2\3}', s)
        # 其余数字作为下标（如 FeCl3 -> FeCl_3, Al(OH)3 -> Al(OH)_3, H2O -> H_2O）
        s = re.sub(r'(?<=[A-Za-z\)])([0-9]+)', r'_{\1}', s)
        # 末尾电荷（H+、Cl-、NH_4+ 等）
        s = re.sub(r'(?<=[A-Za-z}\)])([+-])(?![A-Za-z0-9])', r'^{\1}', s)
    else:
        # 物理量符号：v0、T1、x2 等（不处理单位中的数字）
        s = re.sub(r'(?<![A-Za-z\\])([A-Za-z])([0-9])(?![A-Za-z0-9])', r'\1_{\2}', s)
    # 常见函数名
    s = re.sub(r'(?<![A-Za-z\\])(sin|cos|tan|ln|lg|log)(?=[A-Za-z\\\s]|$)', r'\\\1 ', s)
    # 常见多字母单位（一次性替换，避免嵌套 \mathrm）
    units = ['mol/L', 'kJ/mol', 'kJ', 'mL', 'kg', 'km', 'cm', 'mm', 'nm', 'kPa', 'Pa', 'Hz', 'min']
    s = re.sub(r'(?<![A-Za-z])(' + '|'.join(re.escape(u) for u in units) + r')(?![A-Za-z])', lambda m: r'\mathrm{' + m.group(1) + '}', s)
    # 去掉多余空格
    s = re.sub(r'[ \t]+', ' ', s).strip()
    if chem:
        return r'\mathrm{' + s + '}'
    return s

def _protect_all_dollars(text, store):
    """把文本中已有的 $...$ 片段替换为占位符，内容追加到 store，返回新文本与更新后的 store。"""
    def repl(m):
        store.append(m.group(1))
        return f'\ue000{len(store)-1}\ue001'
    return re.sub(r'\$([^$]+)\$', repl, text)

def _restore_all(text, store):
    def repl(m):
        return '$' + store[int(m.group(1))] + '$'
    return re.sub(r'\ue000(\d+)\ue001', repl, text)

def _wrap_condition_arrows(text):
    pat = re.compile(rf'(?P<lhs>{CHEM_SIDE})\s*—\s*(?P<cond>[^—→\n]{{1,14}}?)→\s*(?P<rhs>{CHEM_SIDE})')
    out = []; pos = 0
    for m in pat.finditer(text):
        lhs = _clean_side(m.group('lhs')); rhs = _clean_side(m.group('rhs')); cond = m.group('cond')
        if not lhs or not rhs:
            continue
        if not is_chem_equation(lhs, rhs, arrow='→'):
            if _count_real_elements(lhs + rhs)[0] < 1:
                continue
        tex = r'\mathrm{' + uni_to_tex(lhs, chem=False) + '}' + _condition_tex(cond) + r'\mathrm{' + uni_to_tex(rhs, chem=False) + '}'
        raw = m.group(0)
        # 精确定位裁剪后的左右边界
        s0, e0 = m.span()
        lstart = raw.find(m.group('lhs').strip())
        if lstart < 0: lstart = 0
        s = s0 + lstart
        ridx = raw.rfind(m.group('rhs').strip())
        e = s0 + ridx + len(m.group('rhs').strip()) if ridx >= 0 else e0
        out.append(text[pos:s]); out.append('$' + tex + '$'); pos = e
    out.append(text[pos:])
    return ''.join(out)

def _wrap_arrow_equations(text):
    pat = re.compile(rf'(?P<lhs>{CHEM_SIDE})\s*(?P<arrow>⇌|→)\s*(?P<rhs>{CHEM_SIDE})')
    out = []; pos = 0
    for m in pat.finditer(text):
        lhs = m.group('lhs'); rhs = m.group('rhs')
        lhs_c = _clean_side(lhs); rhs_c = _clean_side(rhs)
        if not lhs_c or not rhs_c:
            continue
        if not is_chem_equation(lhs_c, rhs_c, arrow=m.group('arrow')):
            continue
        s0, e0 = m.span()
        raw = m.group(0)
        ls = raw.find(lhs.strip()) if lhs.strip() else 0
        if ls < 0: ls = 0
        start = s0 + ls
        # 起始处去掉题号
        lead_cut = len(lhs) - len(lhs.lstrip(' \t'))
        # 计算 rhs 在原串中的结束位置
        ri = raw.rfind(rhs.strip())
        end = s0 + (ri + len(rhs.strip()) if ri >= 0 else len(raw))
        tex = r'\mathrm{' + uni_to_tex(lhs_c, chem=False) + '}' + (r'\rightleftharpoons ' if m.group('arrow') == '⇌' else r'\rightarrow ') + r'\mathrm{' + uni_to_tex(rhs_c, chem=False) + '}'
        out.append(text[pos:start]); out.append('$' + tex + '$'); pos = end
    out.append(text[pos:])
    return ''.join(out)

MATH_RUN = re.compile(r"[A-Za-z0-9α-ωΑ-ΩΔΦΓΘΛΞΠΣΥΨΩδλμπρσωθφψχ°′″½¼¾₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ₊₋⁰-⁹¹²³⁺⁻＋+－\-×÷·∝≈≠≤≥＜＞↑↓√/^_.,%|()\[\]{}∶: =＝]+")

def _wrap_eq_spans(text):
    out = []; pos = 0
    for m in MATH_RUN.finditer(text):
        run = m.group(0)
        if '=' not in run and '＝' not in run:
            continue
        lead = len(run) - len(run.lstrip(' .,'))
        trail = len(run) - len(run.rstrip(' .,'))
        s = m.start() + lead; e = m.end() - trail
        span = text[s:e]
        if '=' in span:
            lhs, rhs = span.split('=', 1)
        else:
            lhs, rhs = span.split('＝', 1)
        if not lhs.strip() or not rhs.strip():
            continue
        if not re.search(r'[A-Za-z0-9α-ωΑ-ΩΔλρπ√]', lhs):
            continue
        # 如果左侧是全角/半角序号或单个字母标识（如选项 A=... 不常见）
        chem = is_chem_equation(lhs, rhs, arrow='=')
        tex = uni_to_tex(span, chem=chem)
        if not tex:
            continue
        out.append(text[pos:s]); out.append('$' + tex + '$'); pos = e
    out.append(text[pos:])
    return ''.join(out)

def _wrap_blank_equations(text):
    pat = re.compile(r"(?<![A-Za-z0-9_])([A-Za-zΔλρπσωθφ][A-Za-z0-9₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ₊₋⁰-⁹¹²³⁺⁻()\[\]/·^{}]*?)=\s*(_{2,})")
    def repl(m):
        left = m.group(1)
        tex = uni_to_tex(left + '=', chem=False)
        return '$' + tex + '$' + ' ' + m.group(2)
    return pat.sub(repl, text)

def _wrap_comparisons(text):
    text = re.sub(r'(?<![A-Za-z])(ΔH|ΔU|ΔS|ΔG)\s*([<>])\s*(0)(?![0-9])', lambda m: '$' + uni_to_tex(m.group(1)) + m.group(2) + m.group(3) + '$', text)
    return text

def texify(text):
    if not text or '$' in text:
        return text
    store = []
    text = _protect_all_dollars(text, store)
    # 保护填空横线，避免被等号公式吞并
    blanks = []
    def brepl(m):
        blanks.append(m.group(0))
        return f'\ue100{len(blanks)-1}\ue101'
    text = re.sub(r'_{2,}', brepl, text)
    text = _wrap_condition_arrows(text)
    text = _protect_all_dollars(text, store)
    text = _wrap_arrow_equations(text)
    text = _protect_all_dollars(text, store)
    text = _wrap_eq_spans(text)
    text = _protect_all_dollars(text, store)
    text = _wrap_comparisons(text)
    text = _protect_all_dollars(text, store)
    # 恢复填空线
    def brestore(m):
        return blanks[int(m.group(1))]
    text = re.sub(r'\ue100(\d+)\ue101', brestore, text)
    # 对“变量=横线”做局部渲染
    parts = re.split(r'(\$[^$]+\$)', text)
    for i in range(0, len(parts), 2):
        parts[i] = _wrap_blank_equations(parts[i])
    text = ''.join(parts)
    text = _restore_all(text, store)
    return text

# 纯文本中的常见 ASCII 化学式/离子 → Unicode 上下标（仅处理非公式片段，改善行内排版）
_INLINE_CHEM = {
    'K3[Fe(CN)6]': 'K₃[Fe(CN)₆]', '[Cu(NH3)4]2+': '[Cu(NH₃)₄]²⁺', '[Ag(NH3)2]+': '[Ag(NH₃)₂]⁺', '[Al(OH)4]-': '[Al(OH)₄]⁻',
    'CH3COOCH2CH3': 'CH₃COOCH₂CH₃', 'CH3COOC2H5': 'CH₃COOC₂H₅', 'CH3COONH4': 'CH₃COONH₄', 'CH3CONH2': 'CH₃CONH₂',
    'CH3COOH': 'CH₃COOH', 'CH3CHO': 'CH₃CHO', 'CH3CH2OH': 'CH₃CH₂OH', 'CH3CH2ONa': 'CH₃CH₂ONa', 'CH3CH2Br': 'CH₃CH₂Br',
    'CH3CH2OCH2CH3': 'CH₃CH₂OCH₂CH₃', 'CH3COOCH3': 'CH₃COOCH₃', 'CH2=CH2': 'CH₂=CH₂', 'CH2=CH-CH=CH2': 'CH₂=CH—CH=CH₂',
    'C6H12O6': 'C₆H₁₂O₆', 'C6H10O5': 'C₆H₁₀O₅', 'C3H6O3': 'C₃H₆O₃', 'CO(NH2)2': 'CO(NH₂)₂', 'Fe(OH)3': 'Fe(OH)₃',
    'Al(OH)3': 'Al(OH)₃', 'Mg(OH)2': 'Mg(OH)₂', 'Cu(OH)2': 'Cu(OH)₂', 'Ca(OH)2': 'Ca(OH)₂', 'Ba(OH)2': 'Ba(OH)₂',
    'Fe2(SO4)3': 'Fe₂(SO₄)₃', 'Al2(SO4)3': 'Al₂(SO₄)₃', '(NH4)2SO4': '(NH₄)₂SO₄', 'NH4HCO3': 'NH₄HCO₃', 'NH4Cl': 'NH₄Cl',
    'Na[Al(OH)4]': 'Na[Al(OH)₄]', 'Ca(ClO)2': 'Ca(ClO)₂', 'Ca(ClO)2': 'Ca(ClO)₂', 'Na2S2O3': 'Na₂S₂O₃', 'Na2CO3': 'Na₂CO₃',
    'NaHCO3': 'NaHCO₃', 'Na2SO4': 'Na₂SO₄', 'Na2SO3': 'Na₂SO₃', 'Na2O2': 'Na₂O₂', 'Na2S': 'Na₂S', 'NaNO3': 'NaNO₃', 'NaNO2': 'NaNO₂',
    'NaClO': 'NaClO', 'Na2SiO3': 'Na₂SiO₃', 'K2Cr2O7': 'K₂Cr₂O₇', 'KMnO4': 'KMnO₄', 'KSCN': 'KSCN', 'CaCO3': 'CaCO₃',
    'CaC2': 'CaC₂', 'CaCl2': 'CaCl₂', 'MgCl2': 'MgCl₂', 'AlCl3': 'AlCl₃', 'FeCl3': 'FeCl₃', 'FeCl2': 'FeCl₂', 'CuCl2': 'CuCl₂',
    'CuSO4': 'CuSO₄', 'FeSO4': 'FeSO₄', 'Fe2O3': 'Fe₂O₃', 'Fe3O4': 'Fe₃O₄', 'Al2O3': 'Al₂O₃', 'BaCl2': 'BaCl₂', 'BaSO4': 'BaSO₄',
    'BaCO3': 'BaCO₃', 'AgNO3': 'AgNO₃', 'Ag2S': 'Ag₂S', 'Ag2SO4': 'Ag₂SO₄', 'H2SO4': 'H₂SO₄', 'HNO3': 'HNO₃', 'H2O2': 'H₂O₂',
    'H2O': 'H₂O', 'H2S': 'H₂S', 'CO2': 'CO₂', 'CO': 'CO', 'SO2': 'SO₂', 'SO3': 'SO₃', 'NH3': 'NH₃', 'NO2': 'NO₂', 'N2O4': 'N₂O₄',
    'NH4+': 'NH₄⁺', 'Fe3+': 'Fe³⁺', 'Fe2+': 'Fe²⁺', 'Cu2+': 'Cu²⁺', 'Al3+': 'Al³⁺', 'Mg2+': 'Mg²⁺', 'Ca2+': 'Ca²⁺', 'Ba2+': 'Ba²⁺',
    'Ag+': 'Ag⁺', 'Na+': 'Na⁺', 'K+': 'K⁺', 'H+': 'H⁺', 'Cl-': 'Cl⁻', 'Br-': 'Br⁻', 'I-': 'I⁻', 'OH-': 'OH⁻', 'NO3-': 'NO₃⁻',
    'SO42-': 'SO₄²⁻', 'CO32-': 'CO₃²⁻', 'HCO3-': 'HCO₃⁻', 'SO32-': 'SO₃²⁻', 'MnO4-': 'MnO₄⁻', 'ClO-': 'ClO⁻', 'CH3COO-': 'CH₃COO⁻',
    'CH3OH': 'CH₃OH', 'C2H5OH': 'C₂H₅OH', 'C2H4': 'C₂H₄', 'C2H2': 'C₂H₂', 'CH4': 'CH₄', 'CH2BrCH2Br': 'CH₂BrCH₂Br',
    'CH3Cl': 'CH₃Cl', 'CH2Cl2': 'CH₂Cl₂', 'CHCl3': 'CHCl₃', 'CCl4': 'CCl₄', 'Cu(OH)2': 'Cu(OH)₂', 'Fe(OH)2': 'Fe(OH)₂',
    'Fe(OH)3': 'Fe(OH)₃', 'Mg(OH)2': 'Mg(OH)₂', 'Al(OH)3': 'Al(OH)₃', 'Ca(OH)2': 'Ca(OH)₂',
    'CO2-3': 'CO₃²⁻', 'SO2-4': 'SO₄²⁻', 'PO3-4': 'PO₄³⁻', 'NH+4': 'NH₄⁺',
}
_INLINE_KEYS = sorted(_INLINE_CHEM.keys(), key=len, reverse=True)
_INLINE_RE = re.compile('|'.join(re.escape(k) for k in _INLINE_KEYS))
def normalize_inline_chem(text):
    if not text:
        return text
    return _INLINE_RE.sub(lambda m: _INLINE_CHEM[m.group(0)], text)

# ---------------- OMML ----------------

def _get_xslt():
    global _xslt
    if _xslt is None:
        _xslt = etree.XSLT(etree.parse(MML2OMML_XSL))
    return _xslt

def latex_to_omml_xml(latex):
    """LaTeX -> OMML XML 字符串（m:oMath）。"""
    if latex in _omml_cache:
        return _omml_cache[latex]
    ml = latex2mathml.convert(latex, display='inline')
    root = etree.fromstring(ml.encode('utf-8'))
    omml_tree = _get_xslt()(root)
    root_o = omml_tree.getroot()
    # 若返回的是 m:oMathPara 等，找到其中的 m:oMath
    if root_o.tag.endswith('oMathPara'):
        maths = root_o.findall('{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath')
        root_o = maths[0] if maths else root_o
    xml = etree.tostring(root_o, encoding='unicode')
    _omml_cache[latex] = xml
    return xml

if __name__ == '__main__':
    samples = [
        '利用打点计时器记录小车运动的时间和位移；由纸带上相邻相等时间T内的位移求各计数点的瞬时速度：vₙ＝(xₙ＋xₙ₊₁)/(2T)。',
        'FeCl₃饱和溶液滴入沸水中，Fe³⁺水解生成Fe(OH)₃胶体：FeCl₃＋3H₂O —Δ→ Fe(OH)₃(胶体)＋3HCl。',
        'Cl₂与水：Cl₂＋H₂O⇌HCl＋HClO；HClO弱酸性、强氧化性、漂白性、不稳定性（2HClO—光照→2HCl＋O₂↑）。',
        '浓硫酸具有吸水性、脱水性和强氧化性：Cu＋2H₂SO₄(浓)—Δ→CuSO₄＋SO₂↑＋2H₂O；常温下使Fe、Al钝化。',
        '酯化反应：CH₃COOH＋CH₃CH₂OH—Δ,浓硫酸→CH₃COOCH₂CH₃＋H₂O（可逆，酸脱羟基、醇脱氢）。',
        '铝热反应（2Al＋Fe₂O₃—高温→2Fe＋Al₂O₃）是放热反应，可用于焊接钢轨、冶炼难熔金属。',
        '在恒温恒容下发生反应2NO₂(g)⇌N₂O₄(g) ΔH<0。',
        '向2 L恒温恒容密闭容器中充入2.0 mol SO₂和1.0 mol O₂，发生反应2SO₂(g)+O₂(g)⇌2SO₃(g) ΔH<0。',
        '（1）2NH₄Cl+Ca(OH)₂—Δ→CaCl₂+2NH₃↑+2H₂O　（2）向下排空气；防止NH₃与空气对流',
        '反应为CaC₂+2H₂O→Ca(OH)₂+C₂H₂↑；饱和食盐水',
        'T=____s；v0=____m/s；E=____V',
        '红眼雌×白眼雄→F₁全红眼→F₂红眼∶白眼＝3∶1，白眼仅出现在雄蝇',
        '2Fe³⁺ + Cu＝2Fe²⁺ + Cu²⁺；注意废液处理与环保。',
    ]
    for t in samples:
        print('IN :', t)
        print('OUT:', texify(t))
        print()
