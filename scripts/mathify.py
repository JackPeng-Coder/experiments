# -*- coding: utf-8 -*-
"""将数据文本中的数学/化学符号、公式、单位与方程式自动识别并转换为 LaTeX（$...$），
再由 latex2mathml + MML2OMML.XSL 管线渲染为 Word 原生公式（OMML）。

设计目标：高度 TeX 化——物理量符号、上下标、单位、数值与科学计数、化学式、离子、
化学方程式、比例、比较关系、希腊字母、角度/温度等均以 OMML 原生公式呈现；
普通中文叙述、编号、英文缩写（DNA、RNA、PCR 等）保持普通文本。
"""
import re
import html
from functools import lru_cache
import latex2mathml.converter as latex2mathml
from lxml import etree

MML2OMML_XSL = r'C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL'
_xslt = None
_omml_cache = {}

SUBS = str.maketrans('₀₁₂₃₄₅₆₇₈₉₊₋ₙₓₖₘᵣₜₛₚᵢⱼ', '0123456789+-nxkmrtspij')
SUPS = str.maketrans('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻', '0123456789+-')
SUB_CHARS = '₀₁₂₃₄₅₆₇₈₉₊₋ₙₓₖₘᵣₜₛₚᵢⱼ'
SUP_CHARS = '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻'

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

# 常见两字母元素符号（用于独立元素符号渲染；排除易与英文/物理量符号混淆的 Ir、In、No 等）
COMMON_EL2 = ['Na', 'Mg', 'Al', 'Si', 'Cl', 'Ar', 'Ca', 'Fe', 'Cu', 'Zn', 'Ag', 'Ba', 'Br', 'Mn',
              'Cr', 'Ni', 'Co', 'Sn', 'Pb', 'Hg', 'Pt', 'Au', 'Li', 'He', 'Ne', 'Be', 'Se', 'As',
              'Si', 'Ti', 'Ga', 'Ge', 'Kr', 'Rb', 'Sr', 'Zr', 'Nb', 'Mo', 'Ru', 'Rh', 'Pd', 'Cd',
              'Sb', 'Te', 'Xe', 'Cs', 'La', 'Ce', 'Nd', 'Sm', 'Eu', 'Gd', 'Tb', 'Dy', 'Ho', 'Er',
              'Yb', 'Lu', 'Hf', 'Ta', 'Re', 'Os', 'Pt', 'Tl', 'Bi', 'Th', 'U', 'Pu']
COMMON_EL2 = sorted(set(x for x in COMMON_EL2 if len(x) == 2 and x in ELEMENTS and x not in ('Ir', 'In', 'No')), key=len, reverse=True)
_EL2_ALT = '|'.join(COMMON_EL2)

# 单字母元素符号（用于化学语境中正体渲染）
SINGLE_ELEMENTS = set(c for c in ELEMENTS if len(c) == 1)

# ---------------------------------------------------------------------------
# 化学式 / 离子 / 化学方程式辅助
# ---------------------------------------------------------------------------

def _has_chinese(s):
    return re.search(r'[\u4e00-\u9fff]', s) is not None

def _clean_side(s):
    s = s.strip(' \t＋+=＝')
    s = re.sub(r'^\([0-9一二三四五六七八九十]{1,2}\)\s*', '', s)
    s = re.sub(r'^（[0-9一二三四五六七八九十]{1,2}）\s*', '', s)
    return s.strip()

# 化学式侧（括号内允许中文状态说明，如“浓”“稀”“胶体”“白”等）
_PAREN = r'[\(（](?:[A-Za-z0-9₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ⁰-⁹¹²³⁺⁻·.]{1,12}|浓|稀|胶体|白|黄|黑|红褐|固|液|气)[\)）]'
_CHEM_CHAR = r'[A-Za-z0-9₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ⁰-⁹¹²³⁺⁻·.＋+－＝=—↑↓\[\]]'
CHEM_SIDE = rf'(?:{_CHEM_CHAR}|{_PAREN}|[ \t])+'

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
    toks = _core_tokens(s)
    if re.search(r'[⁰-⁹]?[⁺⁻]', s) and toks:
        return True
    for kw in ['NaOH', 'NaCl', 'HCl', 'H₂O', 'CO₂', 'NH₃', 'SO₂', 'H₂SO₄', 'HNO₃', 'Ca(OH)₂', 'Na₂CO₃', 'NaHCO₃', 'CuSO₄', 'FeCl₃', 'FeCl₂', 'KMnO₄', 'KSCN', 'AgCl', 'AgI', 'Ag₂S', 'BaSO₄', 'BaCl₂', 'Na₂O₂', 'Na₂S', 'H₂O₂', 'CH₄', 'C₂H₄', 'C₂H₂', 'CH₃', 'C₂H₅', 'CaC₂', 'CaCO₃', 'Na₂SO₄', 'Na₂S₂O₃', 'Na₂SO₃', 'NaNO₂', 'NaNO₃', 'CH₃COOH', 'CH₃CHO', 'Al(OH)₃', 'Al₂O₃', 'Fe(OH)', 'Fe₂O₃', 'Fe₃O₄', 'CuCl₂', 'CuO']:
        if kw in s:
            return True
    if len(toks) >= 2:
        has_digit = bool(re.search(r'[₀-₉0-9]', s))
        if has_digit or (arrow == '→' and _core_tokens(lhs) and _core_tokens(rhs)):
            return True
    if len(toks) >= 1 and re.search(r'[₀-₉]', s) and len(re.findall(r'[A-Z][a-z]?', s)) >= 3:
        return True
    return False

_ASCII_IONS = [
    ('Fe(CN)63-', 'Fe(CN)_{6}^{3-}'), ('Fe(CN)64-', 'Fe(CN)_{6}^{4-}'),
    ('Cr2O72-', 'Cr_{2}O_{7}^{2-}'), ('S2O32-', 'S_{2}O_{3}^{2-}'),
    ('C2O42-', 'C_{2}O_{4}^{2-}'), ('HPO42-', 'HPO_{4}^{2-}'),
    ('H2PO4-', 'H_{2}PO_{4}^{-}'), ('CH3COO-', 'CH_{3}COO^{-}'),
    ('SO42-', 'SO_{4}^{2-}'), ('CO32-', 'CO_{3}^{2-}'), ('PO43-', 'PO_{4}^{3-}'),
    ('SO32-', 'SO_{3}^{2-}'), ('SiO32-', 'SiO_{3}^{2-}'), ('MnO4-', 'MnO_{4}^{-}'),
    ('ClO4-', 'ClO_{4}^{-}'), ('ClO3-', 'ClO_{3}^{-}'), ('CrO42-', 'CrO_{4}^{2-}'),
    ('NH4+', 'NH_{4}^{+}'), ('HCO3-', 'HCO_{3}^{-}'), ('HSO4-', 'HSO_{4}^{-}'),
    ('HSO3-', 'HSO_{3}^{-}'), ('NO3-', 'NO_{3}^{-}'), ('NO2-', 'NO_{2}^{-}'),
    ('ClO-', 'ClO^{-}'), ('OH-', 'OH^{-}'), ('AlO2-', 'AlO_{2}^{-}'),
]

def _chem_body_tex(s):
    """化学式/方程式主体转 LaTeX（不含外层 \\mathrm）。"""
    s = s.strip()
    s = s.replace('（', '(').replace('）', ')')
    # 同位素前缀（Unicode 上标数字直接位于元素符号前）：¹⁸O -> {}^{18}O
    s = re.sub(r'([⁰¹²³⁴⁵⁶⁷⁸⁹]+)(?=[A-Z])', lambda m: '{}^{' + m.group(1).translate(SUPS) + '}', s)
    # 常见 ASCII 多原子离子
    for a, b in _ASCII_IONS:
        if a in s:
            s = s.replace(a, b)
    # ASCII 金属阳离子：Fe3+ -> Fe^{3+}
    s = re.sub(r'(?<![A-Za-z])([A-Z][a-z]?)([0-9])([+-])(?![A-Za-z0-9])', r'\1^{\2\3}', s)
    # Unicode 上下标
    s = re.sub('[' + SUB_CHARS + ']+', lambda m: '_{' + m.group(0).translate(SUBS) + '}', s)
    s = re.sub('[' + SUP_CHARS + ']+', lambda m: '^{' + m.group(0).translate(SUPS) + '}', s)
    # 末尾 ASCII 电荷（Cl-、OH- 等）
    s = re.sub(r'(?<=[A-Za-z\)\]])([+-])(?![A-Za-z0-9])', r'^{\1}', s)
    # ASCII 下标（FeCl3、Fe(OH)3 等）
    s = re.sub(r'(?<=[A-Za-z\)\]])([0-9]+)', r'_{\1}', s)
    # 全角运算符/键线规范化
    s = s.replace('＋', '+').replace('－', '-').replace('−', '-').replace('＝', '=').replace('—', r'\text{-}')
    s = s.replace('·', r'\cdot{}')
    s = s.replace('↑', r'\uparrow{}').replace('↓', r'\downarrow{}')
    s = s.replace('→', r'\rightarrow{}').replace('⇌', r'\rightleftharpoons{}')
    s = re.sub(r'[ \t]+', '', s)
    return s

def _chem_side_tex(side):
    return r'\mathrm{' + _chem_body_tex(side) + '}'

def _condition_tex(cond):
    cond = cond.strip()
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
        if _has_chinese(t):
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

def _wrap_condition_arrows(text):
    pat = re.compile(rf'(?P<lhs>{CHEM_SIDE})\s*—\s*(?P<cond>[^—→\n]{{1,16}}?)→\s*(?P<rhs>{CHEM_SIDE})')
    out = []; pos = 0
    for m in pat.finditer(text):
        lhs = _clean_side(m.group('lhs')); rhs = _clean_side(m.group('rhs')); cond = m.group('cond')
        if not lhs or not rhs:
            continue
        if not is_chem_equation(lhs, rhs, arrow='→'):
            if len(_core_tokens(lhs + rhs)) < 1:
                continue
        tex = _chem_side_tex(lhs) + _condition_tex(cond) + _chem_side_tex(rhs)
        raw = m.group(0)
        s0, e0 = m.span()
        lstart = raw.find(m.group('lhs').strip())
        if lstart < 0:
            lstart = 0
        s = s0 + lstart
        ridx = raw.rfind(m.group('rhs').strip())
        e = s0 + ridx + len(m.group('rhs').strip()) if ridx >= 0 else e0
        out.append(text[pos:s]); out.append('$' + tex + '$'); pos = e
    out.append(text[pos:])
    return ''.join(out)

def _wrap_arrow_equations(text):
    # 支持链式箭头（如 NH₃＋H₂O⇌NH₃·H₂O⇌NH₄⁺＋OH⁻、AgCl→AgI→Ag₂S）
    arrow_pat = r'(?:⇌|→)'
    pat = re.compile(rf'(?P<chain>{CHEM_SIDE}(?:[ \t]*{arrow_pat}[ \t]*{CHEM_SIDE})+)')
    out = []; pos = 0
    for m in pat.finditer(text):
        raw = m.group('chain')
        parts = re.split(rf'[ \t]*({arrow_pat})[ \t]*', raw)
        sides = [parts[i] for i in range(0, len(parts), 2)]
        arrows = [parts[i] for i in range(1, len(parts), 2)]
        sides_c = [_clean_side(s) for s in sides]
        if len(sides_c) < 2 or any(not s for s in sides_c):
            continue
        if not is_chem_equation(sides_c[0], sides_c[1], arrow=arrows[0]):
            # 链中后续片段至少也要具有化学特征
            if not any(is_chem_equation(sides_c[i], sides_c[i + 1], arrow=arrows[i]) for i in range(len(arrows))):
                continue
        tex_parts = [_chem_side_tex(sides_c[0])]
        for i, a in enumerate(arrows):
            tex_parts.append(r'\rightleftharpoons ' if a == '⇌' else r'\rightarrow ')
            tex_parts.append(_chem_side_tex(sides_c[i + 1]))
        tex = ''.join(tex_parts)
        # 精确定位裁剪后的左右边界（去掉 raw 两端空白）
        ls = len(raw) - len(raw.lstrip())
        re_ = len(raw) - len(raw.rstrip())
        start = m.start() + ls
        end = m.end() - re_
        out.append(text[pos:start]); out.append('$' + tex + '$'); pos = end
    out.append(text[pos:])
    return ''.join(out)

# ---------------------------------------------------------------------------
# 化学式 / 离子识别与转换
# ---------------------------------------------------------------------------

def _split_top_level_dot(s):
    parts = []; buf = []; depth = 0
    for ch in s:
        if ch in '([{（':
            depth += 1; buf.append(ch)
        elif ch in ')]}）':
            depth = max(0, depth - 1); buf.append(ch)
        elif ch == '·' and depth == 0:
            parts.append(''.join(buf)); buf = []
        else:
            buf.append(ch)
    parts.append(''.join(buf))
    return parts

_CHARGE_RE = re.compile(r'(?:[⁰¹²³⁴⁵⁶⁷⁸⁹]*[⁺⁻]|[0-9]*[+-])$')
_SIMPLE_MOLECULES = {'H2', 'O2', 'N2', 'I2', 'Cl2', 'Br2', 'O3', 'C60'}
_ALLOWED_PLAIN = {'CO', 'NO', 'OH', 'CN', 'HCN', 'HF', 'HI', 'KI', 'KOH', 'KSCN', 'KCN', 'CHO', 'COOH', 'SCN'}
_SUB_TOKEN_RE = re.compile(r'[0-9₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ]')
_ALL_CHARS_OK_RE = re.compile(r'(?:[A-Z][a-z]?|[0-9₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ⁰¹²³⁴⁵⁶⁷⁸⁹]|[\(\)\[\]{}·.])+')

def _norm_mol_key(core):
    return re.sub(r'[^A-Za-z0-9]', '', core.translate(SUBS))

def _valid_species_segment(core):
    """验证不含水合物圆点的单段化学式/离子。"""
    t = core
    has_charge = False
    m = _CHARGE_RE.search(t)
    if m and m.group(0):
        # ASCII +/- 电荷若位于末尾
        has_charge = True
        t = t[:m.start()]
    if not t:
        return False
    if not _ALL_CHARS_OK_RE.fullmatch(t):
        return False
    # 单个大写元素符号直接跟括号（如 V(HCl)、V(NaOH)）通常是“物理量V(对象)”，不是化学式
    if re.match(r'^[A-Z][\(\[]', t):
        return False
    toks = re.findall(r'[A-Z][a-z]?', t)
    if not toks or any(x not in ELEMENTS for x in toks):
        return False
    has_group = any(c in t for c in '()[]{}')
    has_sub = bool(_SUB_TOKEN_RE.search(t))
    if has_charge:
        return True
    if has_group:
        return True
    # 单元素符号：仅允许常见单质/离子形式
    if len(toks) == 1 and len(set(toks)) == 1:
        # 检查是否还有多个原子（例如 H₂、O₂、C₆₀ 或 Fe³⁺ 已在上方）
        if _norm_mol_key(t) in _SIMPLE_MOLECULES:
            return True
        return False
    # 纯粹由单字母元素构成且无下标（如 OFF、OP、BS、CU、SS、UUU）→ 除非白名单
    letters = re.findall(r'[A-Za-z]', t)
    if letters and not any(c.islower() for c in letters) and not has_sub:
        if not any(c.islower() for c in t) and t in _ALLOWED_PLAIN:
            return True
        if not _has_lower(t) and t in _ALLOWED_PLAIN:
            return True
        if not any(c.islower() for c in t):
            return False
    if len(set(toks)) == 1 and has_sub:
        return _norm_mol_key(t) in _SIMPLE_MOLECULES
    # 至少两个元素且至少有一个下标数字，或两个不同元素
    if len(toks) >= 2:
        return True
    return False

def _has_lower(s):
    return any(ch.islower() for ch in s)

def _valid_species(tok):
    core = tok
    parts = _split_top_level_dot(core)
    if len(parts) > 1:
        main = parts[0]
        if not _valid_species_segment(main):
            return False
        for seg in parts[1:]:
            seg2 = re.sub(r'^[0-9₀-₉]*[a-z]?', '', seg)
            if not seg2 or not _valid_species_segment(seg2):
                return False
        return True
    return _valid_species_segment(core)

_ISOTOPE_PREFIX = r'(?:[⁰¹²³⁴⁵⁶⁷⁸⁹]{0,3})?'
_ATOM = _ISOTOPE_PREFIX + r'[A-Z][a-z]?[0-9₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ]*'
_GROUP = r'[\(\[][A-Za-z0-9₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ⁰-⁹¹²³⁺⁻·.\(\)\[\]{}]{1,40}[\)\]][0-9₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ]*'
_PART = r'(?:' + _ATOM + r'|' + _GROUP + r')'
_HYDRATE = r'(?:·[0-9₀-₉]*[a-z]?' + _PART + r'+)*'
_CHARGE = r'(?:[⁰¹²³⁴⁵⁶⁷⁸⁹]*[⁺⁻]|[0-9]*[+-](?![A-Za-z0-9\u4e00-\u9fffα-ωΑ-ΩΔ]))?'
_SPECIES_PAT = _PART + r'+' + _HYDRATE + _CHARGE
_RE_SPECIES = re.compile(
    r'(?<![A-Za-z_₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ⁰-⁹¹²³⁺⁻])(?P<sp>' + _SPECIES_PAT + r')(?![A-Za-z_₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ])'
)

def _find_species(s):
    """查找字符串中有效的化学式/离子匹配（跳过被验证否决的片段）。"""
    pos = 0
    while pos < len(s):
        m = _RE_SPECIES.search(s, pos)
        if not m:
            return
        tok = m.group('sp')
        if _valid_species(tok):
            yield m
            pos = m.end()
        else:
            pos = m.start() + 1

def _has_valid_species(s):
    for _ in _find_species(s):
        return True
    return False

def _species_to_tex(tok):
    return r'\mathrm{' + _chem_body_tex(tok) + '}'

# EL2 正则（转换器内部与原子替换用）
_RE_EL2 = re.compile(r'(?<![A-Za-z0-9_])(?P<el>' + _EL2_ALT + r')(?![A-Za-z0-9_])')

# ---------------------------------------------------------------------------
# 单位与数值
# ---------------------------------------------------------------------------

_UNIT_TEX = {
    'mol/(L·min)': r'\mathrm{mol/(L\cdot min)}',
    'mol/(L·s)': r'\mathrm{mol/(L\cdot s)}',
    'J/(g·℃)': r'\mathrm{J/(g\cdot{}℃)}',
    'J/(mol·K)': r'\mathrm{J/(mol\cdot K)}',
    'kJ/(mol·K)': r'\mathrm{kJ/(mol\cdot K)}',
    'kJ/mol': r'\mathrm{kJ/mol}',
    'J/mol': r'\mathrm{J/mol}',
    'g/mol': r'\mathrm{g/mol}',
    'L/mol': r'\mathrm{L/mol}',
    'mol/L': r'\mathrm{mol/L}',
    'mmol/L': r'\mathrm{mmol/L}',
    'mg/mL': r'\mathrm{mg/mL}',
    'g/mL': r'\mathrm{g/mL}',
    'g/cm³': r'\mathrm{g/cm^{3}}',
    'g·cm': r'\mathrm{g\cdot cm}',
    'Ω·m': r'\Omega\cdot\mathrm{m}',
    'm/s²': r'\mathrm{m/s^{2}}',
    'm/s': r'\mathrm{m/s}',
    'cm/s': r'\mathrm{cm/s}',
    'mm/s': r'\mathrm{mm/s}',
    'mm³': r'\mathrm{mm^{3}}',
    'cm³': r'\mathrm{cm^{3}}',
    'dm³': r'\mathrm{dm^{3}}',
    'm³': r'\mathrm{m^{3}}',
    'mm²': r'\mathrm{mm^{2}}',
    'cm²': r'\mathrm{cm^{2}}',
    'm²': r'\mathrm{m^{2}}',
    'kPa': r'\mathrm{kPa}',
    'MPa': r'\mathrm{MPa}',
    'Pa': r'\mathrm{Pa}',
    'kJ': r'\mathrm{kJ}',
    'J': r'\mathrm{J}',
    'kg': r'\mathrm{kg}',
    'mg': r'\mathrm{mg}',
    'g': r'\mathrm{g}',
    'mL': r'\mathrm{mL}',
    'μL': r'\mu\mathrm{L}',
    'L': r'\mathrm{L}',
    'mm': r'\mathrm{mm}',
    'cm': r'\mathrm{cm}',
    'nm': r'\mathrm{nm}',
    'μm': r'\mu\mathrm{m}',
    'km': r'\mathrm{km}',
    'm': r'\mathrm{m}',
    'mol': r'\mathrm{mol}',
    'mmol': r'\mathrm{mmol}',
    'min': r'\mathrm{min}',
    's': r'\mathrm{s}',
    'h': r'\mathrm{h}',
    'd': r'\mathrm{d}',
    'Hz': r'\mathrm{Hz}',
    'kHz': r'\mathrm{kHz}',
    'MHz': r'\mathrm{MHz}',
    'mV': r'\mathrm{mV}',
    'kV': r'\mathrm{kV}',
    'V': r'\mathrm{V}',
    'mA': r'\mathrm{mA}',
    'μA': r'\mu\mathrm{A}',
    'A': r'\mathrm{A}',
    'eV': r'\mathrm{eV}',
    'keV': r'\mathrm{keV}',
    'Ω': r'\Omega',
    'kΩ': r'\mathrm{k}\Omega',
    'MΩ': r'\mathrm{M}\Omega',
    'W': r'\mathrm{W}',
    'kW': r'\mathrm{kW}',
    'N': r'\mathrm{N}',
    'C': r'\mathrm{C}',
    'K': r'\mathrm{K}',
    'r/min': r'\mathrm{r/min}',
    'rad/s': r'\mathrm{rad/s}',
    '°C': r'\mathrm{°C}',
    '℃': r'\mathrm{℃}',
    '°': r'{}^{\circ}',
    '%': r'\%',
}
_UNIT_KEYS = sorted(_UNIT_TEX.keys(), key=len, reverse=True)
_UNIT_ALT = '|'.join(re.escape(u) for u in _UNIT_KEYS)
_UNIT_NO_SPACE = ('℃', '°C', '°', '%', 'Ω·m', 'Ω', 'kΩ', 'MΩ')
# 表达式中可独立识别的复合单位（含 / · ² ³ 或符号，避免把 mg、cm 等乘积误当单位）
_RE_UNIT_EXPR = re.compile(
    r'(?<![A-Za-z0-9_])(' + '|'.join(re.escape(u) for u in _UNIT_KEYS
                                     if any(c in u for c in '/·²³Ω℃%°')) + r')(?![A-Za-z0-9_])'
)
_NUM = r'\d+(?:\.\d+)?(?:[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)?'
# 允许：数字 + 空格 + 任意单位；或数字 + 无空格 + 符号单位（%、℃、°、Ω）
_RE_NUM_UNIT = re.compile(
    r'(?<![A-Za-z0-9_.])(?P<num>' + _NUM + r')'
    r'(?:[ \t\u00a0]+(?P<u1>' + _UNIT_ALT + r')(?![A-Za-z])|(?P<u2>℃|°C|°|%|Ω·m|Ω)(?![A-Za-z]))'
)
_RE_NUM_UNIT_FULL = re.compile(
    r'^(?P<num>' + _NUM + r')'
    r'(?:[ \t\u00a0]+(?P<u1>' + _UNIT_ALT + r')|(?P<u2>℃|°C|°|%|Ω·m|Ω))$'
)
_RE_RANGE = re.compile(
    r'(?<![\d.])(?P<a>\d+(?:\.\d+)?(?:[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)?)\s*(?P<ua>℃|°C|°|%)?\s*[～~]\s*'
    r'(?P<b>\d+(?:\.\d+)?(?:[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)?)\s*(?P<ub>(?:' + _UNIT_ALT + r'))?(?![A-Za-z])'
)
_RE_ANGLE = re.compile(r'(?<![\d.])(?P<d>\d+(?:\.\d+)?)°(?:(?P<m>\d+)′)?')
_RE_PRIME_NUM = re.compile(r'(?<![\d.])(?P<d>\d+)′')
_RE_SCI_STANDALONE = re.compile(r'(?<![A-Za-z0-9_.])(?P<num>\d+(?:\.\d+)?[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)(?![A-Za-z0-9_])')
_RE_ELECTRON = re.compile(r'(?<![A-Za-z0-9_])(?P<coef>\d*)e(?P<sign>⁻|[⁻]|-(?![A-Za-z0-9\u4e00-\u9fff]))')
_RE_SPECIAL_ATOM = re.compile(r'(?<![A-Za-z0-9_])(?P<tok>R_A|R_V|F/N|a/\(m·s⁻²\)|ΔEk|ΔEp|eUc|Ksp|Ka|Kb|Kw|pH|Uc|νc|Ek|Ep|W0|vBy|vA|vB|hA|hB|yAB|yBC|sin|cos|tan|ln|lg|log)(?![A-Za-z0-9_])')

def _unit_tex(u):
    if u in _UNIT_TEX:
        return _UNIT_TEX[u]
    return r'\mathrm{' + u + '}'

def _num_tex(num):
    def sup_repl(m):
        return '^{' + m.group(0).translate(SUPS) + '}'
    return re.sub('[' + SUP_CHARS + ']+', sup_repl, num)

def _num_unit_tex(num, unit):
    n = _num_tex(num)
    ut = _unit_tex(unit)
    if unit in ('%', '°', '′'):
        return n + ut
    return n + r'\ ' + ut

# ---------------------------------------------------------------------------
# 中文下标物理量符号 / 中文状态标注占位符
# ---------------------------------------------------------------------------

_ZH_SYMBOLS = [
    ('R待测', r'R_{\mathrm{待测}}'),
    ('R箱', r'R_{\mathrm{箱}}'), ('R内', r'R_{\mathrm{内}}'), ('R中', r'R_{\mathrm{中}}'),
    ('R测', r'R_{\mathrm{测}}'), ('R真', r'R_{\mathrm{真}}'),
    ('E测', r'E_{\mathrm{测}}'), ('E真', r'E_{\mathrm{真}}'),
    ('r测', r'r_{\mathrm{测}}'), ('r真', r'r_{\mathrm{真}}'),
    ('ρ测', r'\rho_{\mathrm{测}}'), ('g测', r'g_{\mathrm{测}}'),
    ('T测', r'T_{\mathrm{测}}'), ('l测', r'l_{\mathrm{测}}'), ('I测', r'I_{\mathrm{测}}'),
    ('I短', r'I_{\mathrm{短}}'),
    ('V标', r'V_{\mathrm{标}}'), ('c标', r'c_{\mathrm{标}}'),
    ('c待', r'c_{\mathrm{待}}'), ('V待', r'V_{\mathrm{待}}'),
    ('P损', r'P_{\mathrm{损}}'), ('R线', r'R_{\mathrm{线}}'),
]
# 按长度降序；对“测/标/待”加否定前瞻，避免吞掉“测量、标记、待测”等普通词语
_zh_parts = []
for _k, _v in sorted(_ZH_SYMBOLS, key=lambda kv: -len(kv[0])):
    if _k.endswith('测'):
        _zh_parts.append(re.escape(_k) + r'(?!量|试|定|绘|算|验|评)')
    elif _k.endswith('标'):
        _zh_parts.append(re.escape(_k) + r'(?!记|准|注|签|题|本)')
    elif _k.endswith('待'):
        _zh_parts.append(re.escape(_k) + r'(?!测)')
    else:
        _zh_parts.append(re.escape(_k))
_ZH_RE = re.compile(r'(?<![A-Za-z0-9_])(?P<tok>' + '|'.join(_zh_parts) + r')')
_ZH_MAP = dict(_ZH_SYMBOLS)
_STATE_PAREN_RE = re.compile(r'\((?P<st>浓|稀|待|标)\)')

# ---------------------------------------------------------------------------
# 表达式 → LaTeX 转换器（用于候选公式片段）
# ---------------------------------------------------------------------------

_SPECIAL_VAR_TEX = {
    'R_A': r'R_{\mathrm{A}}', 'R_V': r'R_{\mathrm{V}}',
    'F/N': r'F/\mathrm{N}', 'a/(m·s⁻²)': r'a/(\mathrm{m\cdot s^{-2}})',
    'Ksp': r'K_{\mathrm{sp}}', 'Ka': r'K_{\mathrm{a}}', 'Kb': r'K_{\mathrm{b}}', 'Kw': r'K_{\mathrm{w}}',
    'pH': r'\mathrm{pH}', 'Uc': r'U_{\mathrm{c}}', 'νc': r'\nu_{\mathrm{c}}',
    'ΔEk': r'\Delta E_{k}', 'ΔEp': r'\Delta E_{p}', 'eUc': r'eU_{\mathrm{c}}',
    'Ek': r'E_{k}', 'Ep': r'E_{p}', 'W0': r'W_{0}',
    'vBy': r'v_{By}', 'vA': r'v_{A}', 'vB': r'v_{B}', 'hA': r'h_{A}', 'hB': r'h_{B}',
    'yAB': r'y_{AB}', 'yBC': r'y_{BC}',
}

# 表达式内单 token 正则
_PH_CHAR_RE = re.compile(r'[\ue300-\ue3ff]')
_RE_STATE_IN_EXPR = re.compile(r'\((?:s|l|g|aq)\)')
_RE_SPECIAL_EXPR = re.compile(
    r'(?:a/\(m·s⁻²\)|F/N|R_A|R_V|ΔEk|ΔEp|eUc|Ksp|Ka|Kb|Kw|pH|Uc|νc|Ek|Ep|W0|vBy|vA|vB|hA|hB|yAB|yBC)(?![A-Za-z0-9_])'
)
_RE_FUNC_EXPR = re.compile(r'(sin|cos|tan|ln|lg|log)(?![a-z])')
_RE_VAR_EXPR = re.compile(
    r'(?:Δ)?[A-Za-zα-ωΑ-Ω][A-Za-zα-ωΑ-Ω0-9' + SUB_CHARS + SUP_CHARS + r'′″_\']*'
)
_RE_NUM_EXPR = re.compile(r'\d+(?:\.\d+)?(?:[' + SUP_CHARS + r']+)?')
_RE_SUP_EXPR = re.compile(r'[' + SUP_CHARS + r']+')
_RE_SUB_EXPR = re.compile(r'[' + SUB_CHARS + r']+')
_RE_ISOTOPE_EXPR = re.compile(r'(?P<sup>[⁰¹²³⁴⁵⁶⁷⁸⁹]+)(?P<el>[A-Z][a-z]?)')
_RE_EL2_EXPR = re.compile(r'(?P<el>' + _EL2_ALT + r')(?![A-Za-z0-9_])')
_RE_NUM_UNIT_MATCH = _RE_NUM_UNIT.match
_RE_ANGLE_MATCH = _RE_ANGLE.match
_RE_RANGE_MATCH = _RE_RANGE.match
_RE_SPECIES_MATCH = _RE_SPECIES.match
_RE_ELECTRON_MATCH = _RE_ELECTRON.match
_RE_PRIME_MATCH = _RE_PRIME_NUM.match

_OP_TEX = {
    '＝': '=', '＋': '+', '－': '-', '−': '-', '×': r'\times ', '÷': r'\div ',
    '·': r'\cdot ', '∝': r'\propto ', '≈': r'\approx ', '≠': r'\neq ',
    '≤': r'\le ', '≥': r'\ge ', '＜': '<', '＞': '>', '∶': ':', ':': ':',
    '≡': r'\equiv ', '⊥': r'\perp ', '≪': r'\ll ', '≫': r'\gg ',
    '↑': r'\uparrow ', '↓': r'\downarrow ', '→': r'\rightarrow ', '⇌': r'\rightleftharpoons ',
    '～': r'\sim ', '~': r'\sim ', '√': r'\surd ',
}
_RE_OPS = '+=-*/|()[]{}<>,.=%°℃′″'
_OP_KINDS = {'op': {'=', '＝', '＋', '+', '－', '−', '-', '×', '÷', '·', '∝', '≈', '≠', '≤', '≥',
                    '＜', '＞', '<', '>', '∶', ':', '≡', '⊥', '≪', '↑', '↓', '→', '⇌', '/', '|', '～', '~'},
             'open': {'(', '['},
             'close': {')', ']'}}

def _var_to_tex(tok, chem_upright=False):
    if tok in _SPECIAL_VAR_TEX:
        return _SPECIAL_VAR_TEX[tok]
    if chem_upright and re.fullmatch(r'[A-Z]', tok) and tok in SINGLE_ELEMENTS:
        return r'\mathrm{' + tok + '}'
    s = tok
    # ASCII 下标：v_B、I_A、E_p 等
    s = re.sub(r'_([A-Za-z0-9]+)', r'_{\1}', s)
    # Unicode 上下标
    s = re.sub('[' + SUB_CHARS + ']+', lambda m: '_{' + m.group(0).translate(SUBS) + '}', s)
    s = re.sub('[' + SUP_CHARS + ']+', lambda m: '^{' + m.group(0).translate(SUPS) + '}', s)
    # 类似 p1V1、x2、θ1 的数字下标（须在希腊字母替换前处理）
    s = re.sub(r'(?<=[A-Za-zα-ωΑ-Ω])([0-9]+)', r'_{\1}', s)
    # 撇号
    s = s.replace('′', "'").replace('″', "''")
    # 希腊字母
    for k, v in GREEK.items():
        if k in s:
            s = s.replace(k, v)
    # 变量乘积中紧接在后面的函数名（如 Emsinωt、IlBsinθ）
    s = re.sub(r'(sin|cos|tan|ln|lg|log)(?![a-z])', r'\\\1 ', s)
    return s

def _preprocess_sqrt(expr, ph_map, new_ph):
    """将 √(...) / √2 替换为占位符，返回新表达式。"""
    if '√' not in expr:
        return expr
    out = []; i = 0; n = len(expr)
    while i < n:
        if expr[i] == '√':
            j = i + 1
            while j < n and expr[j] in ' \t':
                j += 1
            if j < n and expr[j] == '(':
                depth = 1; k = j + 1
                while k < n and depth:
                    if expr[k] == '(':
                        depth += 1
                    elif expr[k] == ')':
                        depth -= 1
                    k += 1
                inner = expr[j + 1:k - 1] if depth == 0 else expr[j + 1:]
                tex = r'\sqrt{' + _expr_to_tex(inner, ph_map, new_ph) + '}'
                ph = new_ph()
                ph_map[ph] = tex
                out.append(ph); i = k
                continue
            m = re.match(r'\d+(?:\.\d+)?|[A-Za-z]', expr[j:])
            if m:
                tex = r'\sqrt{' + _expr_to_tex(m.group(0), ph_map, new_ph) + '}'
                ph = new_ph()
                ph_map[ph] = tex
                out.append(ph); i = j + len(m.group(0))
                continue
        out.append(expr[i]); i += 1
    return ''.join(out)

def _expr_is_chem_like(expr, ph_map):
    """判断表达式是否整体为化学语境（用于单字母元素符号正体渲染）。"""
    for ch in expr:
        if '\ue300' <= ch <= '\ue3ff':
            latex = ph_map.get(ch, '')
            if any('\u4e00' <= c <= '\u9fff' for c in latex):
                return False
    if not (_has_valid_species(expr) or _RE_EL2.search(expr)):
        return False
    s = _RE_STATE_IN_EXPR.sub('', expr)
    s = re.sub(r'[\ue300-\ue3ff]', '', s)
    for w in ('eUc', 'Ksp', 'Ka', 'Kb', 'Kw', 'pH', 'Uc', 'νc', 'R_A', 'R_V'):
        s = re.sub(r'(?<![A-Za-z])' + re.escape(w) + r'(?![A-Za-z])', '', s)
    latin_runs = re.findall(r'[A-Za-z]+', s)
    if not latin_runs:
        return False
    for run in latin_runs:
        j = 0
        while j < len(run):
            if j + 2 <= len(run) and run[j:j + 2] in ELEMENTS:
                j += 2
            elif run[j] in ELEMENTS:
                j += 1
            else:
                return False
    return True

def _expr_to_tex(expr, ph_map, new_ph):
    """把数学/化学表达式片段转换为 LaTeX（不含 $）。"""
    expr = _preprocess_sqrt(expr.strip(), ph_map, new_ph)
    chem_like = _expr_is_chem_like(expr, ph_map)
    current_ctx = ('I₁' in expr or 'I_1' in expr or 'I_{1}' in expr)
    out = []
    pos = 0; n = len(expr)
    pending_space = False
    prev_kind = None

    def emit(tex, kind='atom'):
        nonlocal pending_space, prev_kind
        if not tex:
            return
        if pending_space and out and prev_kind in ('atom', 'close', 'sup') and kind in ('atom', 'open'):
            out.append(r'\ ')
        out.append(tex)
        pending_space = False
        prev_kind = kind

    while pos < n:
        ch = expr[pos]
        # 空白
        if ch in ' \t\u00a0':
            pending_space = True; pos += 1; continue
        # 占位符（中文下标符号、状态括号、根号临时占位等）
        if '\ue300' <= ch <= '\ue3ff':
            emit(ph_map.get(ch, ''), 'atom'); pos += 1; continue
        # 常见分数符号
        if ch in '½¼¾':
            emit({ '½': r'\frac{1}{2}', '¼': r'\frac{1}{4}', '¾': r'\frac{3}{4}' }[ch], 'atom')
            pos += 1; continue
        # 状态括号 (s)(l)(g)(aq)
        m = _RE_STATE_IN_EXPR.match(expr, pos)
        if m:
            emit('(' + r'\mathrm{' + m.group(0)[1] + '})', 'atom'); pos = m.end(); continue
        # 范围（带单位、温度、百分号或幂次数值的范围）
        m = _RE_RANGE_MATCH(expr, pos)
        if _range_trigger(m):
            ua, ub = m.group('ua') or '', m.group('ub') or ''
            a, b = _num_tex(m.group('a')), _num_tex(m.group('b'))
            u2 = ub or ua
            if u2 in ('%', '°'):
                tex_a = a + ('\\%' if ua == '%' else (r'^{\circ}' if ua == '°' else ''))
                tex_b = b + ('\\%' if u2 == '%' else (r'^{\circ}' if u2 == '°' else ''))
                tex = tex_a + r'\sim ' + tex_b
            elif u2 in ('℃', '°C'):
                t_unit = _unit_tex(u2)
                if ua in ('℃', '°C'):
                    tex = a + r'\ ' + _unit_tex(ua) + r'\sim ' + b + r'\ ' + t_unit
                else:
                    tex = a + r'\sim ' + b + r'\ ' + t_unit
            elif u2:
                tex = a + r'\sim ' + b + r'\ ' + _unit_tex(u2)
            else:
                tex = a + r'\sim ' + b
            emit(tex, 'atom'); pos = m.end(); continue
        # 角度 109°28′ / 45°
        m = _RE_ANGLE_MATCH(expr, pos)
        if m:
            tex = _num_tex(m.group('d')) + r'^{\circ}'
            if m.group('m'):
                tex += _num_tex(m.group('m')) + "'"
            emit(tex, 'atom'); pos = m.end(); continue
        # 3′ 端
        m = _RE_PRIME_MATCH(expr, pos)
        if m:
            emit(m.group('d') + "'", 'atom'); pos = m.end(); continue
        # 数字 + 单位
        m = _RE_NUM_UNIT_MATCH(expr, pos)
        if m:
            unit = m.group('u1') or m.group('u2')
            emit(_num_unit_tex(m.group('num'), unit), 'atom'); pos = m.end(); continue
        # 独立复合单位（Ω·m、g·cm、m/s²、mol/L 等）
        m = _RE_UNIT_EXPR.match(expr, pos)
        if m:
            emit(_unit_tex(m.group(1)), 'atom'); pos = m.end(); continue
        # 电子（可带系数）
        m = _RE_ELECTRON_MATCH(expr, pos)
        if m:
            coef = m.group('coef') or ''
            emit(coef + r'\mathrm{e}^{-}', 'atom'); pos = m.end(); continue
        # 同位素（独立）
        m = _RE_ISOTOPE_EXPR.match(expr, pos)
        if m:
            emit(r'\mathrm{^{' + m.group('sup').translate(SUPS) + r'}' + m.group('el') + '}', 'atom')
            pos = m.end(); continue
        # 化学式/离子
        m = _RE_SPECIES_MATCH(expr, pos)
        if m:
            tok = m.group('sp')
            if tok == 'I₂' and current_ctx:
                pass
            elif _valid_species(tok) and len(tok) > 0:
                emit(_species_to_tex(tok), 'atom'); pos = m.end(); continue
        # 特殊符号词
        m = _RE_SPECIAL_EXPR.match(expr, pos)
        if m:
            tok = m.group(0)
            base = _SPECIAL_VAR_TEX.get(tok, tok)
            j = m.end()
            if tok in ('Ka', 'Kb', 'Kw', 'Ksp') and j < n:
                extra = []
                while j < n and (expr[j].isdigit() or expr[j] in SUB_CHARS):
                    extra.append(expr[j]); j += 1
                if extra:
                    ext = ''.join(extra).translate(SUBS)
                    if base.endswith('}'):
                        base = base[:-1] + ext + '}'
                    else:
                        base = base + '_{' + ext + '}'
                    pos = j
                    emit(base, 'atom'); continue
            emit(base, 'atom'); pos = m.end(); continue
        # 函数名
        m = _RE_FUNC_EXPR.match(expr, pos)
        if m:
            emit('\\' + m.group(1) + ' ', 'op'); pos = m.end(); continue

        # 两字母元素符号
        m = _RE_EL2_EXPR.match(expr, pos)
        if m:
            emit(r'\mathrm{' + m.group('el') + '}', 'atom'); pos = m.end(); continue
        # 变量/符号（字母、希腊字母、上下标、数字下标）
        m = _RE_VAR_EXPR.match(expr, pos)
        if m:
            tok = m.group(0)
            emit(_var_to_tex(tok, chem_like), 'atom'); pos = m.end(); continue
        # 普通数字
        m = _RE_NUM_EXPR.match(expr, pos)
        if m:
            emit(_num_tex(m.group(0)), 'atom'); pos = m.end(); continue
        # 独立上/下标
        m = _RE_SUP_EXPR.match(expr, pos)
        if m:
            emit('^{' + m.group(0).translate(SUPS) + '}', 'sup'); pos = m.end(); continue
        m = _RE_SUB_EXPR.match(expr, pos)
        if m:
            emit('_{' + m.group(0).translate(SUBS) + '}', 'atom'); pos = m.end(); continue
        # 运算符与括号
        if ch in _OP_TEX:
            emit(_OP_TEX[ch], 'op'); pos += 1; continue
        if ch in '%':
            emit(r'\%', 'op'); pos += 1; continue
        if ch == '°':
            emit(r'^{\circ}', 'sup'); pos += 1; continue
        if ch == '℃':
            emit(r'{}^{\circ}\mathrm{C}', 'atom'); pos += 1; continue
        if ch == '′':
            emit("'", 'sup'); pos += 1; continue
        if ch == '″':
            emit("''", 'sup'); pos += 1; continue
        if ch in '([{':
            emit(ch, 'open'); pos += 1; continue
        if ch in ')]}':
            emit(ch, 'close'); pos += 1; continue
        if ch in '+-=<>':
            emit(ch, 'op'); pos += 1; continue
        if ch == ',':
            emit(',', 'op'); pos += 1; continue
        if ch == '.':
            emit('.', 'atom'); pos += 1; continue
        # 其它未识别字符原样保留
        emit(ch, 'atom'); pos += 1
    return ''.join(out).strip()

# ---------------------------------------------------------------------------
# 候选公式片段识别与行内原子替换
# ---------------------------------------------------------------------------

_MATH_CHARS = (
    r'A-Za-z0-9'
    r'α-ωΑ-Ω'
    r'₀₁₂₃₄₅₆₇₈₉₊₋ₙₓₖₘᵣₜₛₚᵢⱼ'
    r'⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻'
    r'°′″℃%＋+－\-×÷·∝≈≠≤≥＜＞<>＝=/()\[\]{}|∶:._~～√→⇌↑↓≡⊥≪≫½¼¾'
    r'\ue300-\ue3ff'
)
_CAND_RE = re.compile(r'[' + _MATH_CHARS + r' \t]+')
_STRONG_OPS = set('=＝+＋－−×÷∝≈≠≤≥＜＞≪≫<>∶≡⊥⇌↑↓')
_TRIM_LEAD = set(')]}.。;；=＝+＋×÷/·')
_TRIM_TRAIL = set('([{.。;；/·×÷+＋<>＜＞≤≥≈∝≪≫')


def _trim_candidate(s):
    s = s.strip(' \t')
    while s and s[0] in _TRIM_LEAD:
        s = s[1:]
    while s and s[-1] in _TRIM_TRAIL:
        s = s[:-1]
    return s


def _range_trigger(m):
    if not m:
        return False
    if m.group('ua') or m.group('ub'):
        return True
    return bool(re.search('[' + SUP_CHARS + ']', m.group('a') + m.group('b')))


def _is_unit_range(c):
    cs = c.strip()
    m = _RE_RANGE.fullmatch(cs)
    return _range_trigger(m)


def _cand_worthy(c):
    if not c:
        return False
    if not re.search(r'[A-Za-z0-9α-ωΑ-ΩΔ\ue300-\ue3ff½¼¾]', c):
        return False
    # 明显纯英文缩写/编号保护
    if re.fullmatch(r'[a-z]\d{2}', c):
        return False
    if _is_unit_range(c):
        return True
    if re.search(r'[½¼¾]', c):
        return True
    # 含 ASCII 连字符且不是等式（如 v-t、F-x、p-1/V、a-1/M、T²-l 等图像标签）：
    # 不整段当作含减号的公式，由调用方按连字符拆分
    if '-' in c and not c.startswith('-') and '=' not in c and '＝' not in c:
        return False
    if ('～' in c or '~' in c) and not _is_unit_range(c):
        return False
    if any(ch in c for ch in _STRONG_OPS):
        return True
    if '·' in c:
        if re.search(r'[A-Za-z0-9α-ωΑ-Ω\ue300-\ue3ff)）' + SUB_CHARS + SUP_CHARS + r'′″]\s*·\s*[A-Za-z0-9α-ωΑ-Ω\ue300-\ue3ff(（]', c):
            return True
    if '/' in c:
        if re.search(r'[A-Za-z0-9α-ωΑ-Ω\ue300-\ue3ff)）₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ⁰-⁹¹²³⁺⁻′″)]\s*/\s*[A-Za-z0-9α-ωΑ-Ω\ue300-\ue3ff(（]', c):
            # 仅当含有明确数学特征时才作为整段公式（避免 DNA/RNA 等）
            if re.search(r'[0-9\ue300-\ue3ffα-ωΑ-ΩΔ()（）₀-₉⁰-⁹¹²³]', c) or re.match(r'^(?:[A-Za-z]/[A-Za-z]|[A-Za-z]/[0-9])$', c):
                return True
            if re.match(r'^(?:m/s|cm/s|mm/s|mol/L|mL|mg/mL|g/mL|kJ/mol|J/mol|L/mol|g/mol|r/min|rad/s)$', c):
                return True
            if c in ('F/N', 'R_A', 'R_V'):
                return True
    # 含希腊字母的候选数学表达（如 mg tanθ、Eₖ-ν 已先排除连字符）
    if re.search(r'[α-ωΑ-ΩΔ]', c):
        return True
    cs = c.strip()
    if '-' in c or '～' in c or '~' in c:
        return False
    if _RE_NUM_UNIT_FULL.fullmatch(cs):
        return True
    if _RE_ANGLE.fullmatch(cs) or _RE_RANGE.fullmatch(cs):
        return True
    if _has_valid_species(c):
        return True
    if _RE_ELECTRON.search(c):
        return True
    if _RE_SPECIAL_ATOM.fullmatch(cs) or cs in _SPECIAL_VAR_TEX:
        return True
    if re.match(r'^\d+(?:\.\d+)?[A-Za-zα-ωΑ-Ω][A-Za-z0-9' + SUB_CHARS + SUP_CHARS + r'′″_\']*$', cs):
        # 2g、4L、3d 这类“数字+变量”乘积
        return True
    if re.match(r'^[A-Za-zα-ωΑ-ΩΔ][A-Za-z0-9' + SUB_CHARS + SUP_CHARS + r'′″_\']*$', cs):
        # 单个变量/化学式/特殊符号，含上下标/数字/撇号等数学特征
        if re.search(r'[0-9' + SUB_CHARS + SUP_CHARS + r'′″_\']', cs):
            return True
        if cs in _SPECIAL_VAR_TEX:
            return True
    if re.search(r'\d+[' + SUP_CHARS + r']', cs):
        return True
    return False


def _render_candidate(c, ph_map, new_ph):
    """渲染候选片段；对图像标签式的 a-b 连字符拆分为多个公式。"""
    if _is_unit_range(c):
        return '$' + _expr_to_tex(c, ph_map, new_ph) + '$' if _cand_worthy(c) else c
    if ('-' in c and not c.startswith('-') and '=' not in c and '＝' not in c):
        parts = c.split('-')
        rendered = []
        for p in parts:
            if p and _cand_worthy(p):
                tex = _expr_to_tex(p, ph_map, new_ph)
                rendered.append('$' + tex + '$' if tex else p)
            else:
                rendered.append(p)
        return '-'.join(rendered)
    if _cand_worthy(c):
        tex = _expr_to_tex(c, ph_map, new_ph)
        return '$' + tex + '$' if tex else c
    return c


def _inline_chunk(chunk):
    """处理不含 $...$ 保护的普通文本片段，返回含 $...$ 公式的文本。"""
    if not chunk:
        return chunk
    ph_map = {}
    _counter = [0]

    def new_ph():
        while True:
            ch = chr(0xE300 + _counter[0])
            _counter[0] += 1
            if ch not in ph_map:
                return ch

    # 1) 保护填空横线 ____
    blanks = []
    def brepl(m):
        blanks.append(m.group(0))
        return chr(0xE400 + len(blanks) - 1)
    s = re.sub(r'_{2,}', brepl, chunk)

    # 2) 中文下标物理量符号 → 占位符
    def zh_repl(m):
        ph = new_ph()
        ph_map[ph] = _ZH_MAP[m.group('tok')]
        return ph
    s = _ZH_RE.sub(zh_repl, s)

    # 3) 中式状态括号 (浓)(稀)(待)(标) → 占位符
    def st_repl(m):
        ph = new_ph()
        ph_map[ph] = r'(\mathrm{' + m.group('st') + r'})'
        return ph
    s = _STATE_PAREN_RE.sub(st_repl, s)

    # 4) 填空横线后紧跟的单位（如 ____s、____m/s²、____V）→ 单位占位符
    if blanks:
        blank_class = ''.join(re.escape(chr(0xE400 + i)) for i in range(len(blanks)))
        unit_pat = re.compile(r'(?P<b>[' + blank_class + r'])(?P<sp>[ \t]*)(?P<u>' + _UNIT_ALT + r')(?![A-Za-z])')
        def bu_repl(m):
            ph = new_ph()
            ph_map[ph] = _unit_tex(m.group('u'))
            return m.group('b') + m.group('sp') + ph
        s = unit_pat.sub(bu_repl, s)

    # 5) 候选公式片段 → $...$
    out = []; pos = 0
    for m in _CAND_RE.finditer(s):
        raw = m.group(0)
        # 去掉首尾空白后定位有效范围
        ltrim = len(raw) - len(raw.lstrip(' \t'))
        rtrim = len(raw) - len(raw.rstrip(' \t'))
        start = m.start() + ltrim
        end = m.end() - rtrim
        if start >= end:
            continue
        raw_core = raw[ltrim:len(raw) - rtrim if rtrim else None]
        trimmed = _trim_candidate(raw_core)
        if not trimmed:
            continue
        # 调整起止位置到 trimmed
        ls = raw_core.find(trimmed)
        if ls < 0:
            continue
        cs = start + ls
        ce = cs + len(trimmed)
        rendered = _render_candidate(trimmed, ph_map, new_ph)
        if rendered != trimmed:
            out.append(s[pos:cs])
            out.append(rendered)
            pos = ce
            continue
        # 不可整体成式：保留原样，由后续原子级处理
        out.append(s[pos:end])
        pos = end
    out.append(s[pos:])
    s = ''.join(out)

    # 6) 原子级兜底替换（只处理 $...$ 之外的文本）
    # 6.1 剩余占位符与分数符号
    def ph_repl(m):
        return '$' + ph_map.get(m.group(0), '') + '$'
    s = _apply_outside(s, re.compile(r'[\ue300-\ue3ff]'), ph_repl)
    for frac_ch, frac_tex in (('½', r'\frac{1}{2}'), ('¼', r'\frac{1}{4}'), ('¾', r'\frac{3}{4}')):
        s = _apply_outside(s, re.compile(frac_ch), lambda m, t=frac_tex: '$' + t + '$')

    # 6.2 特殊符号词（含希腊字母组合）
    special_atomic = [
        (re.compile(r'(?<![A-Za-z0-9_])a/\(m·s⁻²\)(?![A-Za-z0-9_])'), r'$a/(\mathrm{m\cdot s^{-2}})$'),
        (re.compile(r'(?<![A-Za-z0-9_])F/N(?![A-Za-z0-9_])'), r'$F/\mathrm{N}$'),
        (re.compile(r'(?<![A-Za-z0-9_])R_A(?![A-Za-z0-9_])'), r'$R_{\mathrm{A}}$'),
        (re.compile(r'(?<![A-Za-z0-9_])R_V(?![A-Za-z0-9_])'), r'$R_{\mathrm{V}}$'),
        (re.compile(r'(?<![A-Za-z0-9_])Ksp(?![A-Za-z0-9_])'), r'$K_{\mathrm{sp}}$'),
        (re.compile(r'(?<![A-Za-z0-9_])Ka(?![A-Za-z0-9_])'), r'$K_{\mathrm{a}}$'),
        (re.compile(r'(?<![A-Za-z0-9_])Kb(?![A-Za-z0-9_])'), r'$K_{\mathrm{b}}$'),
        (re.compile(r'(?<![A-Za-z0-9_])Kw(?![A-Za-z0-9_])'), r'$K_{\mathrm{w}}$'),
        (re.compile(r'(?<![A-Za-z0-9_])pH(?![A-Za-z0-9_])'), r'$\mathrm{pH}$'),
        (re.compile(r'(?<![A-Za-z0-9_])eUc(?![A-Za-z0-9_])'), r'$eU_{\mathrm{c}}$'),
        (re.compile(r'(?<![A-Za-z0-9_])Uc(?![A-Za-z0-9_])'), r'$U_{\mathrm{c}}$'),
        (re.compile(r'νc(?![A-Za-z0-9_])'), r'$\nu_{\mathrm{c}}$'),
        (re.compile(r'(?<![A-Za-z0-9_])ΔEk(?![A-Za-z0-9_])'), r'$\Delta E_{k}$'),
        (re.compile(r'(?<![A-Za-z0-9_])ΔEp(?![A-Za-z0-9_])'), r'$\Delta E_{p}$'),
        (re.compile(r'(?<![A-Za-z0-9_])Ek(?![A-Za-z0-9_])'), r'$E_{k}$'),
        (re.compile(r'(?<![A-Za-z0-9_])Ep(?![A-Za-z0-9_])'), r'$E_{p}$'),
        (re.compile(r'(?<![A-Za-z0-9_])W0(?![A-Za-z0-9_])'), r'$W_{0}$'),
        (re.compile(r'(?<![A-Za-z0-9_])vBy(?![A-Za-z0-9_])'), r'$v_{By}$'),
        (re.compile(r'(?<![A-Za-z0-9_])vA(?![A-Za-z0-9_])'), r'$v_{A}$'),
        (re.compile(r'(?<![A-Za-z0-9_])vB(?![A-Za-z0-9_])'), r'$v_{B}$'),
        (re.compile(r'(?<![A-Za-z0-9_])hA(?![A-Za-z0-9_])'), r'$h_{A}$'),
        (re.compile(r'(?<![A-Za-z0-9_])hB(?![A-Za-z0-9_])'), r'$h_{B}$'),
        (re.compile(r'(?<![A-Za-z0-9_])yAB(?![A-Za-z0-9_])'), r'$y_{AB}$'),
        (re.compile(r'(?<![A-Za-z0-9_])yBC(?![A-Za-z0-9_])'), r'$y_{BC}$'),
    ]
    for pat, rep in special_atomic:
        s = _apply_outside(s, pat, lambda m, r=rep: r)

    # 6.3 化学式/离子（含可选系数）与电子
    species_atomic = re.compile(
        r'(?<![A-Za-z0-9_₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ⁰-⁹¹²³⁺⁻])(?P<coef>[0-9]+)?'
        r'(?P<sp>' + _SPECIES_PAT + r')(?![A-Za-z0-9_₀-₉ₙₓₖₘᵣₜₛₚᵢⱼ])'
    )
    def species_atomic_repl(m):
        tok = m.group('sp')
        if not _valid_species(tok):
            return m.group(0)
        coef = m.group('coef') or ''
        # 系数若为 0 开头且整串像编号则跳过
        return '$' + coef + _species_to_tex(tok) + '$'
    s = _apply_outside(s, species_atomic, species_atomic_repl)

    def electron_atomic_repl(m):
        return '$' + (m.group('coef') or '') + r'\mathrm{e}^{-}$'
    s = _apply_outside(s, re.compile(r'(?<![A-Za-z0-9_])(?P<coef>\d*)e⁻(?![A-Za-z0-9_])'), electron_atomic_repl)

    # 6.4 独立同位素
    isotope_atomic = re.compile(r'(?<![A-Za-z0-9_₀-₉⁰-⁹¹²³⁺⁻])(?P<sup>[⁰¹²³⁴⁵⁶⁷⁸⁹]+)(?P<el>[A-Z][a-z]?)(?![a-z])')
    def isotope_repl(m):
        return '$' + r'\mathrm{^{' + m.group('sup').translate(SUPS) + r'}' + m.group('el') + '}' + '$'
    s = _apply_outside(s, isotope_atomic, isotope_repl)

    # 6.5 数字+单位 / 角度 / 范围 / 科学计数
    def num_unit_repl(m):
        unit = m.group('u1') or m.group('u2')
        return '$' + _num_unit_tex(m.group('num'), unit) + '$'
    s = _apply_outside(s, _RE_NUM_UNIT, num_unit_repl)

    def angle_repl(m):
        tex = _num_tex(m.group('d')) + r'^{\circ}'
        if m.group('m'):
            tex += _num_tex(m.group('m')) + "'"
        return '$' + tex + '$'
    s = _apply_outside(s, _RE_ANGLE, angle_repl)

    def range_repl(m):
        if not _range_trigger(m):
            return m.group(0)
        ua, ub = m.group('ua') or '', m.group('ub') or ''
        a, b = _num_tex(m.group('a')), _num_tex(m.group('b'))
        u2 = ub or ua
        if u2 in ('%', '°'):
            ta = a + ('\\%' if ua == '%' else (r'^{\circ}' if ua == '°' else ''))
            tb = b + ('\\%' if u2 == '%' else (r'^{\circ}' if u2 == '°' else ''))
            tex = ta + r'\sim ' + tb
        elif u2 in ('℃', '°C'):
            t_unit = _unit_tex(u2)
            if ua in ('℃', '°C'):
                tex = a + r'\ ' + _unit_tex(ua) + r'\sim ' + b + r'\ ' + t_unit
            else:
                tex = a + r'\sim ' + b + r'\ ' + t_unit
        elif u2:
            tex = a + r'\sim ' + b + r'\ ' + _unit_tex(u2)
        else:
            tex = a + r'\sim ' + b
        return '$' + tex + '$'
    s = _apply_outside(s, _RE_RANGE, range_repl)

    # 6.6 带上下标/撇号/下划线/希腊字母的变量
    var_atomic = re.compile(
        r'(?<![A-Za-z0-9_])(?P<tok>(?:Δ)?[A-Za-zα-ωΑ-ΩΔ][A-Za-zα-ωΑ-Ω0-9' + SUB_CHARS + SUP_CHARS + r'′″_\']*)(?![A-Za-z0-9_])'
    )
    def var_atomic_repl(m):
        tok = m.group('tok')
        has_extra = bool(re.search(r'[0-9' + SUB_CHARS + SUP_CHARS + r'′″_\']', tok)) or tok.startswith('Δ') or any(c in GREEK for c in tok)
        if not has_extra:
            return tok
        # 排除纯英文/ID 形式（如 p05）
        if re.fullmatch(r'[a-z]\d{2}', tok):
            return tok
        tex = _var_to_tex(tok)
        if not tex:
            return tok
        return '$' + tex + '$'
    s = _apply_outside(s, var_atomic, var_atomic_repl)

    # 6.7 两字母元素符号
    def el2_repl(m):
        return r'$\mathrm{' + m.group('el') + r'}$'
    s = _apply_outside(s, _RE_EL2, el2_repl)

    # 6.8 独立希腊字母
    greek_atomic = re.compile(r'(?<![A-Za-z0-9_])(?P<g>[α-ωΑ-ΩΔΦΓΘΛΞΠΣΥΨΩ])(?![A-Za-z0-9_])')
    def greek_repl(m):
        return '$' + GREEK[m.group('g')] + '$'
    s = _apply_outside(s, greek_atomic, greek_repl)

    # 6.8b 基因型符号（AA、Aa、aa、DD、Dd、dd、SS、Ss、ss）
    genotype_atomic = re.compile(r'(?<![A-Za-z0-9_])(?:AA|Aa|aa|DD|Dd|dd|SS|Ss|ss)(?![A-Za-z0-9_])')
    def genotype_repl(m):
        return '$' + m.group(0) + '$'
    s = _apply_outside(s, genotype_atomic, genotype_repl)

    # 6.9 独立单字母变量（排除选项标记 A.、引号内字母等）
    single_atomic = re.compile(r'(?<![A-Za-z0-9_“‘"\'′])(?P<l>[A-Za-z])(?![A-Za-z0-9_.．”"\'_])')
    def single_repl(m):
        L = m.group('l')
        if L in SINGLE_ELEMENTS:
            src = m.string
            prev = src[m.start() - 1] if m.start() > 0 else ''
            nxt = src[m.end()] if m.end() < len(src) else ''
            if prev == '色' or nxt in '粉元原单化氧酸碱盐溶气固液沉离分':
                return r'$\mathrm{' + L + r'}$'
        return '$' + L + '$'
    s = _apply_outside(s, single_atomic, single_repl)

    # 6.10 独立多字母单位（表头等）；mg 及常见物理量乘积按变量乘积处理
    product_atomic = re.compile(r'(?<![A-Za-z0-9_])(?:mgh|mg|gh|pV|LC|RC|OP|OM|AC|ek|sp)(?![A-Za-z0-9_])')
    def product_repl(m):
        return '$' + m.group(0) + '$'
    s = _apply_outside(s, product_atomic, product_repl)
    unit_standalone_pat = re.compile(
        r'(?<![A-Za-z0-9_])(' + '|'.join(re.escape(u) for u in _UNIT_KEYS if len(u) > 1 and u not in ('°C', '℃', 'mg')) + r')(?![A-Za-z0-9_])'
    )
    def unit_only_repl(m):
        return '$' + _unit_tex(m.group(1)) + '$'
    s = _apply_outside(s, unit_standalone_pat, unit_only_repl)

    # 6.11 残余数学关系/运算符（中文叙述中的 ＝、×、÷、∝ 等）
    # 关系符（含全角/半角）逐个作为 OMML 符号
    for pat_str, rep in [
        (r'＝', r'$=$'), (r'(?<![A-Za-z0-9_=<>!])=(?![=])', r'$=$'),
        (r'≈', r'$\approx$'), (r'≠', r'$\neq$'), (r'≤', r'$\le$'), (r'≥', r'$\ge$'),
        (r'＜', r'$<$'), (r'＞', r'$>$'), (r'∝', r'$\propto$'),
        (r'÷', r'$\div$'), (r'(?<!×)×(?!×)', r'$\times$'),
        (r'＋', r'$+$'), (r'(?<!\+)\+(?!\+)', r'$+$'),
    ]:
        s = _apply_outside(s, re.compile(pat_str), lambda m, r=rep: r)

    # 6.12 残余箭头符号（文本流程箭头等）
    flow_ops = [
        (re.compile(r'⇌'), r'$\rightleftharpoons$'),
        (re.compile(r'→'), r'$\rightarrow$'),
        (re.compile(r'↑'), r'$\uparrow$'),
        (re.compile(r'↓'), r'$\downarrow$'),
    ]
    for pat, rep in flow_ops:
        s = _apply_outside(s, pat, lambda m, r=rep: r)

    # 7) 恢复填空横线
    def brestore(m):
        idx = ord(m.group(0)) - 0xE400
        return blanks[idx] if 0 <= idx < len(blanks) else m.group(0)
    s = re.sub(r'[\ue400-\ue4ff]', brestore, s)
    return s


def _apply_outside(text, pattern, repl):
    """仅对不在 $...$ 公式内的片段执行替换。"""
    parts = re.split(r'(\$[^$]+\$)', text)
    for i in range(0, len(parts), 2):
        parts[i] = pattern.sub(repl, parts[i])
    return ''.join(parts)


def _texify_no_dollars(seg):
    if not seg:
        return seg
    # 先处理化学反应条件箭头与可逆/生成箭头方程式
    seg = _wrap_condition_arrows(seg)
    seg = _wrap_arrow_equations(seg)
    parts = re.split(r'(\$[^$]+\$)', seg)
    for i in range(0, len(parts), 2):
        parts[i] = _inline_chunk(parts[i])
    return ''.join(parts)


@lru_cache(maxsize=8192)
def _texify_cached(text):
    if not text:
        return text
    # 书籍内部图片编号等纯 ID，不当作公式
    if re.fullmatch(r'[a-z]\d{2}', text):
        return text
    if '$' in text:
        parts = re.split(r'(\$[^$]+\$)', text)
        for i in range(0, len(parts), 2):
            parts[i] = _texify_no_dollars(parts[i])
        return ''.join(parts)
    return _texify_no_dollars(text)


def texify(text):
    if not text:
        return text
    return _texify_cached(text)


def normalize_inline_chem(text):
    """兜底函数：texify 已将所有化学式/离子渲染为 OMML，此处保持原样。"""
    return text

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
    if root_o.tag.endswith('oMathPara'):
        maths = root_o.findall('{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath')
        root_o = maths[0] if maths else root_o
    xml = etree.tostring(root_o, encoding='unicode')
    _omml_cache[latex] = xml
    return xml

if __name__ == '__main__':
    samples = [
        '向盛有4 mL 0.1 mol/L CuSO₄溶液的试管中滴加氨水，得到[Cu(NH₃)₄]²⁺。',
        'FeCl₃饱和溶液滴入沸水中，Fe³⁺水解生成Fe(OH)₃胶体：FeCl₃＋3H₂O —Δ→ Fe(OH)₃(胶体)＋3HCl。',
        '钠是活泼金属，易与O₂、H₂O反应；常温下生成白色Na₂O。',
        'NO、NO₂与O₂、H₂O反应的计量关系。',
        'Eₖ-ν图像；Fₙ-ω²；P损＝I²R线；Ksp(AgCl)＞Ksp(AgI)。',
        'A基因频率=30%+60%×1/2=60%，a=40%；AA∶Aa=1∶2。',
        '用简易量热计测反应前后温度差ΔT，Q＝cmΔT；c＝4.18 J/(g·℃)。',
        '测得T=____s；v0=____m/s；E=____V；质量分数为5%的H₂O₂溶液。',
        'F/N：0.10；a/(m·s⁻²)：0.20；A、B两组；A. 先释放小车',
        '误差分析：外接法E测<E真、r测<r真；内接法E测＝E真、r测>r真。',
        '若考虑连接管中气体体积V₀，则V＝lS＋V₀，p-1/(lS＋V₀)图像过原点。',
        '浓溶液稀释：c(浓)·V(浓)＝c(稀)·V(稀)（溶质的物质的量不变）。',
        '误差分析依据c待＝c标V标/V待：V标偏大则c待偏大。',
        '稀硝酸：3Cu＋8HNO₃(稀)＝3Cu(NO₃)₂＋2NO↑＋4H₂O。',
        '由R=ρL/S、S=πd²/4得ρ=πRd²/(4L)；R=U/I=5.0 Ω。',
        'Q＝cmΔT≈4.18×100×3.4×10⁻³ kJ≈1.42 kJ；n(H₂O)＝0.025 mol。',
    ]
    for t in samples:
        print('IN :', t)
        print('OUT:', texify(t))
        print()
