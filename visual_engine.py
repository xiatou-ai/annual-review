"""Pure-stdlib OOXML native vector diagram & chart engine for V029 Annual Review.
Supports all 24 themes (A-X), 6 built-in visual layouts (donut, rank, flow, arch,
pillars, matrix), and the AI-driven freeform `canvas` layout with automatic Design Tokens.
100% compatible with Apple Keynote, Microsoft PowerPoint, and WPS Office."""
import math
import re
import unicodedata
from xml.etree import ElementTree as ET

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"

# =============================================================================
# 24-THEME DESIGN TOKENS (100% aligned with Slides 1-9 of themes A through X)
# =============================================================================
THEME_TOKENS = {
    "A": {
        "name": "刻度", "dark": False, "bg": "#F5F4EF", "card": "#FFFFFF", "card_alt": "#EAE8E1",
        "border": "#D8D5CC", "border_a": 100, "ink": "#111215", "sub": "#4E5158", "muted": "#7D8087",
        "accent": "#E83E00", "accent2": "#1A1C21", "accent_soft": "#FCECE6", "on_accent": "#FFFFFF",
        "dark_card": "#14161A", "dark_ink": "#F6F5F0", "radius": 0.0,
        "dl": "Helvetica Neue", "de": "PingFang SC", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#E83E00", "#1A1C21", "#575B66", "#989CA6", "#C8C6BE", "#FF7847"],
        "motto": "CLARITY  ·  PRECISION  ·  VELOCITY", "code": "SWISS NEO-GRID // 2026",
    },
    "B": {
        "name": "上坡", "dark": False, "bg": "#F4F6F0", "card": "#FFFFFF", "card_alt": "#E7EEE2",
        "border": "#D1DEC8", "border_a": 100, "ink": "#0D2419", "sub": "#3D5549", "muted": "#6D8377",
        "accent": "#236932", "accent2": "#0F291C", "accent_soft": "#E2F1E0", "on_accent": "#FFFFFF",
        "dark_card": "#0F241B", "dark_ink": "#F4F7F2", "radius": 0.04,
        "dl": "Avenir Next", "de": "PingFang SC", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#236932", "#0F291C", "#52915E", "#8FB896", "#C3D8C5", "#65A30D"],
        "motto": "MOMENTUM  ·  GROWTH  ·  COMMUNITY", "code": "ALPINE EDITORIAL // 2026",
    },
    "C": {
        "name": "折页", "dark": False, "bg": "#FAF6EE", "card": "#FFFDF9", "card_alt": "#F1E9DC",
        "border": "#DDD1BE", "border_a": 100, "ink": "#201713", "sub": "#584940", "muted": "#8A7A6E",
        "accent": "#B8281D", "accent2": "#B89056", "accent_soft": "#F7E5E2", "on_accent": "#FFFFFF",
        "dark_card": "#241813", "dark_ink": "#FBF6EE", "radius": 0.025,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#B8281D", "#B89056", "#4A362C", "#8C7466", "#C9B9A7", "#D95D39"],
        "motto": "CRAFT  ·  STRUCTURE  ·  EXCELLENCE", "code": "IMPERIAL PAPER // 2026",
    },
    "D": {
        "name": "极光", "dark": True, "bg": "#080E1A", "card": "#0E1627", "card_alt": "#15213A",
        "border": "#60A5FA", "border_a": 24, "ink": "#F3F7FD", "sub": "#A9B8D1", "muted": "#6C7E9C",
        "accent": "#38BDF8", "accent2": "#818CF8", "accent_soft": "#122B46", "on_accent": "#06111E",
        "dark_card": "#13223E", "dark_ink": "#F3F7FD", "radius": 0.045,
        "dl": "Helvetica Neue", "de": "PingFang SC", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#38BDF8", "#818CF8", "#2DD4BF", "#60A5FA", "#475569", "#A78BFA"],
        "motto": "SYSTEMS  ·  CLARITY  ·  VELOCITY", "code": "OBSIDIAN KEYNOTE // 2026",
    },
    "E": {
        "name": "远岫", "dark": False, "bg": "#F6F1E6", "card": "#FBF8F0", "card_alt": "#EDE5D2",
        "border": "#C9BA9B", "border_a": 100, "ink": "#102E2A", "sub": "#3E5954", "muted": "#748680",
        "accent": "#A83226", "accent2": "#1D5E54", "accent_soft": "#F3E4DF", "on_accent": "#FBF8F0",
        "dark_card": "#10302B", "dark_ink": "#F8F3E8", "radius": 0.0,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#1D5E54", "#A83226", "#B58D4E", "#5B7E77", "#B8B09C", "#2F7D6F"],
        "motto": "青绿雅韵  ·  年度述职画册", "code": "CELADON MONOGRAPH // 2026",
    },
    "F": {
        "name": "静奢", "dark": False, "bg": "#F8F5F0", "card": "#FFFDFB", "card_alt": "#EFE9E1",
        "border": "#DED4C8", "border_a": 100, "ink": "#1D1519", "sub": "#5C4D55", "muted": "#8F7D87",
        "accent": "#7A203A", "accent2": "#B58E5A", "accent_soft": "#F5E7EC", "on_accent": "#FAF6F0",
        "dark_card": "#23141E", "dark_ink": "#FAF6F0", "radius": 0.02,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#7A203A", "#B58E5A", "#4A3642", "#9A848E", "#CFC2C7", "#A33B59"],
        "motto": "TIMELESS  ·  DISCERNMENT  ·  VALUE", "code": "QUIET LUXURY // 2026",
    },
    "G": {
        "name": "蓝图", "dark": False, "bg": "#F4F7FC", "card": "#FFFFFF", "card_alt": "#EBF2FF",
        "border": "#D6E1F0", "border_a": 100, "ink": "#0B1E3D", "sub": "#445875", "muted": "#647899",
        "accent": "#1A56DB", "accent2": "#0284C7", "accent_soft": "#EBF2FF", "on_accent": "#FFFFFF",
        "dark_card": "#0D2142", "dark_ink": "#F4F8FF", "radius": 0.035,
        "dl": "Avenir Next", "de": "PingFang SC", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#1A56DB", "#0284C7", "#0F766E", "#64748B", "#B8CBE6", "#3B82F6"],
        "motto": "STRATEGY  ·  EXECUTION  ·  MEASURABLE IMPACT", "code": "BLUEPRINT CONSULTING // 2026",
    },
    "H": {
        "name": "陶土", "dark": False, "bg": "#F7F2EA", "card": "#FFFDF9", "card_alt": "#EBE3D5",
        "border": "#DDD3C4", "border_a": 100, "ink": "#1F1A17", "sub": "#5C5249", "muted": "#84786C",
        "accent": "#C45335", "accent2": "#4A6B5D", "accent_soft": "#F7E6DF", "on_accent": "#FFFFFF",
        "dark_card": "#2A231E", "dark_ink": "#F6F1E9", "radius": 0.06,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#C45335", "#4A6B5D", "#C89551", "#8C7A6B", "#CFC5B6", "#DE6E4B"],
        "motto": "CRAFT  ·  WARMTH  ·  ENDURING VALUE", "code": "TERRACOTTA ARCHIVE // 2026",
    },
    "I": {
        "name": "钛金", "dark": True, "bg": "#0F1014", "card": "#17181F", "card_alt": "#21222C",
        "border": "#D8B46C", "border_a": 28, "ink": "#F4F1EA", "sub": "#B8B3A7", "muted": "#8B867C",
        "accent": "#D8B46C", "accent2": "#9A7B3E", "accent_soft": "#2A2418", "on_accent": "#111216",
        "dark_card": "#1D1F28", "dark_ink": "#F4F1EA", "radius": 0.015,
        "dl": "Helvetica Neue", "de": "PingFang SC", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#D8B46C", "#E5D3A8", "#9A7B3E", "#6F6B62", "#45433E", "#F0CF85"],
        "motto": "PRECISION  ·  AUTHORITY  ·  PERFORMANCE", "code": "TITANIUM FLAGSHIP // 2026",
    },
    "J": {
        "name": "棱镜", "dark": False, "bg": "#F6F8FC", "card": "#FFFFFF", "card_alt": "#EEF2FF",
        "border": "#DCE3F2", "border_a": 100, "ink": "#0F172A", "sub": "#475569", "muted": "#64748B",
        "accent": "#4F46E5", "accent2": "#06B6D4", "accent_soft": "#EEF2FF", "on_accent": "#FFFFFF",
        "dark_card": "#141D38", "dark_ink": "#F8FAFF", "radius": 0.055,
        "dl": "Helvetica Neue", "de": "PingFang SC", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#4F46E5", "#06B6D4", "#8B5CF6", "#64748B", "#CBD5E1", "#2563EB"],
        "motto": "CLARITY  ·  VELOCITY  ·  INTELLIGENCE", "code": "PRISM STUDIO // 2026",
    },
    "K": {
        "name": "金融", "dark": False, "bg": "#F7F4EC", "card": "#FFFFFF", "card_alt": "#F2EDE2",
        "border": "#D9D2C4", "border_a": 100, "ink": "#14221D", "sub": "#44544E", "muted": "#6F7F79",
        "accent": "#0F513E", "accent2": "#B88C3D", "accent_soft": "#E6F0EC", "on_accent": "#FFFFFF",
        "dark_card": "#0D2B22", "dark_ink": "#FBF7EF", "radius": 0.03,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#0F513E", "#B88C3D", "#2E735D", "#6F857D", "#C4CFC9", "#D4A855"],
        "motto": "CAPITAL  ·  DISCIPLINE  ·  VALUE", "code": "PRIVATE BANKING // 2026",
    },
    "L": {
        "name": "红绸", "dark": False, "bg": "#FBF7F0", "card": "#FFFFFF", "card_alt": "#F6EFE4",
        "border": "#E3D6C8", "border_a": 100, "ink": "#241412", "sub": "#5C4743", "muted": "#8A736E",
        "accent": "#9E1F1C", "accent2": "#C69542", "accent_soft": "#FAEAE7", "on_accent": "#FFFFFF",
        "dark_card": "#7F1715", "dark_ink": "#FFFBF4", "radius": 0.03,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#9E1F1C", "#C69542", "#5C3530", "#9E7E75", "#D9C7BE", "#C93B32"],
        "motto": "MISSION  ·  DELIVERY  ·  EXCELLENCE", "code": "ANNUAL REPORT // 2026",
    },
    "M": {
        "name": "极简", "dark": False, "bg": "#FAFAFB", "card": "#FFFFFF", "card_alt": "#F0F1F4",
        "border": "#D8DBE2", "border_a": 100, "ink": "#0E0F12", "sub": "#4D515B", "muted": "#7B808A",
        "accent": "#111216", "accent2": "#525763", "accent_soft": "#ECEEF2", "on_accent": "#FFFFFF",
        "dark_card": "#141519", "dark_ink": "#F8F9FA", "radius": 0.0,
        "dl": "Helvetica Neue", "de": "PingFang SC", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#111216", "#4A4E59", "#7C818E", "#AEB3BF", "#D8DBE2", "#2C2F38"],
        "motto": "FORM  ·  FUNCTION  ·  ESSENCE", "code": "MINIMAL MONO // 2026",
    },
    "N": {
        "name": "海洋", "dark": False, "bg": "#F3F9FC", "card": "#FFFFFF", "card_alt": "#EBF4F9",
        "border": "#CFE2EE", "border_a": 100, "ink": "#0B2538", "sub": "#435D70", "muted": "#6D8799",
        "accent": "#0284C7", "accent2": "#0D9488", "accent_soft": "#E5F5FD", "on_accent": "#FFFFFF",
        "dark_card": "#0B3B58", "dark_ink": "#F4FBFF", "radius": 0.04,
        "dl": "Avenir Next", "de": "PingFang SC", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#0284C7", "#0D9488", "#0369A1", "#6495B0", "#B9D7E8", "#38BDF8"],
        "motto": "SPEED  ·  SCALE  ·  RELIABILITY", "code": "CLOUD ENTERPRISE // 2026",
    },
    "O": {
        "name": "赛博", "dark": True, "bg": "#080F0D", "card": "#0E1714", "card_alt": "#13221D",
        "border": "#34D399", "border_a": 26, "ink": "#ECFDF5", "sub": "#A7C7BA", "muted": "#6A8D7F",
        "accent": "#34D399", "accent2": "#22D3EE", "accent_soft": "#102E24", "on_accent": "#061510",
        "dark_card": "#13261F", "dark_ink": "#ECFDF5", "radius": 0.02,
        "dl": "Helvetica Neue", "de": "PingFang SC", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#34D399", "#22D3EE", "#10B981", "#4B7F6E", "#29473E", "#6EE7B7"],
        "motto": "LATENCY  ·  THROUGHPUT  ·  SCALE", "code": "TERMINAL CORE // 2026",
    },
    "P": {
        "name": "星云", "dark": True, "bg": "#0D091B", "card": "#171232", "card_alt": "#211A45",
        "border": "#C084FC", "border_a": 28, "ink": "#F7F4FF", "sub": "#C4B9DE", "muted": "#8B7FA8",
        "accent": "#C084FC", "accent2": "#EC4899", "accent_soft": "#2B1B4E", "on_accent": "#120A24",
        "dark_card": "#1F1742", "dark_ink": "#F7F4FF", "radius": 0.055,
        "dl": "Helvetica Neue", "de": "PingFang SC", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#C084FC", "#EC4899", "#818CF8", "#6366F1", "#4A3F73", "#F472B6"],
        "motto": "GROWTH  ·  CRAFT  ·  MOMENTUM", "code": "NEBULA KEYNOTE // 2026",
    },
    "Q": {
        "name": "晶格", "dark": False, "bg": "#F4F6FA", "card": "#FFFFFF", "card_alt": "#EEF2F6",
        "border": "#D5DDE8", "border_a": 100, "ink": "#0F172A", "sub": "#475569", "muted": "#64748B",
        "accent": "#D97706", "accent2": "#1E3A5F", "accent_soft": "#FEF3C7", "on_accent": "#FFFFFF",
        "dark_card": "#101B2D", "dark_ink": "#F8FAFC", "radius": 0.035,
        "dl": "Avenir Next", "de": "PingFang SC", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#D97706", "#1E3A5F", "#F59E0B", "#64748B", "#CBD5E1", "#0F766E"],
        "motto": "DATA  ·  ATTRIBUTION  ·  RETURN", "code": "BI ANALYTICS // 2026",
    },
    "R": {
        "name": "绯樱", "dark": False, "bg": "#FDF7F8", "card": "#FFFDFC", "card_alt": "#F3E4E6",
        "border": "#E2CBD0", "border_a": 100, "ink": "#29151E", "sub": "#5C454F", "muted": "#8C757F",
        "accent": "#B54865", "accent2": "#6E4B5A", "accent_soft": "#F7E6EA", "on_accent": "#FFFFFF",
        "dark_card": "#4D2030", "dark_ink": "#FFF8FA", "radius": 0.055,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#B54865", "#6E4B5A", "#D97B93", "#9F848F", "#DECBD1", "#8C334B"],
        "motto": "TASTE  ·  STORY  ·  RESONANCE", "code": "ROSE ATELIER // 2026",
    },
    "S": {
        "name": "抹茶", "dark": False, "bg": "#F7F8F2", "card": "#FCFCF8", "card_alt": "#E6ECD9",
        "border": "#D2DBC2", "border_a": 100, "ink": "#1C241B", "sub": "#4E594C", "muted": "#7A8577",
        "accent": "#527336", "accent2": "#8C6D46", "accent_soft": "#E9F0DF", "on_accent": "#FFFFFF",
        "dark_card": "#2B3B1E", "dark_ink": "#F7F8F2", "radius": 0.05,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#527336", "#8C6D46", "#7A995E", "#A3AC99", "#CFD6C5", "#3A5424"],
        "motto": "BALANCE  ·  CULTURE  ·  GROWTH", "code": "KYOTO ZEN // 2026",
    },
    "T": {
        "name": "丹宁", "dark": False, "bg": "#F8F4EC", "card": "#FDFBF6", "card_alt": "#EDE6D6",
        "border": "#D8CEBA", "border_a": 100, "ink": "#182336", "sub": "#4B5668", "muted": "#7A8392",
        "accent": "#1F3B63", "accent2": "#C97D22", "accent_soft": "#E5ECF5", "on_accent": "#FFFFFF",
        "dark_card": "#142744", "dark_ink": "#FDFBF6", "radius": 0.04,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#1F3B63", "#C97D22", "#3B6294", "#828DA0", "#CBC5B7", "#E0973E"],
        "motto": "CRAFT  ·  CURIOSITY  ·  DEPTH", "code": "DENIM ISSUE // 2026",
    },
    "U": {
        "name": "熔岩", "dark": True, "bg": "#0F1013", "card": "#17181C", "card_alt": "#22232A",
        "border": "#EF233C", "border_a": 32, "ink": "#FFFFFF", "sub": "#B8BAC4", "muted": "#7E818C",
        "accent": "#EF233C", "accent2": "#FB923C", "accent_soft": "#34141A", "on_accent": "#FFFFFF",
        "dark_card": "#20171B", "dark_ink": "#FFFFFF", "radius": 0.0,
        "dl": "Helvetica Neue", "de": "PingFang SC", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#EF233C", "#FB923C", "#F43F5E", "#7E818C", "#3A3C46", "#FCA5A5"],
        "motto": "DRIVE  ·  SPEED  ·  BREAKTHROUGH", "code": "KINETIC APEX // 2026",
    },
    "V": {
        "name": "湖蓝", "dark": False, "bg": "#F2F7FA", "card": "#FFFFFF", "card_alt": "#E4F2F4",
        "border": "#CFE0EA", "border_a": 100, "ink": "#132634", "sub": "#486070", "muted": "#738B9B",
        "accent": "#1E6F78", "accent2": "#D97757", "accent_soft": "#E4F2F4", "on_accent": "#FFFFFF",
        "dark_card": "#153242", "dark_ink": "#F2F7FA", "radius": 0.05,
        "dl": "Avenir Next", "de": "PingFang SC", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#1E6F78", "#D97757", "#3D969E", "#7B98A6", "#C4D6E0", "#0F525A"],
        "motto": "TRUST  ·  SERVICE  ·  LONGEVITY", "code": "NORDIC STUDIO // 2026",
    },
    "W": {
        "name": "鎏金", "dark": False, "bg": "#FAF7F1", "card": "#FDFBF7", "card_alt": "#EFE8DA",
        "border": "#DCD2BE", "border_a": 100, "ink": "#1E1915", "sub": "#584F45", "muted": "#8A8073",
        "accent": "#A67C2E", "accent2": "#2E2822", "accent_soft": "#F4ECD9", "on_accent": "#FFFFFF",
        "dark_card": "#231E19", "dark_ink": "#FAF7F1", "radius": 0.03,
        "dl": "Georgia", "de": "STZhongsong", "bl": "Helvetica Neue", "be": "PingFang SC",
        "series": ["#A67C2E", "#2E2822", "#C9A154", "#8A8073", "#D6CCB9", "#7D5B1C"],
        "motto": "PRESTIGE  ·  GROWTH  ·  CRAFT", "code": "IVORY ATELIER // 2026",
    },
    "X": {
        "name": "晨曦", "dark": False, "bg": "#FFF9F5", "card": "#FFFFFF", "card_alt": "#FFF0E6",
        "border": "#F2D7C6", "border_a": 100, "ink": "#1F1612", "sub": "#5E4B42", "muted": "#8F7A70",
        "accent": "#EA580C", "accent2": "#EC4899", "accent_soft": "#FFF0E6", "on_accent": "#FFFFFF",
        "dark_card": "#2B1810", "dark_ink": "#FFF9F5", "radius": 0.06,
        "dl": "Avenir Next", "de": "PingFang SC", "bl": "Avenir Next", "be": "PingFang SC",
        "series": ["#EA580C", "#EC4899", "#8B5CF6", "#F59E0B", "#E2C9BC", "#FB923C"],
        "motto": "ENERGY  ·  STORY  ·  IMPACT", "code": "SUNRISE KEYNOTE // 2026",
    },
}


# =============================================================================
# PURE STDLIB OOXML PRIMITIVE BUILDERS (1920x1080 px, 1px = 6350 EMU)
# =============================================================================
def _emu(v):
    return int(round(v * 6350))


def _hex(c):
    return c.lstrip("#").upper()


def _luma(c):
    h = _hex(c)
    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contrast_ink(bg_hex, dark_ink="#0E131F", light_ink="#FFFFFF"):
    return dark_ink if _luma(bg_hex) > 0.52 else light_ink


def _bright_accent(tok):
    """Ensure accent text/rules placed on dark_card always have crisp high contrast."""
    c = tok["accent"]
    if _luma(c) >= 0.34:
        return c
    h = _hex(c)
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    # Blend toward luminous warm/cool white for dark-surface readability
    r2 = min(255, int(r + (255 - r) * 0.52))
    g2 = min(255, int(g + (255 - g) * 0.56))
    b2 = min(255, int(b + (255 - b) * 0.62))
    return f"#{r2:02X}{g2:02X}{b2:02X}"


def _esc(s):
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _units(text):
    t = 0.0
    for c in str(text):
        if unicodedata.east_asian_width(c) in "WF":
            t += 1.02
        elif c in " .,':;il!|":
            t += 0.34
        elif c.isdigit():
            t += 0.62
        else:
            t += 0.74
    return t


def _wrap_text(text, box_w_px, font_pt, max_lines=3):
    """Smart CJK-friendly line wrap that never splits numbers/ASCII words mid-token."""
    text = str(text or "").strip()
    if not text:
        return [""]
    if "\n" in text:
        return text.split("\n")[:max_lines]
    # 1 pt = 2 logical px on 1920x1080 (960pt wide)
    cap = max(3.5, (box_w_px * 0.90) / (font_pt * 2.0))
    if _units(text) <= cap:
        return [text]
    # Tokenize into ASCII words/numbers (with trailing %) and single CJK chars
    tokens = re.findall(r'[A-Za-z0-9][A-Za-z0-9.,+/%-]*|.', text)
    lines = []
    cur = ""
    for tok_s in tokens:
        if cur and _units(cur + tok_s) > cap and len(lines) < max_lines - 1:
            if tok_s in "，。！？、：”）】％%,.;":
                cur += tok_s
                continue
            lines.append(cur.rstrip())
            cur = tok_s.lstrip()
        else:
            cur += tok_s
    if cur:
        lines.append(cur.rstrip())
    return lines


def _fit_pt(text, box_w_px, box_h_px, max_pt, min_pt=10.0, max_lines=3):
    pt = float(max_pt)
    while pt > min_pt:
        lines = _wrap_text(text, box_w_px, pt, max_lines)
        need_h = len(lines) * pt * 2.0 * 1.28
        max_w = max(_units(ln) for ln in lines) * pt * 2.0
        if need_h <= box_h_px * 0.94 and max_w <= box_w_px * 0.96:
            return pt, lines
        pt -= 1.0
    return min_pt, _wrap_text(text, box_w_px, min_pt, max_lines)


def _fill_xml(color, alpha=100):
    if not color:
        return "<a:noFill/>"
    h = _hex(color)
    if alpha < 100:
        return f'<a:solidFill><a:srgbClr val="{h}"><a:alpha val="{int(alpha * 1000)}"/></a:srgbClr></a:solidFill>'
    return f'<a:solidFill><a:srgbClr val="{h}"/></a:solidFill>'


def _line_xml(color, w_pt=1.0, alpha=100, dash=None):
    if not color:
        return "<a:ln><a:noFill/></a:ln>"
    h = _hex(color)
    w = int(round(w_pt * 12700))
    d = f'<a:prstDash val="{dash}"/>' if dash else ""
    if alpha < 100:
        return f'<a:ln w="{w}"><a:solidFill><a:srgbClr val="{h}"><a:alpha val="{int(alpha * 1000)}"/></a:srgbClr></a:solidFill>{d}</a:ln>'
    return f'<a:ln w="{w}"><a:solidFill><a:srgbClr val="{h}"/></a:solidFill>{d}</a:ln>'


def _txbody_xml(lines, lat, ea, pt, color, bold=False, align="l", valign="t",
                pad_l=14, pad_r=14, pad_t=10, pad_b=10, spc=0, line_sp=124):
    algn_map = {"l": "l", "left": "l", "c": "ctr", "center": "ctr", "r": "r", "right": "r"}
    anc_map = {"t": "t", "top": "t", "m": "ctr", "middle": "ctr", "c": "ctr", "b": "b", "bottom": "b"}
    al = algn_map.get(align, "l")
    an = anc_map.get(valign, "t")
    sz = int(round(pt * 100))
    b_val = "1" if bold else "0"
    spc_attr = f' spc="{int(spc)}"' if spc else ""
    h = _hex(color)
    ps = []
    for ln in lines:
        ps.append(
            f'<a:p><a:pPr algn="{al}"><a:lnSpc><a:spcPct val="{int(line_sp * 1000)}"/></a:lnSpc></a:pPr>'
            f'<a:r><a:rPr lang="zh-CN" sz="{sz}" b="{b_val}"{spc_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{h}"/></a:solidFill>'
            f'<a:latin typeface="{_esc(lat)}"/><a:ea typeface="{_esc(ea)}"/><a:cs typeface="{_esc(lat)}"/>'
            f'</a:rPr><a:t>{_esc(ln)}</a:t></a:r></a:p>'
        )
    return (
        f'<p:txBody><a:bodyPr wrap="square" lIns="{_emu(pad_l)}" tIns="{_emu(pad_t)}" '
        f'rIns="{_emu(pad_r)}" bIns="{_emu(pad_b)}" anchor="{an}" anchorCtr="0"/>'
        f'<a:lstStyle/>{"".join(ps)}</p:txBody>'
    )


class CanvasBuilder:
    """Appends crisp native OOXML shapes directly to a slide <p:spTree>."""

    def __init__(self, sp_tree, tok, start_id=5000, parser=None):
        self.tree = sp_tree
        self.tok = tok
        self.nid = start_id
        self.parser = parser or ET.fromstring

    def _next_id(self):
        self.nid += 1
        return self.nid

    def _append(self, xml_str):
        el = self.parser(xml_str)
        self.tree.append(el)
        return el

    def shape(self, prst, x, y, w, h, fill=None, fill_a=100, line=None, line_w=1.0,
              line_a=100, dash=None, radius=None, rot_deg=0, name="viz"):
        sid = self._next_id()
        av = ""
        if prst == "roundRect" and radius is not None:
            av = f'<a:gd name="adj" fmla="val {int(round(radius * 100000))}"/>'
        rot_attr = f' rot="{int(round(rot_deg * 60000))}"' if rot_deg else ""
        xml_s = (
            f'<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<p:nvSpPr><p:cNvPr id="{sid}" name="{_esc(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm{rot_attr}><a:off x="{_emu(x)}" y="{_emu(y)}"/>'
            f'<a:ext cx="{max(6350, _emu(w))}" cy="{max(6350, _emu(h))}"/></a:xfrm>'
            f'<a:prstGeom prst="{prst}"><a:avLst>{av}</a:avLst></a:prstGeom>'
            f'{_fill_xml(fill, fill_a)}{_line_xml(line, line_w, line_a, dash)}<a:effectLst/></p:spPr>'
            f'<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/></a:p></p:txBody>'
            f'</p:sp>'
        )
        return self._append(xml_s)

    def rect(self, x, y, w, h, fill=None, fill_a=100, line=None, line_w=1.0,
             line_a=100, dash=None, radius=None, name="viz"):
        if radius and radius > 0:
            return self.shape("roundRect", x, y, w, h, fill, fill_a, line, line_w, line_a, dash, radius, name=name)
        return self.shape("rect", x, y, w, h, fill, fill_a, line, line_w, line_a, dash, name=name)

    def oval(self, x, y, w, h, fill=None, fill_a=100, line=None, line_w=1.0, line_a=100, name="viz"):
        return self.shape("ellipse", x, y, w, h, fill, fill_a, line, line_w, line_a, name=name)

    def text(self, x, y, w, h, text, pt=15, color=None, bold=False, disp=False,
             align="l", valign="t", pad_l=4, pad_r=4, pad_t=2, pad_b=2,
             max_lines=3, spc=0, autofit=True, name="viz_txt"):
        sid = self._next_id()
        lat = self.tok["dl"] if disp else self.tok["bl"]
        ea = self.tok["de"] if disp else self.tok["be"]
        col = color or self.tok["ink"]
        if autofit:
            fit_p, lines = _fit_pt(text, max(20, w - pad_l - pad_r), max(16, h - pad_t - pad_b), pt, max(9.5, pt * 0.62), max_lines)
        else:
            fit_p, lines = pt, str(text).split("\n")
        tx = _txbody_xml(lines, lat, ea, fit_p, col, bold, align, valign, pad_l, pad_r, pad_t, pad_b, spc)
        xml_s = (
            f'<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<p:nvSpPr><p:cNvPr id="{sid}" name="{_esc(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{_emu(x)}" y="{_emu(y)}"/>'
            f'<a:ext cx="{max(6350, _emu(w))}" cy="{max(6350, _emu(h))}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></p:spPr>'
            f'{tx}</p:sp>'
        )
        return self._append(xml_s)

    def polygon(self, pts, fill=None, fill_a=100, line=None, line_w=1.0, line_a=100, name="viz_poly"):
        """Apple Keynote / PowerPoint / WPS verified exact a:custGeom polygon."""
        sid = self._next_id()
        min_x = min(p[0] for p in pts)
        max_x = max(p[0] for p in pts)
        min_y = min(p[1] for p in pts)
        max_y = max(p[1] for p in pts)
        ox, oy = _emu(min_x), _emu(min_y)
        w_emu = max(6350, _emu(max_x - min_x))
        h_emu = max(6350, _emu(max_y - min_y))
        cmds = []
        for i, (px_, py_) in enumerate(pts):
            ex = _emu(px_ - min_x)
            ey = _emu(py_ - min_y)
            tag = "moveTo" if i == 0 else "lnTo"
            cmds.append(f'<a:{tag}><a:pt x="{ex}" y="{ey}"/></a:{tag}>')
        cmds.append("<a:close/>")
        xml_s = (
            f'<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<p:nvSpPr><p:cNvPr id="{sid}" name="{_esc(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{ox}" y="{oy}"/><a:ext cx="{w_emu}" cy="{h_emu}"/></a:xfrm>'
            f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
            f'<a:pathLst><a:path w="{w_emu}" h="{h_emu}">{"".join(cmds)}</a:path></a:pathLst></a:custGeom>'
            f'{_fill_xml(fill, fill_a)}{_line_xml(line, line_w, line_a)}<a:effectLst/></p:spPr>'
            f'<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/></a:p></p:txBody>'
            f'</p:sp>'
        )
        return self._append(xml_s)

    def arrow(self, x1, y1, x2, y2, color=None, thick=4.0, head=14.0, alpha=100, label=None):
        """Crisp geometric arrow at ANY angle (horizontal, vertical, or diagonal)."""
        col = color or self.tok["accent"]
        dx, dy = x2 - x1, y2 - y1
        dist = math.hypot(dx, dy)
        if dist < 4:
            return
        ux, uy = dx / dist, dy / dist
        nx, ny = -uy, ux
        shaft_end = max(0.0, dist - head)
        ht = thick / 2.0
        hw = head * 0.56
        p1 = (x1 + nx * ht, y1 + ny * ht)
        p2 = (x1 + ux * shaft_end + nx * ht, y1 + uy * shaft_end + ny * ht)
        p3 = (x1 + ux * shaft_end + nx * hw, y1 + uy * shaft_end + ny * hw)
        p4 = (x2, y2)
        p5 = (x1 + ux * shaft_end - nx * hw, y1 + uy * shaft_end - ny * hw)
        p6 = (x1 + ux * shaft_end - nx * ht, y1 + uy * shaft_end - ny * ht)
        p7 = (x1 - nx * ht, y1 - ny * ht)
        self.polygon([p1, p2, p3, p4, p5, p6, p7], fill=col, fill_a=alpha, name="viz_arrow")
        if label:
            mx, my = (x1 + x2) / 2.0, (y1 + y2) / 2.0
            self.rect(mx - 64, my - 18, 128, 32, fill=self.tok["card"], fill_a=96,
                      line=col, line_w=0.8, line_a=55, radius=0.45)
            self.text(mx - 60, my - 17, 120, 30, label, pt=10.5, color=col, bold=True, align="c", valign="m", max_lines=1)

    def donut_slices(self, cx, cy, r_out, r_in, items, gap_deg=1.8):
        """Draw crisp vector annular sectors with subtle breathing gaps."""
        vals = [max(0.0, float(v)) for _, v in items]
        tot = sum(vals)
        if tot <= 0:
            return
        cols = self.tok["series"]
        ang = -90.0
        for idx, (_, v) in enumerate(items):
            sweep = 360.0 * v / tot
            if sweep <= 0.5:
                continue
            g = min(gap_deg, sweep * 0.18) if len(items) > 1 else 0.0
            s_deg = ang + g / 2.0
            e_deg = ang + sweep - g / 2.0
            steps = max(14, int(abs(e_deg - s_deg) / 3.0))
            pts = []
            for i in range(steps + 1):
                rad = math.radians(s_deg + (e_deg - s_deg) * i / steps)
                pts.append((cx + r_out * math.cos(rad), cy + r_out * math.sin(rad)))
            for i in range(steps + 1):
                rad = math.radians(e_deg - (e_deg - s_deg) * i / steps)
                pts.append((cx + r_in * math.cos(rad), cy + r_in * math.sin(rad)))
            self.polygon(pts, fill=cols[idx % len(cols)], name=f"donut_s{idx}")
            ang += sweep

    def tone_colors(self, tone):
        """Map semantic tone -> (fill, fill_a, border, border_a, title_col, body_col)."""
        t = self.tok
        if tone == "accent":
            return t["accent"], 100, t["accent"], 100, t["on_accent"], t["on_accent"]
        if tone == "accent2":
            on2 = "#111216" if t["dark"] and t["accent2"].upper() in ("#22D3EE", "#E5D3A8", "#FB923C") else "#FFFFFF"
            return t["accent2"], 100, t["accent2"], 100, on2, on2
        if tone == "soft":
            return t["accent_soft"], 96, t["accent"], 42, t["ink"], t["sub"]
        if tone == "dark":
            return t["dark_card"], 96, t["accent"], 40, t["dark_ink"], "#CBD5E1"
        if tone == "alt":
            return t["card_alt"], 96, t["border"], t["border_a"], t["ink"], t["sub"]
        if tone == "outline":
            return None, 0, t["accent"], 75, t["ink"], t["sub"]
        return t["card"], 96, t["border"], t["border_a"], t["ink"], t["sub"]


# =============================================================================
# 6 BUILT-IN HIGH-CRAFT VISUAL LAYOUT RENDERERS
# Stage safe zone: x=96..1824 (w=1728), y=248..960 (h=712)
# =============================================================================
def _normalize_pairs(page):
    if "items" in page and isinstance(page["items"], list):
        out = []
        for it in page["items"]:
            if isinstance(it, dict):
                out.append((str(it["label"]), float(it["value"])))
            else:
                out.append((str(it[0]), float(it[1])))
        return out
    cats = page.get("categories", [])
    vals = page.get("values", [])
    return [(str(c), float(v)) for c, v in zip(cats, vals)]


def render_donut(cb, page):
    """Layout 10: donut — Executive Ring Chart + Center KPI + Right Insight & Legend."""
    t = cb.tok
    r = t["radius"]
    items = _normalize_pairs(page)
    if not 2 <= len(items) <= 6:
        raise ValueError("donut 需填写 2 至 6 项占比数据")
    tot = sum(v for _, v in items)
    if tot <= 0:
        raise ValueError("donut 数值总和须大于 0")
    unit = str(page.get("unit", "%"))

    # Left stage card with ring chart
    cb.rect(96, 252, 760, 704, fill=t["card"], fill_a=95, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r)
    cb.donut_slices(476, 604, 248, 152, items, gap_deg=2.0)
    # Center KPI inside ring
    big = str(page.get("center_big", f"{round(items[0][1] / tot * 100)}%"))
    lbl = str(page.get("center_label", items[0][0]))
    cb.text(334, 530, 284, 96, big, pt=52, color=t["ink"], bold=True, disp=True, align="c", valign="m", max_lines=1)
    cb.text(344, 626, 264, 52, lbl, pt=14.5, color=t["muted"], bold=True, align="c", valign="m", max_lines=2)

    # Right top insight card
    cb.rect(892, 252, 932, 168, fill=t["accent_soft"], fill_a=95, line=t["accent"], line_w=1.0, line_a=40, radius=r)
    cb.rect(892, 252, 8, 168, fill=t["accent"], radius=0.0)
    cb.text(926, 272, 460, 28, "KEY INSIGHT  ·  结构洞察", pt=10.5, color=t["accent"], bold=True, spc=100, max_lines=1)
    cb.text(926, 306, 872, 100, page.get("body", ""), pt=17.5, color=t["ink"], bold=False, valign="m", max_lines=3)

    # Right bottom breakdown rows
    cb.rect(892, 444, 932, 512, fill=t["card"], fill_a=95, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r)
    n = len(items)
    pad_top = 34
    avail_h = 512 - pad_top * 2
    row_h = avail_h / n
    cols = t["series"]
    for i, (name, val) in enumerate(items):
        ry = 444 + pad_top + i * row_h
        pct = val / tot * 100.0
        col = cols[i % len(cols)]
        val_txt = f"{int(val) if val == int(val) else round(val, 1)}{unit}"
        pct_txt = f"{round(pct)}%" if unit != "%" else ""
        # Color dot + label + value
        cb.oval(934, ry + 12, 18, 18, fill=col)
        cb.text(968, ry + 4, 520, 34, name, pt=16.5, color=t["ink"], bold=(i == 0), valign="m", max_lines=1)
        right_str = f"{val_txt}   ({pct_txt})" if pct_txt else val_txt
        cb.text(1510, ry + 4, 276, 34, right_str, pt=16.5, color=col if i == 0 else t["ink"], bold=True, align="r", valign="m", max_lines=1)
        # Proportion track bar
        bar_y = ry + 46
        bar_w = 818
        cb.rect(968, bar_y, bar_w, 12, fill=t["card_alt"], fill_a=95, radius=0.45)
        cb.rect(968, bar_y, max(16, bar_w * (val / tot)), 12, fill=col, radius=0.45)


def render_rank(cb, page):
    """Layout 11: rank — Horizontal Ranked Contribution Bars + Left Highlight Card."""
    t = cb.tok
    r = t["radius"]
    items = _normalize_pairs(page)
    if not 2 <= len(items) <= 6:
        raise ValueError("rank 需填写 2 至 6 项排行数据")
    max_v = max(v for _, v in items) or 1.0
    unit = str(page.get("unit", ""))

    # Left dark/hero highlight panel
    hi_on_dk = _bright_accent(t)
    cb.rect(96, 252, 540, 704, fill=t["dark_card"], fill_a=98, line=hi_on_dk, line_w=1.1, line_a=45, radius=r)
    cb.rect(136, 298, 56, 6, fill=hi_on_dk, radius=0.4)
    cb.text(136, 322, 460, 32, "TOP CONTRIBUTION  ·  核心贡献", pt=10.5, color=hi_on_dk, bold=True, spc=110, max_lines=1)
    big = str(page.get("big", f"{int(items[0][1]) if items[0][1] == int(items[0][1]) else round(items[0][1], 1)}{unit}"))
    label = str(page.get("label", items[0][0]))
    cb.text(136, 390, 460, 148, big, pt=76, color=t["dark_ink"], bold=True, disp=True, valign="m", max_lines=1)
    cb.text(136, 548, 460, 56, label, pt=20, color=hi_on_dk, bold=True, valign="m", max_lines=2)
    cb.rect(136, 628, 460, 1.2, fill=t["border"], fill_a=35)
    cb.text(136, 656, 460, 240, page.get("body", ""), pt=16.5, color="#CBD5E1" if not t["dark"] else t["sub"], valign="t", max_lines=5)

    # Right ranked horizontal bar board
    cb.rect(672, 252, 1152, 704, fill=t["card"], fill_a=95, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r)
    n = len(items)
    pad_t = 44
    row_h = (704 - pad_t * 2) / n
    cols = t["series"]
    for i, (name, val) in enumerate(items):
        ry = 252 + pad_t + i * row_h
        col = cols[0] if i == 0 else (cols[1] if i == 1 else cols[min(i, len(cols) - 1)])
        # Rank badge
        badge_bg = t["accent"] if i == 0 else t["card_alt"]
        badge_fg = t["on_accent"] if i == 0 else t["muted"]
        cb.rect(716, ry + 8, 46, 36, fill=badge_bg, radius=0.25 if r > 0 else 0.0)
        cb.text(716, ry + 8, 46, 36, f"{i + 1:02}", pt=13, color=badge_fg, bold=True, align="c", valign="m", max_lines=1)
        # Item name + numeric value
        cb.text(780, ry + 6, 720, 38, name, pt=17.5, color=t["ink"], bold=(i == 0), valign="m", max_lines=1)
        v_str = f"{int(val) if val == int(val) else round(val, 1)}{(' ' + unit) if unit and unit != '%' else unit}"
        cb.text(1510, ry + 6, 266, 38, v_str, pt=18.5, color=col if i < 2 else t["ink"], bold=True, align="r", valign="m", max_lines=1)
        # Rounded bar track + fill
        bar_y = ry + 54
        track_w = 996
        cb.rect(780, bar_y, track_w, 22, fill=t["card_alt"], fill_a=92, radius=0.45 if r > 0 else 0.0)
        cb.rect(780, bar_y, max(24, track_w * (val / max_v)), 22, fill=col, radius=0.45 if r > 0 else 0.0)


def render_flow(cb, page):
    """Layout 12: flow — 3 or 4 Step End-to-End Process / Closed-Loop Diagram."""
    t = cb.tok
    r = t["radius"]
    raw_steps = page.get("steps", [])
    if not 3 <= len(raw_steps) <= 4:
        raise ValueError("flow 需填写 3 至 4 个流程步骤")
    steps = []
    for st in raw_steps:
        if isinstance(st, dict):
            steps.append((st.get("name", ""), st.get("desc", ""), st.get("out", "")))
        else:
            steps.append((st[0], st[1], st[2] if len(st) > 2 else ""))

    n = len(steps)
    gap = 64
    card_w = (1728 - gap * (n - 1)) / n
    card_y, card_h = 264, 514
    cols = t["series"]

    for i, (sname, sdesc, sout) in enumerate(steps):
        cx = 96 + i * (card_w + gap)
        is_last = (i == n - 1)
        top_c = t["accent"] if (i == 0 or is_last) else t["accent2"]
        bg_c = t["accent_soft"] if is_last else t["card"]
        bdr_c = t["accent"] if is_last else t["border"]
        bdr_a = 55 if is_last else t["border_a"]

        cb.rect(cx, card_y, card_w, card_h, fill=bg_c, fill_a=96, line=bdr_c, line_w=1.2 if is_last else 1.0, line_a=bdr_a, radius=r)
        # Top accent bar
        cb.rect(cx, card_y, card_w, 8, fill=top_c)
        # Number circle badge
        cb.oval(cx + 28, card_y + 34, 56, 56, fill=top_c)
        cb.text(cx + 28, card_y + 34, 56, 56, f"{i + 1:02}", pt=17, color=_contrast_ink(top_c), bold=True, align="c", valign="m", max_lines=1)
        cb.text(cx + 98, card_y + 44, card_w - 122, 34, f"STEP 0{i + 1}", pt=11, color=t["muted"], bold=True, spc=120, valign="m", max_lines=1)

        # Step title & description
        cb.text(cx + 28, card_y + 114, card_w - 56, 76, sname, pt=22, color=t["ink"], bold=True, disp=True, valign="t", max_lines=2)
        cb.rect(cx + 28, card_y + 196, 48, 2.5, fill=top_c, fill_a=70)
        cb.text(cx + 28, card_y + 216, card_w - 56, 176, sdesc, pt=15.5, color=t["sub"], valign="t", max_lines=5)

        # Output pill at bottom of card
        if sout:
            pill_bg = t["accent"] if is_last else t["card_alt"]
            pill_fg = t["on_accent"] if is_last else t["accent"]
            cb.rect(cx + 26, card_y + card_h - 86, card_w - 52, 56, fill=pill_bg, fill_a=96, radius=0.22 if r > 0 else 0.0)
            cb.text(cx + 38, card_y + card_h - 84, card_w - 76, 52, sout, pt=14, color=pill_fg, bold=True, align="c", valign="m", max_lines=2)

        # Crisp connector arrow to next step
        if i < n - 1:
            ax1 = cx + card_w + 10
            ax2 = cx + card_w + gap - 10
            ay = card_y + card_h / 2.0
            cb.arrow(ax1, ay, ax2, ay, color=t["accent"], thick=4.5, head=15.0)

    # Bottom full-width impact bar
    cb.rect(96, 818, 1728, 134, fill=t["dark_card"], fill_a=98, line=t["accent"], line_w=1.0, line_a=40, radius=r)
    cb.rect(128, 862, 168, 46, fill=t["accent"], radius=0.45 if r > 0 else 0.0)
    cb.text(128, 862, 168, 46, "链路成效", pt=14, color=t["on_accent"], bold=True, align="c", valign="m", max_lines=1)
    cb.text(324, 842, 1468, 86, page.get("summary", ""), pt=19, color=t["dark_ink"], bold=True, valign="m", max_lines=2)


def render_arch(cb, page):
    """Layout 13: arch — Top-Middle-Bottom 3-Layer System / Business Architecture Diagram."""
    t = cb.tok
    r = t["radius"]
    raw_mods = page.get("modules", [])
    if not 2 <= len(raw_mods) <= 4:
        raise ValueError("arch 的 modules 需填写 2 至 4 个核心模块")
    mods = [(m["name"], m["desc"]) if isinstance(m, dict) else (m[0], m[1]) for m in raw_mods]
    base_raw = page.get("base_items", [])
    base_items = [str(x) for x in base_raw] if isinstance(base_raw, list) else [str(base_raw)]

    lbl_w = 186
    body_x = 96 + lbl_w + 22
    body_w = 1728 - lbl_w - 22

    # --- LAYER 1: TOP (Goal / Business Value) ---
    y1, h1 = 252, 148
    cb.rect(96, y1, lbl_w, h1, fill=t["accent"], radius=r)
    cb.text(104, y1 + 24, lbl_w - 16, 30, "LAYER 01", pt=10.5, color=t["on_accent"], bold=True, align="c", spc=110, max_lines=1)
    cb.text(108, y1 + 58, lbl_w - 24, 68, page.get("top_label", "业务目标层"), pt=17.5, color=t["on_accent"], bold=True, align="c", valign="m", max_lines=2)

    cb.rect(body_x, y1, body_w, h1, fill=t["dark_card"], fill_a=98, line=t["accent"], line_w=1.2, line_a=50, radius=r)
    cb.text(body_x + 36, y1 + 22, body_w - 72, 104, page.get("top_text", ""), pt=21, color=t["dark_ink"], bold=True, disp=True, valign="m", max_lines=2)

    # Arrows L1 <-> L2
    n = len(mods)
    mgap = 24
    mw = (body_w - mgap * (n - 1)) / n
    for i in range(n):
        mx = body_x + i * (mw + mgap) + mw / 2.0
        cb.arrow(mx, 446, mx, 408, color=t["accent"], thick=3.5, head=12.0, alpha=85)

    # --- LAYER 2: MIDDLE (Core Capability Modules) ---
    y2, h2 = 454, 294
    cb.rect(96, y2, lbl_w, h2, fill=t["accent_soft"], fill_a=96, line=t["accent"], line_w=1.0, line_a=45, radius=r)
    cb.text(104, y2 + 96, lbl_w - 16, 30, "LAYER 02", pt=10.5, color=t["accent"], bold=True, align="c", spc=110, max_lines=1)
    cb.text(108, y2 + 130, lbl_w - 24, 72, page.get("mid_label", "核心能力层"), pt=17.5, color=t["ink"], bold=True, align="c", valign="m", max_lines=2)

    cols = t["series"]
    for i, (mname, mdesc) in enumerate(mods):
        mx = body_x + i * (mw + mgap)
        mc = cols[i % len(cols)]
        cb.rect(mx, y2, mw, h2, fill=t["card"], fill_a=96, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r)
        cb.rect(mx, y2, mw, 7, fill=mc)
        cb.rect(mx + 24, y2 + 28, 48, 30, fill=t["card_alt"], radius=0.25 if r > 0 else 0.0)
        cb.text(mx + 24, y2 + 28, 48, 30, f"M{i + 1}", pt=12, color=mc, bold=True, align="c", valign="m", max_lines=1)
        cb.text(mx + 24, y2 + 72, mw - 48, 66, mname, pt=19.5, color=t["ink"], bold=True, disp=True, valign="t", max_lines=2)
        cb.text(mx + 24, y2 + 146, mw - 48, 128, mdesc, pt=14.8, color=t["sub"], valign="t", max_lines=4)

    # Arrows L3 -> L2
    for i in range(n):
        mx = body_x + i * (mw + mgap) + mw / 2.0
        cb.arrow(mx, 794, mx, 756, color=t["accent2"], thick=3.5, head=12.0, alpha=85)

    # --- LAYER 3: BASE (Data / Tooling / Standards Foundation) ---
    y3, h3 = 802, 152
    cb.rect(96, y3, lbl_w, h3, fill=t["card_alt"], fill_a=96, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r)
    cb.text(104, y3 + 26, lbl_w - 16, 30, "LAYER 03", pt=10.5, color=t["muted"], bold=True, align="c", spc=110, max_lines=1)
    cb.text(108, y3 + 60, lbl_w - 24, 68, page.get("base_label", "底座支撑层"), pt=17.5, color=t["ink"], bold=True, align="c", valign="m", max_lines=2)

    cb.rect(body_x, y3, body_w, h3, fill=t["card_alt"], fill_a=92, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r)
    bn = max(1, len(base_items))
    bw = (body_w - 36 - 18 * (bn - 1)) / bn
    for i, bi in enumerate(base_items):
        bx = body_x + 18 + i * (bw + 18)
        cb.rect(bx, y3 + 24, bw, h3 - 48, fill=t["card"], fill_a=96, line=t["border"], line_w=0.9, line_a=t["border_a"], radius=r)
        cb.rect(bx, y3 + 24, 6, h3 - 48, fill=t["accent2"])
        cb.text(bx + 22, y3 + 32, bw - 36, h3 - 64, bi, pt=15.5, color=t["ink"], bold=True, valign="m", max_lines=2)


def render_pillars(cb, page):
    """Layout 14: pillars — McKinsey Top-Down Pyramid Goal + 2-4 Core Pillars."""
    t = cb.tok
    r = t["radius"]
    raw_p = page.get("pillars", [])
    if not 2 <= len(raw_p) <= 4:
        raise ValueError("pillars 需填写 2 至 4 根核心支柱")
    pillars = []
    for p in raw_p:
        if isinstance(p, dict):
            pillars.append((p.get("name", ""), p.get("desc", ""), p.get("impact", "")))
        else:
            pillars.append((p[0], p[1], p[2] if len(p) > 2 else ""))

    # Top Roof Goal Box
    cb.rect(246, 252, 1428, 128, fill=t["dark_card"], fill_a=98, line=t["accent"], line_w=1.2, line_a=55, radius=r)
    cb.rect(282, 294, 152, 44, fill=t["accent"], radius=0.45 if r > 0 else 0.0)
    cb.text(282, 294, 152, 44, "核心目标", pt=14, color=t["on_accent"], bold=True, align="c", valign="m", max_lines=1)
    cb.text(462, 272, 1180, 88, page.get("goal", ""), pt=22, color=t["dark_ink"], bold=True, disp=True, valign="m", max_lines=2)

    # Geometric Pyramid Connector Tree
    n = len(pillars)
    gap = 32
    pw = (1728 - gap * (n - 1)) / n
    centers = [96 + i * (pw + gap) + pw / 2.0 for i in range(n)]
    mid_y = 416
    cb.rect(958, 380, 4, mid_y - 380, fill=t["accent"])
    cb.rect(centers[0], mid_y, centers[-1] - centers[0], 4, fill=t["accent"])
    for cx in centers:
        cb.arrow(cx, mid_y, cx, 458, color=t["accent"], thick=3.5, head=11.0)

    # Pillar Cards
    py, ph = 464, 492
    cols = t["series"]
    for i, (pname, pdesc, pimp) in enumerate(pillars):
        px_ = 96 + i * (pw + gap)
        pc = cols[i % len(cols)]
        cb.rect(px_, py, pw, ph, fill=t["card"], fill_a=96, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r)
        cb.rect(px_, py, pw, 9, fill=pc)
        # Pillar index header
        cb.text(px_ + 30, py + 28, 140, 56, f"0{i + 1}", pt=36, color=pc, bold=True, disp=True, valign="m", max_lines=1)
        cb.text(px_ + 114, py + 42, pw - 144, 30, f"PILLAR 0{i + 1}", pt=10.5, color=t["muted"], bold=True, spc=120, valign="m", max_lines=1)
        # Pillar name & action body
        cb.text(px_ + 30, py + 102, pw - 60, 78, pname, pt=22, color=t["ink"], bold=True, disp=True, valign="t", max_lines=2)
        cb.rect(px_ + 30, py + 188, pw - 60, 1.2, fill=t["border"], fill_a=t["border_a"])
        cb.text(px_ + 30, py + 208, pw - 60, 166, pdesc, pt=15.5, color=t["sub"], valign="t", max_lines=5)
        # Bottom impact callout
        if pimp:
            cb.rect(px_ + 26, py + ph - 98, pw - 52, 72, fill=t["accent_soft"], fill_a=95, line=pc, line_w=0.9, line_a=45, radius=r)
            cb.text(px_ + 42, py + ph - 94, pw - 84, 64, pimp, pt=15, color=t["ink"], bold=True, align="c", valign="m", max_lines=2)


def render_matrix(cb, page):
    """Layout 15: matrix — 2x2 Strategic Priority / Value Matrix with Axes."""
    t = cb.tok
    r = t["radius"]
    q = page.get("quadrants", {})
    if isinstance(q, list) and len(q) == 4:
        q = {"tr": q[0], "tl": q[1], "br": q[2], "bl": q[3]}
    if not isinstance(q, dict) or not all(k in q for k in ("tr", "tl", "br", "bl")):
        raise ValueError("matrix 的 quadrants 需包含 tr、tl、br、bl 四个象限")

    # Y-axis on left, X-axis on bottom
    gx, gy = 178, 256
    gw, gh = 1646, 636
    # Axes arrows
    cb.arrow(148, gy + gh + 18, 148, gy - 4, color=t["accent"], thick=3.5, head=13.0)
    cb.arrow(148, gy + gh + 18, gx + gw + 6, gy + gh + 18, color=t["accent"], thick=3.5, head=13.0)
    yh_txt = "\n".join(list(str(page.get("y_high", "高价值")).replace(" ", "")[:5]))
    yl_txt = "\n".join(list(str(page.get("y_low", "常规")).replace(" ", "")[:4]))
    cb.text(94, gy + 8, 42, 220, yh_txt, pt=13, color=t["accent"], bold=True, align="c", valign="t", max_lines=5, autofit=False)
    cb.text(94, gy + gh - 160, 42, 160, yl_txt, pt=12.5, color=t["muted"], bold=True, align="c", valign="b", max_lines=4, autofit=False)
    cb.text(gx, gy + gh + 32, 800, 34, page.get("x_axis", "投入与推进维度  →"), pt=13.5, color=t["muted"], bold=True, valign="m", max_lines=1)
    cb.text(gx + gw - 360, gy + gh + 32, 360, 34, page.get("x_high", "高壁垒 / 强杠杆 →"), pt=13.5, color=t["accent"], bold=True, align="r", valign="m", max_lines=1)

    gap = 22
    cw = (gw - gap) / 2.0
    ch = (gh - gap) / 2.0
    slots = [
        ("tl", gx, gy, "Q2 · 稳固提效", False),
        ("tr", gx + cw + gap, gy, "Q1 · 核心攻坚", True),
        ("bl", gx, gy + ch + gap, "Q3 · 精简托底", False),
        ("br", gx + cw + gap, gy + ch + gap, "Q4 · 长期布局", False),
    ]
    for key, sx, sy, def_tag, is_hi in slots:
        item = q[key]
        if isinstance(item, dict):
            tag = item.get("tag", def_tag)
            title = item.get("title", "")
            desc = item.get("desc", "")
        else:
            tag = item[2] if len(item) > 2 else def_tag
            title, desc = item[0], item[1]
        fill_c = t["accent_soft"] if is_hi else t["card"]
        bdr_c = t["accent"] if is_hi else t["border"]
        bdr_w = 1.6 if is_hi else 1.0
        bdr_a = 75 if is_hi else t["border_a"]
        cb.rect(sx, sy, cw, ch, fill=fill_c, fill_a=96, line=bdr_c, line_w=bdr_w, line_a=bdr_a, radius=r)
        if is_hi:
            cb.rect(sx, sy, cw, 8, fill=t["accent"])
        # Tag pill
        p_bg = t["accent"] if is_hi else t["card_alt"]
        p_fg = t["on_accent"] if is_hi else t["muted"]
        cb.rect(sx + 28, sy + 26, 176, 36, fill=p_bg, radius=0.45 if r > 0 else 0.0)
        cb.text(sx + 28, sy + 26, 176, 36, tag, pt=12.5, color=p_fg, bold=True, align="c", valign="m", max_lines=1)
        cb.text(sx + 28, sy + 80, cw - 56, 62, title, pt=21, color=t["ink"], bold=True, disp=True, valign="t", max_lines=2)
        cb.text(sx + 28, sy + 148, cw - 56, ch - 170, desc, pt=15.5, color=t["sub"], valign="t", max_lines=4)


# =============================================================================
# LAYOUT 16: `canvas` — AI FREEFORM STYLE-LOCKED VECTOR DIAGRAM ENGINE
# Safe coordinate canvas: x in [0, 1728], y in [0, 700] -> mapped to (+96, +254)
# =============================================================================
def _clamp(v, lo, hi):
    return max(lo, min(hi, float(v)))


def render_canvas(cb, page):
    """Compile declarative semantic elements into theme-locked native vector shapes."""
    t = cb.tok
    r_def = t["radius"]
    OX, OY = 96.0, 254.0
    CW, CH = 1728.0, 700.0
    elems = page.get("elements", [])
    if not isinstance(elems, list) or not elems:
        raise ValueError("canvas 需填写 elements 列表（1 至 28 个图元）")
    if len(elems) > 36:
        raise ValueError("canvas 单页图元建议不超过 36 个，避免画面拥挤")

    for el in elems:
        kind = str(el.get("type", "")).lower()
        tone = str(el.get("tone", "card"))

        if kind in ("card", "box"):
            x = OX + _clamp(el.get("x", 0), 0, CW - 40)
            y = OY + _clamp(el.get("y", 0), 0, CH - 30)
            w = _clamp(el.get("w", 300), 40, CW - (x - OX))
            h = _clamp(el.get("h", 140), 30, CH - (y - OY))
            rad = el.get("radius", r_def)
            fc, fa, bc, ba, tc, sc = cb.tone_colors(tone)
            cb.rect(x, y, w, h, fill=fc, fill_a=fa, line=bc, line_w=1.1, line_a=ba, radius=rad)
            if el.get("stripe"):
                cb.rect(x, y, w, 6, fill=t["accent"] if tone != "accent" else t["on_accent"])
            top_y = y + 16
            if el.get("badge"):
                bw = min(w - 32, max(86, len(str(el["badge"])) * 24 + 30))
                b_fill = t["accent"] if tone not in ("accent",) else t["on_accent"]
                b_txt = t["on_accent"] if tone not in ("accent",) else t["accent"]
                cb.rect(x + 20, top_y, bw, 30, fill=b_fill, radius=0.45 if r_def > 0 else 0.0)
                cb.text(x + 20, top_y, bw, 30, el["badge"], pt=11, color=b_txt, bold=True, align="c", valign="m", max_lines=1)
                top_y += 40
            if el.get("title"):
                th = 46 if el.get("text") else max(36, h - (top_y - y) - 14)
                cb.text(x + 20, top_y, w - 40, th, el["title"], pt=el.get("title_size", 18.5), color=tc,
                        bold=True, disp=True, align=el.get("align", "l"), valign="m" if not el.get("text") else "t", max_lines=2)
                top_y += th + 4
            if el.get("text"):
                rem_h = max(24, y + h - top_y - 12)
                cb.text(x + 20, top_y, w - 40, rem_h, el["text"], pt=el.get("size", 14.5), color=sc,
                        align=el.get("align", "l"), valign="t", max_lines=5)

        elif kind == "pill":
            x = OX + _clamp(el.get("x", 0), 0, CW - 40)
            y = OY + _clamp(el.get("y", 0), 0, CH - 24)
            w = _clamp(el.get("w", 160), 40, CW - (x - OX))
            h = _clamp(el.get("h", 40), 24, CH - (y - OY))
            fc, fa, bc, ba, tc, _ = cb.tone_colors(tone if tone != "card" else "accent")
            cb.rect(x, y, w, h, fill=fc, fill_a=fa, line=bc, line_w=1.0, line_a=ba, radius=0.48)
            cb.text(x + 8, y + 2, w - 16, h - 4, el.get("text", ""), pt=el.get("size", 13.5), color=tc, bold=True, align="c", valign="m", max_lines=1)

        elif kind in ("circle", "node"):
            r_c = _clamp(el.get("r", 70), 18, 220)
            cx = OX + _clamp(el.get("cx", 200), r_c, CW - r_c)
            cy = OY + _clamp(el.get("cy", 200), r_c, CH - r_c)
            fc, fa, bc, ba, tc, sc = cb.tone_colors(tone)
            cb.oval(cx - r_c, cy - r_c, r_c * 2, r_c * 2, fill=fc, fill_a=fa, line=bc, line_w=1.5, line_a=ba)
            if el.get("title") and el.get("text"):
                cb.text(cx - r_c * 0.78, cy - r_c * 0.56, r_c * 1.56, r_c * 0.54, el["title"], pt=el.get("title_size", 17), color=tc, bold=True, align="c", valign="b", max_lines=2)
                cb.text(cx - r_c * 0.78, cy + 4, r_c * 1.56, r_c * 0.54, el["text"], pt=el.get("size", 13), color=sc, align="c", valign="t", max_lines=2)
            else:
                cb.text(cx - r_c * 0.8, cy - r_c * 0.5, r_c * 1.6, r_c, el.get("title") or el.get("text", ""), pt=el.get("size", 16), color=tc, bold=True, align="c", valign="m", max_lines=2)

        elif kind == "arrow":
            x1 = OX + _clamp(el.get("x1", 0), 0, CW)
            y1 = OY + _clamp(el.get("y1", 0), 0, CH)
            x2 = OX + _clamp(el.get("x2", 100), 0, CW)
            y2 = OY + _clamp(el.get("y2", 0), 0, CH)
            col = t["accent"] if tone in ("accent", "card") else (t["accent2"] if tone == "accent2" else t["muted"])
            cb.arrow(x1, y1, x2, y2, color=col, thick=el.get("thick", 4.0), head=el.get("head", 13.0), label=el.get("label"))

        elif kind == "line":
            x1 = OX + _clamp(el.get("x1", 0), 0, CW)
            y1 = OY + _clamp(el.get("y1", 0), 0, CH)
            x2 = OX + _clamp(el.get("x2", 100), 0, CW)
            y2 = OY + _clamp(el.get("y2", 0), 0, CH)
            col = t["accent"] if tone == "accent" else t["border"]
            if abs(y2 - y1) <= abs(x2 - x1):
                cb.rect(min(x1, x2), (y1 + y2) / 2.0 - 1, abs(x2 - x1), el.get("thick", 2.0), fill=col, fill_a=80)
            else:
                cb.rect((x1 + x2) / 2.0 - 1, min(y1, y2), el.get("thick", 2.0), abs(y2 - y1), fill=col, fill_a=80)

        elif kind == "text":
            x = OX + _clamp(el.get("x", 0), 0, CW - 40)
            y = OY + _clamp(el.get("y", 0), 0, CH - 20)
            w = _clamp(el.get("w", 400), 40, CW - (x - OX))
            h = _clamp(el.get("h", 48), 20, CH - (y - OY))
            col = t["accent"] if tone == "accent" else (t["muted"] if tone == "muted" else t["ink"])
            cb.text(x, y, w, h, el.get("text", ""), pt=el.get("size", 16), color=col,
                    bold=bool(el.get("bold", False)), disp=bool(el.get("disp", False)),
                    align=el.get("align", "l"), valign=el.get("valign", "t"), max_lines=el.get("max_lines", 3))

        elif kind == "funnel":
            # Native stepped vector funnel (trapezoids + right metric labels)
            x = OX + _clamp(el.get("x", 0), 0, CW - 260)
            y = OY + _clamp(el.get("y", 0), 0, CH - 180)
            w = _clamp(el.get("w", 980), 260, CW - (x - OX))
            h = _clamp(el.get("h", 580), 180, CH - (y - OY))
            stages = el.get("stages", [])
            if stages:
                n = len(stages)
                gap_y = 14
                sh = (h - gap_y * (n - 1)) / n
                cols = t["series"]
                funnel_w = w * 0.66
                cx = x + funnel_w / 2.0
                for i, st in enumerate(stages):
                    sname = st[0] if isinstance(st, list) else st.get("name", "")
                    sval = st[1] if isinstance(st, list) and len(st) > 1 else (st.get("value", "") if isinstance(st, dict) else "")
                    snote = st[2] if isinstance(st, list) and len(st) > 2 else (st.get("note", "") if isinstance(st, dict) else "")
                    w_top = funnel_w * (1.0 - 0.56 * (i / max(1, n)))
                    w_bot = funnel_w * (1.0 - 0.56 * ((i + 1) / max(1, n)))
                    sy = y + i * (sh + gap_y)
                    pts = [
                        (cx - w_top / 2.0, sy), (cx + w_top / 2.0, sy),
                        (cx + w_bot / 2.0, sy + sh), (cx - w_bot / 2.0, sy + sh),
                    ]
                    col = cols[i % len(cols)]
                    cb.polygon(pts, fill=col, name=f"funnel_{i}")
                    fg = _contrast_ink(col)
                    cb.text(cx - w_bot / 2.0, sy + 6, w_bot, sh - 12, f"{sname}   {sval}".strip(),
                            pt=17, color=fg, bold=True, align="c", valign="m", max_lines=1)
                    # Right conversion callout
                    rx = x + funnel_w + 24
                    rw = w - funnel_w - 24
                    cb.rect(cx + (w_top + w_bot) / 4.0 + 4, sy + sh / 2.0 - 1, rx - (cx + (w_top + w_bot) / 4.0) - 8, 2, fill=col, fill_a=65)
                    cb.rect(rx, sy + 6, rw, sh - 12, fill=t["card"], fill_a=95, line=t["border"], line_w=0.9, line_a=t["border_a"], radius=r_def)
                    cb.text(rx + 18, sy + 10, rw - 36, sh - 20, snote or sval, pt=15, color=t["ink"], bold=True, valign="m", max_lines=2)

        elif kind == "timeline":
            # Native horizontal milestone roadmap
            x = OX + _clamp(el.get("x", 0), 0, CW - 300)
            y = OY + _clamp(el.get("y", 0), 0, CH - 180)
            w = _clamp(el.get("w", 1728), 300, CW - (x - OX))
            h = _clamp(el.get("h", 460), 180, CH - (y - OY))
            nodes = el.get("nodes", [])
            if nodes:
                n = len(nodes)
                track_y = y + 66
                cb.rect(x + 40, track_y - 3, w - 80, 6, fill=t["accent"], fill_a=35, radius=0.45)
                gap_x = 24
                nw = (w - gap_x * (n - 1)) / n
                cols = t["series"]
                for i, nd in enumerate(nodes):
                    ntime = nd[0] if isinstance(nd, list) else nd.get("time", "")
                    ntitle = nd[1] if isinstance(nd, list) and len(nd) > 1 else (nd.get("title", "") if isinstance(nd, dict) else "")
                    ndesc = nd[2] if isinstance(nd, list) and len(nd) > 2 else (nd.get("desc", "") if isinstance(nd, dict) else "")
                    nx = x + i * (nw + gap_x)
                    ncx = nx + nw / 2.0
                    col = cols[i % len(cols)]
                    # Time pill above rail + dot on rail
                    cb.rect(ncx - 58, y, 116, 36, fill=col, radius=0.45 if r_def > 0 else 0.0)
                    cb.text(ncx - 58, y, 116, 36, ntime, pt=13, color=_contrast_ink(col), bold=True, align="c", valign="m", max_lines=1)
                    cb.oval(ncx - 13, track_y - 13, 26, 26, fill=col, line=t["card"], line_w=3.0)
                    # Vertical stem + card
                    cb.rect(ncx - 1.5, track_y + 13, 3, 28, fill=col, fill_a=65)
                    cy_card = track_y + 42
                    ch_card = max(120, y + h - cy_card)
                    cb.rect(nx, cy_card, nw, ch_card, fill=t["card"], fill_a=96, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r_def)
                    cb.rect(nx, cy_card, nw, 6, fill=col)
                    cb.text(nx + 22, cy_card + 24, nw - 44, 62, ntitle, pt=18.5, color=t["ink"], bold=True, disp=True, valign="t", max_lines=2)
                    cb.text(nx + 22, cy_card + 92, nw - 44, ch_card - 108, ndesc, pt=14.5, color=t["sub"], valign="t", max_lines=4)

        elif kind == "bars":
            # Native vector bar/column chart inside freeform canvas
            x = OX + _clamp(el.get("x", 0), 0, CW - 200)
            y = OY + _clamp(el.get("y", 0), 0, CH - 160)
            w = _clamp(el.get("w", 800), 200, CW - (x - OX))
            h = _clamp(el.get("h", 460), 160, CH - (y - OY))
            cats = el.get("categories", [])
            vals = [float(v) for v in el.get("values", [])]
            unit = str(el.get("unit", ""))
            focus = int(el.get("focus", len(vals)))
            if cats and vals and len(cats) == len(vals):
                cb.rect(x, y, w, h, fill=t["card"], fill_a=95, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r_def)
                if el.get("title"):
                    cb.text(x + 28, y + 20, w - 56, 36, el["title"], pt=16, color=t["ink"], bold=True, max_lines=1)
                top_p = 74 if el.get("title") else 36
                bot_p = 54
                chart_h = h - top_p - bot_p
                max_v = max(vals) or 1.0
                n = len(vals)
                slot_w = (w - 64) / n
                bar_w = min(84, slot_w * 0.52)
                base_y = y + h - bot_p
                cb.rect(x + 32, base_y, w - 64, 1.5, fill=t["border"], fill_a=85)
                for i, (c, v) in enumerate(zip(cats, vals)):
                    bh = max(8, chart_h * 0.84 * (v / max_v))
                    bx = x + 32 + i * slot_w + (slot_w - bar_w) / 2.0
                    by = base_y - bh
                    col = t["accent"] if (i == focus - 1) else t["series"][1]
                    cb.rect(bx, by, bar_w, bh, fill=col, radius=0.08 if r_def > 0 else 0.0)
                    v_str = f"{int(v) if v == int(v) else round(v, 1)}{unit}"
                    cb.text(bx - 18, by - 34, bar_w + 36, 30, v_str, pt=13.5, color=col if i == focus - 1 else t["ink"], bold=True, align="c", valign="b", max_lines=1)
                    cb.text(bx - 16, base_y + 8, bar_w + 32, 34, c, pt=12.5, color=t["sub"], align="c", valign="t", max_lines=1)

        elif kind == "linechart":
            # Native vector line chart inside freeform canvas (works in ALL 24 themes!)
            x = OX + _clamp(el.get("x", 0), 0, CW - 200)
            y = OY + _clamp(el.get("y", 0), 0, CH - 160)
            w = _clamp(el.get("w", 800), 200, CW - (x - OX))
            h = _clamp(el.get("h", 460), 160, CH - (y - OY))
            cats = el.get("categories", [])
            vals = [float(v) for v in el.get("values", [])]
            unit = str(el.get("unit", ""))
            if len(cats) >= 2 and len(cats) == len(vals):
                cb.rect(x, y, w, h, fill=t["card"], fill_a=95, line=t["border"], line_w=1.0, line_a=t["border_a"], radius=r_def)
                if el.get("title"):
                    cb.text(x + 28, y + 20, w - 56, 36, el["title"], pt=16, color=t["ink"], bold=True, max_lines=1)
                top_p = 78 if el.get("title") else 42
                bot_p = 56
                chart_h = h - top_p - bot_p
                base_y = y + h - bot_p
                max_v = max(vals) or 1.0
                lo_v = min(vals)
                if "baseline" in el:
                    min_v = float(el["baseline"])
                elif lo_v > 0 and lo_v > max_v * 0.55:
                    min_v = lo_v * 0.78
                else:
                    min_v = min(0.0, lo_v)
                span = (max_v - min_v) or 1.0
                # Horizontal subtle gridlines
                for g in range(4):
                    gy_ = y + top_p + chart_h * g / 3.0
                    cb.rect(x + 36, gy_, w - 72, 1.0, fill=t["border"], fill_a=55)
                pts = []
                n = len(vals)
                step_x = (w - 132) / (n - 1)
                for i, v in enumerate(vals):
                    px_ = x + 66 + i * step_x
                    py_ = base_y - chart_h * 0.86 * ((v - min_v) / span)
                    pts.append((px_, py_))
                # Soft filled area under curve
                area_pts = pts + [(pts[-1][0], base_y), (pts[0][0], base_y)]
                cb.polygon(area_pts, fill=t["accent"], fill_a=12, name="line_area")
                # Thick connecting segments
                for i in range(n - 1):
                    x1, y1 = pts[i]
                    x2, y2 = pts[i + 1]
                    dx, dy = x2 - x1, y2 - y1
                    d = math.hypot(dx, dy) or 1.0
                    nx, ny = -dy / d * 2.2, dx / d * 2.2
                    cb.polygon([(x1 + nx, y1 + ny), (x2 + nx, y2 + ny), (x2 - nx, y2 - ny), (x1 - nx, y1 - ny)], fill=t["accent"], name=f"lseg_{i}")
                # Markers + labels
                for i, ((px_, py_), c, v) in enumerate(zip(pts, cats, vals)):
                    cb.oval(px_ - 9, py_ - 9, 18, 18, fill=t["card"], line=t["accent"], line_w=3.2)
                    v_str = f"{int(v) if v == int(v) else round(v, 1)}{unit}"
                    cb.text(px_ - 46, py_ - 40, 92, 28, v_str, pt=13.5, color=t["accent"] if i == n - 1 else t["ink"], bold=True, align="c", valign="b", max_lines=1)
                    cb.text(px_ - 48, base_y + 10, 96, 32, c, pt=12.5, color=t["sub"], align="c", valign="t", max_lines=1)

        elif kind == "donut":
            r_out = _clamp(el.get("r", 160), 60, 250)
            cx = OX + _clamp(el.get("cx", 260), r_out, CW - r_out)
            cy = OY + _clamp(el.get("cy", 320), r_out, CH - r_out)
            items = _normalize_pairs(el)
            if items:
                cb.donut_slices(cx, cy, r_out, r_out * 0.62, items, gap_deg=2.0)
                if el.get("center_big"):
                    cb.text(cx - r_out * 0.55, cy - 36, r_out * 1.1, 56, el["center_big"], pt=34, color=t["ink"], bold=True, disp=True, align="c", valign="m", max_lines=1)
                if el.get("center_label"):
                    cb.text(cx - r_out * 0.55, cy + 18, r_out * 1.1, 34, el["center_label"], pt=12.5, color=t["muted"], bold=True, align="c", valign="m", max_lines=1)


VISUAL_RENDERERS = {
    "donut": render_donut,
    "rank": render_rank,
    "flow": render_flow,
    "arch": render_arch,
    "pillars": render_pillars,
    "matrix": render_matrix,
    "canvas": render_canvas,
}
