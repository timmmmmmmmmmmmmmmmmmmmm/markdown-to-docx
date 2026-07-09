"""Cross-platform font detection and selection for DOCX output."""

import platform
import sys

if sys.platform == 'win32':
    import winreg

CN_FONT: str = ''
CODE_FONT: str = ''


def _font_available(name: str) -> bool:
    """Check if a font is installed on Windows."""
    if platform.system() != 'Windows':
        return True
    try:
        key = winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts',
        )
        try:
            i = 0
            while True:
                try:
                    if name.lower() in winreg.EnumValue(key, i)[0].lower():
                        return True
                    i += 1
                except OSError:
                    break
        finally:
            winreg.CloseKey(key)
    except Exception:
        pass
    return False


def _pick_font(candidates: list[str], fallback: str) -> str:
    """Pick the first installed font from *candidates*; *fallback* as default."""
    for name in candidates:
        if _font_available(name):
            return name
    return fallback


def _detect_platform_fonts() -> None:
    """Populate the module-level CN_FONT and CODE_FONT globals."""
    global CN_FONT, CODE_FONT
    system = platform.system()
    if system == 'Darwin':
        CN_FONT = _pick_font(['PingFang SC', 'Heiti SC', 'STHeiti'], 'PingFang SC')
        CODE_FONT = _pick_font(['Menlo', 'Monaco', 'Courier New'], 'Menlo')
    elif system == 'Linux':
        CN_FONT = _pick_font(
            ['Noto Sans CJK SC', 'WenQuanYi Micro Hei', 'DejaVu Sans'],
            'Noto Sans CJK SC',
        )
        CODE_FONT = _pick_font(
            ['DejaVu Sans Mono', 'Liberation Mono', 'Courier New'],
            'DejaVu Sans Mono',
        )
    else:
        CN_FONT = _pick_font(['Microsoft YaHei', 'SimHei', 'SimSun'], 'Microsoft YaHei')
        CODE_FONT = _pick_font(['Consolas', 'Courier New'], 'Consolas')


_detect_platform_fonts()
