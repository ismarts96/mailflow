import re

RE_CUSTOM = re.compile(r"</?\s*custom\b[^>]*>", re.IGNORECASE)
RE_VALIGN = re.compile(r"\s+valign\s*=\s*(['\"]).*?\1", re.IGNORECASE)
RE_ASSET = re.compile(r"\s+data-assetid\s*=\s*(['\"]).*?\1", re.IGNORECASE)
RE_ASSET_TYPO = re.compile(r"\s+data-asettid\s*=\s*(['\"]).*?\1", re.IGNORECASE)

def limpiar_operacionales(html: str):
    stats = {
        "custom": len(RE_CUSTOM.findall(html)),
        "valign": len(RE_VALIGN.findall(html)),
        "asset": len(RE_ASSET.findall(html)) + len(RE_ASSET_TYPO.findall(html)),
    }

    html = RE_CUSTOM.sub("", html)
    html = RE_VALIGN.sub("", html)
    html = RE_ASSET.sub("", html)
    html = RE_ASSET_TYPO.sub("", html)

    return html, stats
