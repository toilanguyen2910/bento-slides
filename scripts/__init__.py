"""bento-slides core package for editable 16:9 soft-card PowerPoint generation."""

__version__ = "1.0.0"

from .theme import (
    CANONICAL_SEMANTIC_NAMES,
    CONTENT_W,
    COVER_CONTENT_W,
    COVER_MARGIN_X,
    DEFAULT_SECTION_ORDER,
    MARGIN_X,
    PALETTE,
    SEMANTIC_PAIRS,
    SLIDE_H_IN,
    SLIDE_W_IN,
    FontCheckResult,
    SemanticPair,
    ThemeConfig,
    contrast_ratio,
    resolve_semantic,
    rgb,
    section_pair,
    validate_font_vietnamese,
)

__all__ = [
    "__version__",
    "CANONICAL_SEMANTIC_NAMES",
    "CONTENT_W",
    "COVER_CONTENT_W",
    "COVER_MARGIN_X",
    "DEFAULT_SECTION_ORDER",
    "MARGIN_X",
    "PALETTE",
    "SEMANTIC_PAIRS",
    "SLIDE_H_IN",
    "SLIDE_W_IN",
    "FontCheckResult",
    "SemanticPair",
    "ThemeConfig",
    "contrast_ratio",
    "resolve_semantic",
    "rgb",
    "section_pair",
    "validate_font_vietnamese",
]
