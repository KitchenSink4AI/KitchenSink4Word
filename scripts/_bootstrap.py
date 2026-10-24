"""Explicit policy injection for repository developer scripts.

A script that imports the editing core is doing what a launcher does, so it
has to choose an edition on purpose rather than have one default into place.
Measurement and counting scripts choose Community, because Community is the
edition whose published numbers they produce.

Import this before importing word_mcp.server.
"""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PACKAGES = ROOT / "packages"


def use_community() -> None:
    for entry in (ROOT / "src",
                  PACKAGES / "kitchensink4-license-community" / "src"):
        if str(entry) not in sys.path:
            sys.path.insert(0, str(entry))
    from ks4_license_community.policy import CommunityPolicy, ProductConfig
    from word_mcp import __version__, license_policy
    if not license_policy.installed():
        license_policy.install(CommunityPolicy(
            ProductConfig(product_id="kitchensink4word",
                          display_name="KitchenSink4Word"), __version__))
