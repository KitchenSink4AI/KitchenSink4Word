"""The Community license policy object a launcher injects into an editing core.

This package implements the core's neutral contract by name and imports
nothing from the core, so a Community notice adapter cannot reach a document
API even by accident.

PRODUCT NEUTRALITY. Product identity arrives from the launcher and
is never defaulted here, so this wheel's contents are identical for every
editor in the suite.
"""
from __future__ import annotations

from dataclasses import dataclass

from . import notices

POLICY_SCHEMA = 1


class ProductConfigError(RuntimeError):
    """The launcher supplied no usable product configuration. A setup error."""


@dataclass(frozen=True)
class ProductConfig:
    """Everything product-specific, owned by the launcher that supplies it."""

    product_id: str
    display_name: str

    def __post_init__(self):
        for name in ("product_id", "display_name"):
            value = getattr(self, name)
            if type(value) is not str or not value.strip():
                raise ProductConfigError(
                    f"ProductConfig.{name} must be a non-empty string, got "
                    f"{value!r}. The launcher supplies this configuration.")


class CommunityPolicy:
    """Open-source identity and the approved notice content. No receipts."""

    policy_schema = POLICY_SCHEMA
    edition_id = "community"

    #: A Community distribution has no release channel and no generated
    #: release date. It is the published open-source build, dated by its PyPI
    #: release, and there is nothing here for a customer to have been sold a
    #: particular stage of. Both report as null rather than as an empty
    #: string, so a caller can tell "no such thing" from "not filled in".
    channel = None
    release_date = None

    def __init__(self, config: ProductConfig, version: str):
        if not isinstance(config, ProductConfig):
            raise ProductConfigError(
                "CommunityPolicy requires a ProductConfig from the launcher; "
                f"got {type(config).__name__}.")
        if type(version) is not str or not version.strip():
            raise ProductConfigError(
                f"CommunityPolicy requires a version string, got {version!r}.")
        self.config = config
        self.product_id = config.product_id
        self.distribution_version = version

    def describe_license(self, redacted: bool = True) -> dict:
        """No licensee exists to redact; the parameter is contract shape."""
        return {
            "edition": self.edition_id,
            "license": "AGPL-3.0-only",
            "contact": notices.CONTACT,
            "licensing_url": notices.LICENSING_URL,
            "status": "open_source",
        }

    def initialization_text(self) -> dict:
        """Labelled components. The core decides where each one lands."""
        return {
            "introduction": notices.INTRODUCTION_TEMPLATE.format(
                display_name=self.config.display_name,
                product_id=self.config.product_id),
            "instructions": notices.COMMUNITY_GUIDANCE,
        }

    # No additional_tool_registration: the Community edition registers no
    # tools of its own.

    # No update_check_suppression and no update_backend. Community uses
    # the public update channel, and it gets it by implementing NOTHING:
    # the core defaults to its PyPI backend when a policy declares no
    # channel, so Community behaviour is unchanged by construction rather
    # than by a matching pair of edits.


def build_policy(config: ProductConfig, version: str) -> CommunityPolicy:
    return CommunityPolicy(config, version)
