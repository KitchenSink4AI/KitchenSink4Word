"""Community edition license policy for the KitchenSink4AI editing cores.

Notice content and nothing else: no document access, no machine inspection,
no receipt verification, no dependency on an editing core, and no product
name. Product identity arrives from the launcher.
"""
from .notices import (COMMUNITY_GUIDANCE, CONTACT, INTRODUCTION_TEMPLATE,
                      LICENSING_URL, WARNING_13)
from .policy import (CommunityPolicy, ProductConfig, ProductConfigError,
                     build_policy)

__version__ = "0.2.0"
__all__ = ["COMMUNITY_GUIDANCE", "CONTACT", "INTRODUCTION_TEMPLATE",
           "LICENSING_URL", "WARNING_13", "CommunityPolicy", "ProductConfig",
           "ProductConfigError", "build_policy", "__version__"]
