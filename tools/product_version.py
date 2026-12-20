"""The product version: the one source of the engine's version, the ``Engine_Version`` cell and the candidate's.

Unit K-6a adds it (design K-6 section 5). Nothing reads it yet: K-6c writes the
``Engine_Version`` cell and the candidate workbook's version from it, and K-6d generates
``EngineTypes.ENGINE_VERSION`` from it, with a test that the three agree. It is not
``risk_engine.__version__``, which is the old risk workbook's schema tag.
"""

PRODUCT_VERSION = '1.8.0'
