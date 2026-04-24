"""
Compatibility wrapper for the old BillFlow entrypoint.

Use `python billzet.py` going forward.
"""

from billzet import *  # noqa: F401,F403

if __name__ == "__main__":
    import runpy
    runpy.run_module("billzet", run_name="__main__")
