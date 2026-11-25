"""Start ohne Installation:  python -m ramex --config ramex.toml web   (mit PYTHONPATH=src)."""
import sys

from .cli import main

sys.exit(main())
