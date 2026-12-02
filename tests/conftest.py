import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import config_ejemplo  # noqa: E402  (the real config.py is created from this template)
sys.modules.setdefault("config", config_ejemplo)
