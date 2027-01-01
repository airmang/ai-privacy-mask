"""가리는 엔진과 앱에 붙이는 층의 시험. 아테나 앱의 저장소에서 쓰는 것을 그대로 옮긴 것이라, 그 앱이 있어야 도는 것(athena)은 뺀다."""

import importlib.util
from pathlib import Path
import sys

import pytest

# 엔진의 파일들은 서로를 이름만으로 부른다
sys.path.insert(0, str(Path(importlib.util.find_spec("ai_privacy_mask").origin).parent))


def pytest_configure(config):
    config.addinivalue_line("markers", "athena: 아테나 앱이 있어야 도는 시험")


def pytest_collection_modifyitems(items):
    for item in items:
        if item.get_closest_marker("athena"):
            item.add_marker(pytest.mark.skip(reason="아테나 앱이 있어야 도는 시험"))
