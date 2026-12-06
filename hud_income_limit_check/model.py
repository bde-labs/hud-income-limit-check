from dataclasses import dataclass
from typing import Dict, List, Tuple

MAX_SHOWN = 10

@dataclass(frozen=True)
class Finding:
    file: str
    place: str
    check_id: str
    severity: str
    message: str

class Report:
    def __init__(self):
        self.findings = []  # type: List[Finding]
        self.not_shown = {}  # type: Dict[Tuple[str, str, str], int]
        self.counts = {"error": 0, "warning": 0, "info": 0}
        self._shown = {}  # type: Dict[Tuple[str, str, str], int]

    def add(self, file, place, check_id, severity, message):
        key = (file, check_id, severity)
        self.counts[severity] += 1
        if self._shown.get(key, 0) < MAX_SHOWN:
            self.findings.append(Finding(file, place, check_id, severity, message))
            self._shown[key] = self._shown.get(key, 0) + 1
        else:
            self.not_shown[key] = self.not_shown.get(key, 0) + 1

    @property
    def has_error(self):
        return self.counts['error'] > 0
