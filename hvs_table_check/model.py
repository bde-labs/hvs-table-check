from dataclasses import dataclass, field
from typing import Dict, List


@dataclass(frozen=True)
class Finding:
    file: str
    period: str
    vintage: str
    check_id: str
    severity: str
    message: str


@dataclass
class Report:
    findings: List[Finding] = field(default_factory=list)

    def add(self, file, period, vintage, check_id, severity, message):
        self.findings.append(Finding(file, period, vintage, check_id, severity, message))

    def count(self, severity: str) -> int:
        return sum(f.severity == severity for f in self.findings)

    def counts(self) -> Dict[str, int]:
        return {key: sum(f.check_id == key for f in self.findings)
                for key in sorted(set(f.check_id for f in self.findings))}
