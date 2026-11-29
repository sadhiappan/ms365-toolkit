from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class DirectoryPerson:
    id: str
    display_name: str
    mail: str
    user_principal_name: str
    job_title: str
    department: str
    office_location: str
    mobile_phone: str
    type: str


@dataclass(frozen=True)
class OrgReportNode:
    person: DirectoryPerson
    direct_reports: tuple[OrgReportNode, ...] = ()


@dataclass(frozen=True)
class OrgTree:
    person: DirectoryPerson | None
    managers: tuple[DirectoryPerson, ...] = ()
    direct_reports: tuple[OrgReportNode, ...] = ()
    ambiguous_candidates: tuple[DirectoryPerson, ...] = ()
    warnings: tuple[str, ...] = ()
