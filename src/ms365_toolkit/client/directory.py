from __future__ import annotations

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any
from urllib.parse import quote

from ms365_toolkit.client.exceptions import GraphAPIError
from ms365_toolkit.models.directory import DirectoryPerson, OrgReportNode, OrgTree

if TYPE_CHECKING:
    from ms365_toolkit.client.graph import GraphClient

_USER_SELECT = (
    "id",
    "displayName",
    "mail",
    "userPrincipalName",
    "jobTitle",
    "department",
    "officeLocation",
    "mobilePhone",
)
_MAX_MANAGER_DEPTH = 20
_NAME_SEARCH_LIMIT = 10


@dataclass(frozen=True)
class DirectoryClient:
    graph: GraphClient

    def get_org_tree(
        self,
        query: str,
        *,
        report_depth: int = 1,
        max_nodes: int = 100,
    ) -> OrgTree:
        normalized_query = query.strip()
        if not normalized_query:
            raise ValueError("query must be a non-empty string")
        if report_depth < 0:
            raise ValueError("report_depth must be zero or greater")
        if max_nodes <= 0:
            raise ValueError("max_nodes must be a positive integer")

        resolved = self._resolve_person(normalized_query)
        if resolved.person is None:
            return resolved

        warnings = list(resolved.warnings)
        managers, manager_warnings = self._manager_chain(resolved.person.id)
        warnings.extend(manager_warnings)
        counter = _NodeCounter(max_nodes=max_nodes)
        reports, report_warnings = self._direct_report_nodes(
            resolved.person.id,
            depth=report_depth,
            counter=counter,
        )
        warnings.extend(report_warnings)
        return OrgTree(
            person=resolved.person,
            managers=managers,
            direct_reports=reports,
            warnings=tuple(warnings),
        )

    def _resolve_person(self, query: str) -> OrgTree:
        if _looks_like_direct_identifier(query):
            person = self._get_user_or_none(query)
            if person is not None:
                return OrgTree(person=person)
            email_matches = self._find_users_by_email(query)
            if len(email_matches) == 1:
                return OrgTree(person=email_matches[0])
            if len(email_matches) > 1:
                return OrgTree(person=None, ambiguous_candidates=tuple(email_matches))

        candidates = self._search_users_by_display_name(query)
        if len(candidates) == 1:
            return OrgTree(person=candidates[0])
        if len(candidates) > 1:
            return OrgTree(person=None, ambiguous_candidates=tuple(candidates))
        return OrgTree(person=None, warnings=("no directory user matched the query",))

    def _get_user_or_none(self, user_id: str) -> DirectoryPerson | None:
        try:
            return _person_from_item(
                self.graph.get(
                    f"users/{_path_segment(user_id)}",
                    query={"$select": _USER_SELECT},
                )
            )
        except GraphAPIError as exc:
            if exc.status_code == 404 or exc.error_code in {
                "Request_ResourceNotFound",
                "ResourceNotFound",
            }:
                return None
            raise

    def _find_users_by_email(self, email: str) -> tuple[DirectoryPerson, ...]:
        escaped = _escape_odata_string(email)
        response = self.graph.get(
            "users",
            query={
                "$filter": f"mail eq '{escaped}' or userPrincipalName eq '{escaped}'",
                "$select": _USER_SELECT,
                "$top": _NAME_SEARCH_LIMIT,
            },
        )
        return tuple(_person_from_item(item) for item in response.get("value", []))

    def _search_users_by_display_name(self, query: str) -> tuple[DirectoryPerson, ...]:
        response = self.graph.get(
            "users",
            query={
                "$search": f'"displayName:{_escape_search_value(query)}"',
                "$count": True,
                "$select": _USER_SELECT,
                "$top": _NAME_SEARCH_LIMIT,
            },
            headers={"ConsistencyLevel": "eventual"},
        )
        return tuple(_person_from_item(item) for item in response.get("value", []))

    def _manager_chain(self, person_id: str) -> tuple[tuple[DirectoryPerson, ...], tuple[str, ...]]:
        managers: list[DirectoryPerson] = []
        warnings: list[str] = []
        current_id = person_id
        for _ in range(_MAX_MANAGER_DEPTH):
            try:
                item = self.graph.get(
                    f"users/{_path_segment(current_id)}/manager",
                    query={"$select": _USER_SELECT},
                )
            except GraphAPIError as exc:
                if exc.status_code == 404 or exc.error_code in {
                    "Request_ResourceNotFound",
                    "ResourceNotFound",
                }:
                    return tuple(managers), tuple(warnings)
                raise
            person = _person_from_directory_object(item)
            if person is None:
                warnings.append("manager was not a user or organizational contact")
                return tuple(managers), tuple(warnings)
            managers.append(person)
            current_id = person.id
        warnings.append(f"manager chain truncated at {_MAX_MANAGER_DEPTH} levels")
        return tuple(managers), tuple(warnings)

    def _direct_report_nodes(
        self,
        person_id: str,
        *,
        depth: int,
        counter: _NodeCounter,
    ) -> tuple[tuple[OrgReportNode, ...], tuple[str, ...]]:
        if depth <= 0 or counter.exhausted:
            return (), ()
        response = self.graph.get(
            f"users/{_path_segment(person_id)}/directReports",
            query={"$select": _USER_SELECT, "$top": min(50, counter.remaining)},
        )
        nodes: list[OrgReportNode] = []
        warnings: list[str] = []
        for item in response.get("value", []):
            if counter.exhausted:
                warnings.append(f"direct reports truncated at {counter.max_nodes} nodes")
                break
            person = _person_from_directory_object(item)
            if person is None:
                warnings.append("skipped unsupported direct report directory object")
                continue
            counter.increment()
            children, child_warnings = self._direct_report_nodes(
                person.id,
                depth=depth - 1,
                counter=counter,
            )
            warnings.extend(child_warnings)
            nodes.append(OrgReportNode(person=person, direct_reports=children))
        if response.get("@odata.nextLink"):
            warnings.append("direct reports truncated at first Graph page")
        return tuple(nodes), tuple(warnings)


@dataclass
class _NodeCounter:
    max_nodes: int
    count: int = 0

    @property
    def exhausted(self) -> bool:
        return self.count >= self.max_nodes

    @property
    def remaining(self) -> int:
        return max(0, self.max_nodes - self.count)

    def increment(self) -> None:
        self.count += 1


def _looks_like_direct_identifier(value: str) -> bool:
    return "@" in value or bool(
        re.fullmatch(
            r"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-"
            r"[0-9a-fA-F]{4}-[0-9a-fA-F]{12}",
            value,
        )
    )


def _person_from_directory_object(item: dict[str, Any]) -> DirectoryPerson | None:
    odata_type = _string_value(item.get("@odata.type"))
    if odata_type and odata_type not in {
        "#microsoft.graph.user",
        "#microsoft.graph.orgContact",
        "microsoft.graph.user",
        "microsoft.graph.orgContact",
    }:
        return None
    return _person_from_item(item)


def _person_from_item(item: dict[str, Any]) -> DirectoryPerson:
    odata_type = _string_value(item.get("@odata.type"))
    return DirectoryPerson(
        id=_string_value(item.get("id")),
        display_name=_string_value(item.get("displayName")),
        mail=_string_value(item.get("mail")),
        user_principal_name=_string_value(item.get("userPrincipalName")),
        job_title=_string_value(item.get("jobTitle")),
        department=_string_value(item.get("department")),
        office_location=_string_value(item.get("officeLocation")),
        mobile_phone=_string_value(item.get("mobilePhone")),
        type=odata_type.rsplit(".", 1)[-1].lstrip("#") if odata_type else "user",
    )


def _escape_search_value(value: str) -> str:
    return value.replace("\\", "\\\\").replace('"', '\\"')


def _escape_odata_string(value: str) -> str:
    return value.replace("'", "''")


def _path_segment(value: str) -> str:
    return quote(value.strip(), safe="")


def _string_value(value: Any) -> str:
    if isinstance(value, str):
        return value
    return ""
