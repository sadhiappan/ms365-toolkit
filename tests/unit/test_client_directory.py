from __future__ import annotations

from typing import Any

from ms365_toolkit.client.directory import DirectoryClient
from ms365_toolkit.client.exceptions import GraphAPIError


def test_get_org_tree_resolves_email_with_managers_and_reports() -> None:
    graph = _FakeGraph(
        {
            "users/owner%40example.com": _user("owner-1", "Owner", "owner@example.com"),
            "users/owner-1/manager": _user("manager-1", "Manager", "manager@example.com"),
            "users/manager-1/manager": GraphAPIError(
                404,
                "Request_ResourceNotFound",
                "not found",
            ),
            "users/owner-1/directReports": {
                "value": [
                    _user("report-1", "Report One", "report1@example.com"),
                    {"@odata.type": "#microsoft.graph.group", "id": "group-1"},
                ]
            },
        }
    )
    client = DirectoryClient(graph)

    tree = client.get_org_tree("owner@example.com")

    assert tree.person is not None
    assert tree.person.id == "owner-1"
    assert [manager.display_name for manager in tree.managers] == ["Manager"]
    assert [node.person.display_name for node in tree.direct_reports] == ["Report One"]
    assert tree.warnings == ("skipped unsupported direct report directory object",)
    assert graph.calls[0]["path"] == "users/owner%40example.com"
    assert graph.calls[0]["query"]["$select"][0] == "id"


def test_get_org_tree_falls_back_to_email_filter_when_upn_lookup_misses() -> None:
    graph = _FakeGraph(
        {
            "users/person%40example.com": GraphAPIError(
                404,
                "Request_ResourceNotFound",
                "not found",
            ),
            "users": {"value": [_user("person-1", "Person", "person@example.com")]},
            "users/person-1/manager": GraphAPIError(
                404,
                "Request_ResourceNotFound",
                "not found",
            ),
            "users/person-1/directReports": {"value": []},
        }
    )
    client = DirectoryClient(graph)

    tree = client.get_org_tree("person@example.com")

    assert tree.person is not None
    assert tree.person.id == "person-1"
    assert "mail eq 'person@example.com'" in graph.calls[1]["query"]["$filter"]


def test_get_org_tree_returns_ambiguous_name_candidates() -> None:
    graph = _FakeGraph(
        {
            "users": {
                "value": [
                    _user("person-1", "Alex Person", "alex1@example.com"),
                    _user("person-2", "Alex Person", "alex2@example.com"),
                ]
            }
        }
    )
    client = DirectoryClient(graph)

    tree = client.get_org_tree("Alex Person")

    assert tree.person is None
    assert [candidate.id for candidate in tree.ambiguous_candidates] == ["person-1", "person-2"]
    assert graph.calls[0]["headers"] == {"ConsistencyLevel": "eventual"}
    assert graph.calls[0]["query"]["$search"] == '"displayName:Alex Person"'


def test_get_org_tree_returns_no_match_result_when_name_not_found() -> None:
    graph = _FakeGraph({"users": {"value": []}})
    client = DirectoryClient(graph)

    tree = client.get_org_tree("Missing Person")

    assert tree.person is None
    assert tree.ambiguous_candidates == ()
    assert tree.warnings == ("no directory user matched the query",)


def test_get_org_tree_recurses_reports_and_honors_max_nodes() -> None:
    graph = _FakeGraph(
        {
            "users/owner%40example.com": _user("owner-1", "Owner", "owner@example.com"),
            "users/owner-1/manager": GraphAPIError(
                404,
                "Request_ResourceNotFound",
                "not found",
            ),
            "users/owner-1/directReports": {
                "value": [
                    _user("report-1", "Report One", "report1@example.com"),
                    _user("report-2", "Report Two", "report2@example.com"),
                ]
            },
            "users/report-1/directReports": {
                "value": [_user("child-1", "Child One", "child1@example.com")]
            },
        }
    )
    client = DirectoryClient(graph)

    tree = client.get_org_tree("owner@example.com", report_depth=2, max_nodes=2)

    assert [node.person.id for node in tree.direct_reports] == ["report-1"]
    assert tree.direct_reports[0].direct_reports[0].person.id == "child-1"
    assert tree.warnings == ("direct reports truncated at 2 nodes",)
    assert graph.calls[2]["path"] == "users/owner-1/directReports"
    assert graph.calls[2]["query"]["$top"] == 2
    assert graph.calls[3]["path"] == "users/report-1/directReports"
    assert graph.calls[3]["query"]["$top"] == 1


class _FakeGraph:
    def __init__(self, responses: dict[str, dict[str, Any] | GraphAPIError]) -> None:
        self.responses = responses
        self.calls: list[dict[str, Any]] = []

    def get(
        self,
        path: str,
        query: dict[str, Any] | None = None,
        *,
        headers: dict[str, str] | None = None,
    ) -> dict[str, Any]:
        self.calls.append({"path": path, "query": query or {}, "headers": headers or {}})
        response = self.responses[path]
        if isinstance(response, GraphAPIError):
            raise response
        return response


def _user(user_id: str, display_name: str, mail: str) -> dict[str, Any]:
    return {
        "@odata.type": "#microsoft.graph.user",
        "id": user_id,
        "displayName": display_name,
        "mail": mail,
        "userPrincipalName": mail,
        "jobTitle": "Director",
        "department": "Operations",
        "officeLocation": "HQ",
        "mobilePhone": "+15550123",
    }
