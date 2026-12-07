"""Tests for the pure rule spec helpers."""

import pytest

from outlookctl.rule_spec import (
    com_folder_path,
    normalize_rule,
    normalize_rule_file,
    plan_rules,
    rule_problems,
)

GITHUB = {
    "name": "GitHub",
    "conditions": {"sender_address": ["notifications@github.com", "noreply@github.com"]},
    "actions": {"move_to": "me@x.com/Inbox/Github/", "stop": True},
}


def test_com_folder_path():
    assert com_folder_path("\\\\me@x.com\\Inbox\\Github") == "me@x.com/Inbox/Github"


class TestNormalize:
    def test_canonical_form(self):
        rule = normalize_rule(GITHUB)
        assert rule == {
            "name": "GitHub",
            "enabled": True,
            "conditions": {"sender_address": ["notifications@github.com", "noreply@github.com"]},
            "exceptions": {},
            "actions": {"move_to": "me@x.com/Inbox/Github", "stop": True},
        }

    def test_single_string_becomes_list(self):
        rule = normalize_rule({**GITHUB, "conditions": {"subject": "[BBH]"}})
        assert rule["conditions"] == {"subject": ["[BBH]"]}

    def test_false_flags_are_dropped(self):
        rule = normalize_rule({**GITHUB, "actions": {"move_to": "a/Inbox", "stop": False}})
        assert rule["actions"] == {"move_to": "a/Inbox"}

    @pytest.mark.parametrize("bad, message", [
        ({**GITHUB, "name": " "}, "name is required"),
        ({**GITHUB, "conditions": {}}, "at least one condition"),
        ({**GITHUB, "actions": {}}, "at least one action"),
        ({**GITHUB, "conditions": {"from_name": ["x"]}}, "unsupported key"),
        ({**GITHUB, "conditions": {"subject": []}}, "non-empty"),
        ({**GITHUB, "actions": {"stop": "yes"}}, "true or false"),
        ({**GITHUB, "actions": {"move_to": "/"}}, "folder path"),
    ])
    def test_invalid(self, bad, message):
        with pytest.raises(ValueError, match=message):
            normalize_rule(bad)

    def test_file_rejects_duplicate_names(self):
        with pytest.raises(ValueError, match="Duplicate"):
            normalize_rule_file({"rules": [GITHUB, {**GITHUB, "name": "github"}]})

    def test_file_accepts_bare_list(self):
        assert len(normalize_rule_file([GITHUB])) == 1


class TestPlan:
    def test_create_update_unchanged_keep(self):
        want = normalize_rule_file([
            GITHUB,
            {"name": "Jira", "conditions": {"body": "Atlassian Jira"}, "actions": {"move_to": "a/Inbox/Jira"}},
            {"name": "New", "conditions": {"subject": "x"}, "actions": {"stop": True}},
        ])
        have = [
            {**want[0], "order": 1},
            {**want[1], "actions": {"move_to": None}, "order": 2},
            {"name": "Other", "enabled": True, "conditions": {}, "exceptions": {}, "actions": {}},
        ]
        plan = {p["name"]: p for p in plan_rules(have, want)}
        assert plan["GitHub"]["action"] == "unchanged"
        assert plan["Jira"]["action"] == "update"
        assert plan["Jira"]["changes"] == ["actions"]
        assert plan["New"]["action"] == "create"
        assert plan["Other"]["action"] == "keep"

    def test_name_match_is_case_insensitive(self):
        want = normalize_rule_file([GITHUB])
        plan = plan_rules([{**want[0], "name": "github"}], want)
        assert [p["action"] for p in plan] == ["unchanged"]

    def test_unsupported_parts_are_reported(self):
        want = normalize_rule_file([GITHUB])
        plan = plan_rules([{**want[0], "unsupported": ["action:PlaySound"]}], want)
        assert plan[0]["action"] == "unchanged"
        assert "PlaySound" in plan[0]["changes"][0]


def test_rule_problems_flags_missing_target():
    assert rule_problems({"actions": {"move_to": None, "stop": True}}) == [
        "move_to: target folder no longer exists"
    ]
    assert rule_problems({"actions": {"move_to": "a/Inbox"}}) == []
