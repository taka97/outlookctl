"""Tests for the pure contact helpers and the contacts CLI parser."""

from outlookctl.cli import create_parser
from outlookctl.contacts_com import contact_matches, merge_notes

AN = {"name": "An Nguyen", "email": "an.nguyen@tsp.com.vn", "email2": "", "email3": "x@y.z"}


class TestMergeNotes:
    def test_into_empty(self):
        assert merge_notes("", "Lưu trữ: a@b.c") == "Lưu trữ: a@b.c"

    def test_appends_on_new_line(self):
        assert merge_notes("old\r\n", "new") == "old\r\nnew"

    def test_skips_duplicate_line(self):
        assert merge_notes("old\r\nnew", "new") == "old\r\nnew"

    def test_blank_append_keeps_notes(self):
        assert merge_notes("old", "  ") == "old"


class TestMatch:
    def test_by_name_case_insensitive(self):
        assert contact_matches(AN, name="an nguyen")

    def test_by_any_email(self):
        assert contact_matches(AN, email="AN.NGUYEN@tsp.com.vn")
        assert contact_matches(AN, email="x@y.z")

    def test_both_must_match(self):
        assert not contact_matches(AN, name="An Nguyen", email="other@x.com")

    def test_nothing_given_is_no_match(self):
        assert not contact_matches(AN)


class TestParser:
    def test_create_with_notes(self):
        args = create_parser().parse_args([
            "contacts", "create", "--name", "An Nguyen", "--email", "an@x.com",
            "--notes", "Lưu trữ: a@b.c",
        ])
        assert args.contacts_command == "create"
        assert args.notes == "Lưu trữ: a@b.c"

    def test_update_selector_and_new_values(self):
        args = create_parser().parse_args([
            "contacts", "update", "--email", "an@x.com", "--new-email", "an2@x.com",
            "--append-notes", "line",
        ])
        assert (args.email, args.new_email, args.append_notes) == ("an@x.com", "an2@x.com", "line")
        assert args.new_name is None

    def test_group_commands_still_parse(self):
        args = create_parser().parse_args(["contacts", "group", "show", "--name", "Technical Team"])
        assert args.group_command == "show"
