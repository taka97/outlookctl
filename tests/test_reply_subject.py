"""Reply subject: no doubled "RE:" when the original already has a reply prefix."""

from outlookctl.outlook_com import reply_subject


def test_keeps_original_when_already_reply():
    assert reply_subject("RE: [BCT] - Báo cáo tuần", "RE: RE: [BCT] - Báo cáo tuần") == "RE: [BCT] - Báo cáo tuần"


def test_prefix_case_and_spacing():
    assert reply_subject("Re:Hello", "RE: Re:Hello") == "Re:Hello"
    assert reply_subject("AW: Hallo", "RE: AW: Hallo") == "AW: Hallo"


def test_uses_outlook_subject_for_new_thread():
    assert reply_subject("Hello", "RE: Hello") == "RE: Hello"


def test_word_starting_with_re_is_not_prefix():
    assert reply_subject("Report: Q4", "RE: Report: Q4") == "RE: Report: Q4"


def test_empty_original():
    assert reply_subject("", "RE: ") == "RE: "
