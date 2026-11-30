import csv
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))

import find_leads  # noqa: E402


def test_normalize_name_groups_branches():
    a = find_leads.normalize_name("Acme Fitness - North")
    b = find_leads.normalize_name("ACME FITNESS - South")
    assert a.startswith("acme")
    assert find_leads.normalize_name("Acme Gym").startswith("acme")


def test_name_to_slug_basic_and_rejects_sentences():
    assert find_leads.name_to_slug("Acme Fitness - North") == "acmefitness"
    assert find_leads.name_to_slug("The very best family salon and spa with the friendliest staff in town") is None
    assert find_leads.name_to_slug("") is None


def test_select_candidates_requires_no_website():
    places = [
        {"displayName": {"text": "Has Site"}, "websiteUri": "https://example.com", "_normalized_name": "has site"},
        {"displayName": {"text": "No Site"}, "_normalized_name": "no site", "nationalPhoneNumber": "000", "userRatingCount": 5},
    ]
    result = find_leads.select_candidates(places, 1)
    assert [r["name"] for r in result] == ["No Site"]


def test_select_candidates_branch_threshold():
    places = [
        {"displayName": {"text": "Acme North"}, "_normalized_name": "acme"},
        {"displayName": {"text": "Acme South"}, "_normalized_name": "acme"},
        {"displayName": {"text": "Solo"}, "_normalized_name": "solo"},
    ]
    result = find_leads.select_candidates(places, 2)
    assert {r["name"] for r in result} == {"Acme North", "Acme South"}
    assert all(r["branch_count_estimate"] == 2 for r in result)


def test_sanitize_sheet_name():
    assert find_leads.sanitize_sheet_name("A/B:C?") == "ABC"
    assert len(find_leads.sanitize_sheet_name("x" * 50)) == 31
    assert find_leads.sanitize_sheet_name("") == "Leads"


def test_demo_run_needs_no_key_or_network(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(find_leads, "API_KEY", None)
    monkeypatch.setattr(find_leads, "OUTPUT_FILE", str(tmp_path / "leads.csv"))
    monkeypatch.setattr(find_leads, "OUTPUT_XLSX_FILE", str(tmp_path / "leads.xlsx"))

    def no_network(*args, **kwargs):
        raise AssertionError("demo mode must not use the network")

    monkeypatch.setattr(find_leads.requests, "post", no_network)
    monkeypatch.setattr(find_leads.requests, "head", no_network)
    find_leads.main(["--demo"])
    rows = list(csv.DictReader(open(tmp_path / "leads.csv", encoding="utf-8")))
    names = [r["name"] for r in rows]
    assert "Example Diagnostics" not in names      # has a website, so it is not a lead
    assert "Demo Glow Salon" in names
    assert (tmp_path / "leads.xlsx").exists()
    assert rows == sorted(rows, key=lambda r: -int(r["review_count"]))


def test_missing_key_prints_help_and_does_nothing(capsys, monkeypatch):
    monkeypatch.setattr(find_leads, "API_KEY", None)
    find_leads.main([])
    assert "No API key found" in capsys.readouterr().out
