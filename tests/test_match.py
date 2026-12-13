import json
import shutil

import pytest
from openpyxl import load_workbook

from match_ap import LABELS, ROOT, match, report


@pytest.fixture
def sample(tmp_path):
    return shutil.copytree(ROOT / "samples", tmp_path / "sample")


@pytest.mark.parametrize(
    "i,codes",
    list(
        enumerate(
            [
                "",
                "PRICE_VARIANCE",
                "",
                "OVER_BILLED",
                "MISSING_GRN",
                "",
                "DUPLICATE_INVOICE",
                "UNKNOWN_PO",
                "UNKNOWN_SKU",
                "PRICE_VARIANCE OVER_BILLED",
            ]
        )
    ),
)
def test_expected(sample, i, codes):
    assert list(match(sample)[i]["issues"]) == codes.split()


def test_split_receipts(sample):
    assert match(sample)[0]["received"] == 100


def test_partial(sample):
    assert match(sample)[3]["prior"] == 12


def test_duplicate_not_billed(sample):
    with (sample / "supplier_invoices.csv").open("a") as f:
        f.write("Cobalt,INV-888,1,PO-104,CB-21,1,95.00\n")
    assert match(sample)[-1]["prior"] == 10


@pytest.mark.parametrize(
    "name,old,new",
    [
        ("purchase_orders", "12.50", "12.501"),
        ("supplier_invoices", "INV-401", "=BAD"),
        ("goods_receipts", "60", "-1"),
        ("goods_receipts", "GR-02", "GR-01"),
        ("purchase_orders", "AX-42", "AX-40"),
        ("supplier_invoices", "qty", "amount"),
    ],
)
def test_invalid(sample, name, old, new):
    p = sample / (name + ".csv")
    p.write_text(p.read_text().replace(old, new))
    with pytest.raises(ValueError):
        match(sample)


def test_supplier_isolation(sample):
    p = sample / "supplier_invoices.csv"
    p.write_text(p.read_text().replace("Atlas", "Lumen"))
    assert "UNKNOWN_PO" in match(sample)[0]["issues"]


def test_xlsx(tmp_path, sample):
    file = tmp_path / "test.xlsx"
    report(match(sample), file)
    w = load_workbook(file)
    assert w.sheetnames == ["Summary", "Exceptions"]
    assert [w["Summary"][f"B{i}"].value for i in range(4, 8)] == [10, 3, 7, 8]
    assert w["Exceptions"].max_row == 11
    assert w["Exceptions"]["P4"].value == 9.1
    assert w["Exceptions"]["F5"].value == 5
    assert {c.value for c in w["Exceptions"]["D"][3:]} == set(LABELS.values())


def test_published_sample(sample, tmp_path):
    data = match(sample)
    html = (ROOT / "docs/index.html").read_text(encoding="utf8")
    assert json.loads(html.split('id="data">')[1].split("</script>")[0]) == json.loads(
        json.dumps(data, default=str)
    )
    report(data, tmp_path / "current.xlsx")
    for a, b in zip(
        load_workbook(tmp_path / "current.xlsx"),
        load_workbook(ROOT / "docs/three_way_match.xlsx"),
        strict=True,
    ):
        assert list(a.values) == list(b.values)
