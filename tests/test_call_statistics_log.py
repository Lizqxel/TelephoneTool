"""通話集計の調査ログ：詳細なしNGの内訳を書き、顧客を特定できる値は書かない。"""

import logging

from services.cti_accessibility import msaa_tables
from services.cti_statistics_service import log_history_rows


def row(when, result, detail, number="A-0001", product="自社コラボ", staff="山田　太郎"):
    return {"対応日時": when, "対応スタッフ": staff, "架電結果": result, "架電結果詳細": detail, "IP電話通話時間": "12",
            "管理番号": number, "通話ユニークID": "u1", "商材": product}


def test_history_log_counts_blank_ng_details_without_customer_numbers(caplog):
    rows = [row("2026/11/27 10:01:00", "NG", "アプローチNG", "X-111"),
            row("2026/11/27 10:02:00", "NG", "", "X-222"),
            row("2026/11/27 10:03:00", "NG", "-", "X-333"),
            row("2026/11/27 10:04:00", "留守", "-", "X-444"),
            row("2026/11/26 10:05:00", "NG", "", "X-555"),  # 別の日
            row("2026/11/27 10:06:00", "NG", "", "X-666", staff="別の人")]
    with caplog.at_level(logging.INFO, logger="call_statistics"):
        log_history_rows(rows, "2026-11-27", "山田 太郎")
    text = caplog.text
    assert "本人・2026-11-27分 4件" in text
    assert "('自社コラボ', 'NG', '詳細なし'), 2" in text
    assert "('自社コラボ', 'NG', '詳細あり'), 1" in text
    assert text.count("詳細なしNG：") == 2
    assert "X-" not in text  # 管理番号は書かない


def test_history_log_warns_when_detail_column_is_missing(caplog):
    rows = [{"対応日時": "2026/11/27 10:01:00", "対応スタッフ": "山田 太郎", "架電結果": "NG", "IP電話通話時間": "0"}]
    with caplog.at_level(logging.INFO, logger="call_statistics"):
        log_history_rows(rows, "2026-11-27", "山田 太郎")
    assert "「架電結果詳細」列がありません" in caplog.text
    assert "商材「（列なし）」" in caplog.text


def test_cell_read_failure_is_logged_without_values(caplog):
    nodes = [{"id": 0, "parent_id": -1, "role": 24, "name": "", "value": None},
             {"id": 1, "parent_id": 0, "role": 28, "name": "トップの行", "value": None},
             {"id": 2, "parent_id": 1, "role": 25, "name": "対応日時", "value": None},
             {"id": 3, "parent_id": 1, "role": 25, "name": "架電結果", "value": None},
             {"id": 4, "parent_id": 0, "role": 28, "name": "行 0", "value": None},
             {"id": 5, "parent_id": 4, "role": 29, "name": "対応日時 行 0", "value": "2026/11/27 10:00:00", "index": 0},
             {"id": 6, "parent_id": 4, "role": 29, "name": "架電結果 行 0", "value": None, "index": 1}]
    with caplog.at_level(logging.WARNING, logger="call_statistics"):
        try:
            msaa_tables([{"hwnd": 1, "nodes": nodes, "truncated": False, "errors": [], "columns": ["対応日時", "架電結果"]}])
        except RuntimeError:
            pass
        else:
            raise AssertionError("読めないセルはエラーにする")
    assert "セルの値を読めません：行 0／列「架電結果」" in caplog.text
    assert "2026/11/27" not in caplog.text
