from __future__ import annotations

import hashlib
import unittest
from datetime import date
from typing import Any
from unittest.mock import patch

import pandas as pd

import main as schedule_bot


class FakePage:
    def __init__(self, tables: list[list[list[str]]], text: str) -> None:
        self._tables = tables
        self._text = text

    def extract_text(self) -> str:
        return self._text

    def extract_tables(self) -> list[list[list[str]]]:
        return self._tables


class FakePDF:
    def __init__(self, pages: list[FakePage]) -> None:
        self.pages = pages

    def __enter__(self) -> "FakePDF":
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        return None


def _make_xls_dataframes() -> tuple[pd.DataFrame, pd.DataFrame]:
    # Sheet 'Учебные группы': 10 rows x 7 cols
    rows_g = [[None] * 7 for _ in range(12)]
    rows_g[0][1] = "учебных занятий на 1 семестр 2026 - 2027 уч.года с 01.12.26 г."
    rows_g[2][1] = "ТЭТ-22"
    rows_g[3][1] = "Понедельник"
    rows_g[3][2] = "Вторник"
    rows_g[4][0] = "08.00-09.30"
    rows_g[5][1] = "Кл.час \"Разговор"
    rows_g[6][1] = "а.а/к3"
    rows_g[8][0] = "09.40-11.10"
    rows_g[9][1] = "Математические м"
    rows_g[10][1] = "а.234"
    df_groups = pd.DataFrame(rows_g)

    # Sheet 'Преподаватели': two teachers (Самойлова Т.А. and Иванов И.И.)
    rows_t = [[None] * 7 for _ in range(60)]
    rows_t[0][1] = "Самойлова Т.А."
    rows_t[1][1] = "Понедельник"
    rows_t[1][2] = "Вторник"
    rows_t[2][0] = "08.00-09.30"
    rows_t[3][2] = "ТЭТ-22   а.113"
    rows_t[4][2] = "Основы электронн"

    rows_t[26][1] = "Иванов И.И."
    rows_t[27][1] = "Понедельник"
    rows_t[28][0] = "09.40-11.10"
    rows_t[29][1] = "РЭУ-21   а.204"
    rows_t[30][1] = "Физика"
    df_teachers = pd.DataFrame(rows_t)
    return df_groups, df_teachers


class ParsePdfStructuredTests(unittest.TestCase):
    def test_parses_teacher_replacement_bz_cancellation_and_continuation_rows(self) -> None:
        fake_page = FakePage(
            tables=[
                [
                    ["ТЭТ-22", "4п", "Шибаева Н.А.", "Самойлова Т.А.", "113"],
                    ["", "5п", "Самойлова Т.А.", "б/з", ""],
                    ["", "1-3п", "Иванов И.И.", "Математические м а.234", ""],
                    ["РЭУ-21", "1п", "Петров П.П.", "Сидоров С.С.", ""],
                ]
            ],
            text=(
                "ЗАМЕНЫ\n"
                "07.12.2026 г. (понедельник) 2 курс (нижняя неделя)\n"
                "ТЭТ-22 4п Шибаева Н.А. Самойлова Т.А. 113\n"
            ),
        )

        with patch.object(schedule_bot.pdfplumber, "open", return_value=FakePDF([fake_page])):
            headers, entries = schedule_bot.parse_pdf_structured(b"%PDF-fake", "ТЭТ-22")

        self.assertEqual(len(headers), 2)
        self.assertEqual(len(entries), 3)

        self.assertEqual(entries[0]["pair_nums"], [4])
        self.assertFalse(entries[0]["is_cancellation"])
        self.assertEqual(entries[0]["replacement"], "Самойлова Т.А. 113")
        self.assertEqual(entries[0]["subjects"], [])

        self.assertEqual(entries[1]["pair_nums"], [5])
        self.assertTrue(entries[1]["is_cancellation"])
        self.assertEqual(entries[1]["subjects"], [])

        self.assertEqual(entries[2]["pair_nums"], [1, 2, 3])
        self.assertFalse(entries[2]["is_cancellation"])
        self.assertEqual(entries[2]["subjects"], ["Математические м"])

    def test_extract_date_from_texts(self) -> None:
        self.assertEqual(
            schedule_bot.extract_date_from_texts(["ЗАМЕНЫ на 07.12.26-g.pdf"]),
            "2026-12-07",
        )
        self.assertEqual(
            schedule_bot.extract_date_from_texts(["ЗАМЕНЫ на 07.12.2026 г."]),
            "2026-12-07",
        )
        self.assertEqual(
            schedule_bot.extract_date_from_texts(["Замены на 7 января"], reference_date=date(2026, 12, 28)),
            "2027-01-07",
        )

    def test_teacher_with_parenthetical_note_and_multiple_teachers_not_treated_as_subject(self) -> None:
        self.assertEqual(
            schedule_bot.extract_subjects_from_lines(["Коробенко С.В. (сам. раб.)"]),
            [],
        )
        self.assertEqual(
            schedule_bot.extract_subjects_from_lines(["Шмыглина А.Е. (Экзамен) 237"]),
            [],
        )
        self.assertEqual(
            schedule_bot.extract_subjects_from_lines(["Романова А.В. Астафьева Н.Б. 207 130б"]),
            [],
        )

    def test_stale_xls_fallback_url(self) -> None:
        self.assertEqual(
            schedule_bot._build_stale_xls_fallback_url(
                "https://rgkript.ru/wp-content/uploads//2026/12/15.12.2026-dlya-sajta_crd.xls",
                "Расписание учебных занятий с 22.12.2026",
            ),
            "https://rgkript.ru/wp-content/uploads/2026/12/22.12.2026-dlya-sajta_crd.xls",
        )
        self.assertIsNone(
            schedule_bot._build_stale_xls_fallback_url(
                "https://rgkript.ru/wp-content/uploads/2026/12/22.12.2026-dlya-sajta_crd.xls",
                "Расписание учебных занятий с 22.12.2026",
            )
        )


class ParseXlsStructuredTests(unittest.TestCase):
    def test_extracts_days_subjects_and_teacher_mapping(self) -> None:
        df_groups, df_teachers = _make_xls_dataframes()

        def fake_read_excel(_bio: Any, sheet_name: str, **_kwargs: Any) -> pd.DataFrame:
            if sheet_name == "Учебные группы":
                return df_groups
            if sheet_name == "Преподаватели":
                return df_teachers
            raise ValueError(sheet_name)

        with patch.object(schedule_bot.pd, "read_excel", side_effect=fake_read_excel):
            structured = schedule_bot.parse_xls_structured(b"xls-bytes", "ТЭТ-22")

        self.assertIsNotNone(structured)
        assert structured is not None
        self.assertEqual(structured["subjects"], ["Кл.час \"Разговор", "Математические м"])
        self.assertEqual(structured["teachers"], {"Самойлова Т.А.": ["Основы электронн"]})
        self.assertEqual(structured["other_teachers"], {"Иванов И.И.": ["Физика"]})


class BackfillWithoutTelegramResendTests(unittest.TestCase):
    def test_backfills_schedule_data_without_resending_telegram_when_state_matches(self) -> None:
        xls_bytes = b"fake-xls"
        pdf_bytes = b"fake-pdf"
        xls_url = "https://rgkript.ru/wp-content/uploads/2026/11/sched.xls"
        pdf_url = "https://rgkript.ru/wp-content/uploads/2026/12/ZAMENY-07.12.26-g.pdf"

        state = {
            "xls": {
                "url": xls_url,
                "sha256": hashlib.sha256(xls_bytes).hexdigest(),
                "title": "Расписание учебных занятий с 01.12.2026",
            },
            "pdfs": {
                pdf_url: {
                    "sha256": hashlib.sha256(pdf_bytes).hexdigest(),
                    "title": "ЗАМЕНЫ на 07.12.2026 г.",
                }
            },
        }
        schedule_data = {
            "schema_version": 1,
            "group_name": "ТЭТ-22",
            "updated_at": "",
            "xls": None,
            "replacements": {},
        }

        class FakeSession:
            def fetch_page_html(self, _url: str) -> str:
                return (
                    '<div class="page-content">'
                    f'<h3>Расписание учебных занятий с 01.12.2026</h3><table><a href="{xls_url}">XLS</a></table>'
                    f'<blockquote><a href="{pdf_url}">ЗАМЕНЫ на 07.12.2026 г.</a></blockquote>'
                    "</div>"
                )

            def fetch_bytes(self, url: str) -> bytes:
                return xls_bytes if url == xls_url else pdf_bytes

        df_groups, df_teachers = _make_xls_dataframes()

        def fake_read_excel(_bio: Any, sheet_name: str, **_kwargs: Any) -> pd.DataFrame:
            return df_groups if sheet_name == "Учебные группы" else df_teachers

        fake_page = FakePage(
            tables=[[["ТЭТ-22", "5п", "Самойлова Т.А.", "б/з", ""]]],
            text="ЗАМЕНЫ\n07.12.2026 г.\nТЭТ-22 5п Самойлова Т.А. б/з",
        )
        sent_msgs: list[str] = []
        sent_docs: list[str] = []

        with (
            patch.object(schedule_bot.pd, "read_excel", side_effect=fake_read_excel),
            patch.object(schedule_bot.pdfplumber, "open", return_value=FakePDF([fake_page])),
        ):
            state_changed, data_changed, sent_anything = schedule_bot.sync_schedule_and_data(
                browser_session=FakeSession(),
                state=state,
                schedule_data=schedule_data,
                group_name="ТЭТ-22",
                send_message_fn=sent_msgs.append,
                send_document_fn=lambda fn, _fb, _cap: sent_docs.append(fn),
                today=date(2026, 12, 7),
            )

        self.assertFalse(state_changed)
        self.assertTrue(data_changed)
        self.assertFalse(sent_anything)
        self.assertEqual(sent_msgs, [])
        self.assertEqual(sent_docs, [])
        self.assertIsNotNone(schedule_data["xls"])
        self.assertIn("2026-12-07", schedule_data["replacements"])
        rec = schedule_data["replacements"]["2026-12-07"]
        self.assertEqual(len(rec["entries"]), 1)
        self.assertTrue(rec["entries"][0]["is_cancellation"])


if __name__ == "__main__":
    unittest.main()
