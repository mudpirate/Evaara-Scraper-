# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Regression tests for the scraper recovery and district delivery pipeline.

Run:
    python -m unittest test_pipeline -v

These tests do not launch a browser. They cover the pure logic that used to
fail silently in production: crash classification, partial-cell journalling,
mobile rescue/review classification, place-ID dedupe, and the run-health
audit's treatment of startup network probes versus lost cells.
"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

import merge_district_delivery as merge
import scrape
from audit_run_health import scan_run
from scrape import is_crash_error, is_network_error


def write_workbook(path: Path, sheet: str, header: list[str],
                   rows: list[list]) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(header)
    for row in rows:
        ws.append(row)
    wb.save(path)
    return path


class CrashClassificationTests(unittest.TestCase):
    def test_page_and_target_crashes_are_recoverable(self):
        for message in (
            "Page crashed",
            "Target crashed",
            "TargetClosedError: Target closed",
            "Target page, context or browser has been closed",
            "Browser has been closed",
        ):
            with self.subTest(message=message):
                self.assertTrue(is_crash_error(Exception(message)))

    def test_plain_timeout_is_not_a_crash(self):
        self.assertFalse(is_crash_error(Exception("Timeout 30000ms exceeded")))
        self.assertFalse(is_network_error(Exception("Timeout 30000ms exceeded")))

    def test_network_errors_are_detected(self):
        self.assertTrue(is_network_error(Exception(
            "Page.goto: net::ERR_INTERNET_DISCONNECTED at "
            "https://www.google.com/maps")))


class ClassifyTests(unittest.TestCase):
    def row(self, title: str, category: str | None) -> dict:
        return {'title': title, 'categoryName': category}

    def test_core_mobile_category(self):
        relevance, reason, rescued = merge.classify(
            self.row('Mama Mobiles', 'Cell phone store'), 'shops')
        self.assertEqual(relevance, 'core')
        self.assertEqual(reason, '')
        self.assertEqual(rescued, '')

    def test_blank_category_mobile_title_is_rescued(self):
        relevance, reason, rescued = merge.classify(
            self.row('Aarushi mobile shop', None), 'partial')
        self.assertEqual(relevance, 'rescued')
        self.assertIn('mobile', reason)
        self.assertEqual(rescued, 'partial')

    def test_corrupt_category_is_cleaned_and_rescued(self):
        relevance, reason, rescued = merge.classify(
            self.row('Aj mobile & repairing center',
                     '\ue52e\nDirections'), 'filtered_out')
        self.assertEqual(relevance, 'rescued')
        self.assertEqual(rescued, 'filtered_out')

    def test_chain_store_with_electronics_category_is_review(self):
        relevance, _, _ = merge.classify(
            self.row('Croma', 'Electronics store'), 'shops')
        self.assertEqual(relevance, 'review')

    def test_cell_phone_category_beats_junk_looking_name(self):
        relevance, _, _ = merge.classify(
            self.row('Shiv Hotel JAISWAL', 'Cell phone store'), 'shops')
        self.assertEqual(relevance, 'core')

    def test_restaurant_without_phone_signal_is_filtered(self):
        relevance, reason, _ = merge.classify(
            self.row('Shree Restaurant', 'Restaurant'), 'shops')
        self.assertIsNone(relevance)
        self.assertIn('junk', reason)

    def test_auto_mobile_with_electronics_category_is_kept(self):
        relevance, _, _ = merge.classify(
            self.row('Alfa Auto Mobile', 'Electronics repair shop'), 'shops')
        self.assertEqual(relevance, 'electronics')

    def test_insurance_on_mobile_avenue_is_filtered(self):
        relevance, reason, _ = merge.classify(
            self.row('Mobile Avenue Insurance', 'Insurance agency'), 'shops')
        self.assertIsNone(relevance)
        self.assertIn('junk', reason)

    def test_devanagari_title_is_rescued(self):
        relevance, _, _ = merge.classify(
            self.row('कान्हा मोबाईल , नंदुरबार', None), 'shops')
        self.assertEqual(relevance, 'rescued')


class DedupeTests(unittest.TestCase):
    URL = ('https://www.google.com/maps/place/Mama+Mobiles/data='
           '!4m5!3m4!1s0x3be1a1b2c3d4e5f6:0x1234567890abcdef')

    def test_richest_copy_wins_and_blanks_are_filled(self):
        poor = {'title': 'Mama Mobiles', 'url': self.URL, 'phone': '',
                'street': '', 'relevance': 'core', '_source': 'partial'}
        rich = {'title': 'Mama Mobiles', 'url': self.URL,
                'phone': '098604 49955', 'street': 'Station Road',
                'relevance': 'core', '_source': 'city_rescrape'}
        shops, dupes, _ = merge.merge_rows([poor, rich])
        self.assertEqual(len(shops), 1)
        self.assertEqual(len(dupes), 1)
        self.assertEqual(shops[0]['phone'], '098604 49955')
        self.assertEqual(shops[0]['street'], 'Station Road')
        self.assertIn('partial', shops[0]['foundIn'])
        self.assertIn('city_rescrape', shops[0]['foundIn'])

    def test_same_title_and_phone_without_url_is_one_shop(self):
        a = {'title': 'SS Mobile', 'phone': '089561 80103',
             'street': 'Main Road', 'relevance': 'core', '_source': 'a'}
        b = {'title': 'SS Mobile', 'phone': '089561 80103',
             'street': 'Main Road', 'relevance': 'core', '_source': 'b'}
        shops, dupes, _ = merge.merge_rows([a, b])
        self.assertEqual(len(shops), 1)
        self.assertEqual(len(dupes), 1)

    def test_distinct_branches_stay_separate(self):
        a = {'title': 'SS Mobile', 'phone': '089561 80103',
             'street': 'Shahada', 'relevance': 'core', '_source': 'a'}
        b = {'title': 'SS Mobile', 'phone': '089568 20550',
             'street': 'Taloda', 'relevance': 'core', '_source': 'b'}
        shops, dupes, _ = merge.merge_rows([a, b])
        self.assertEqual(len(shops), 2)
        self.assertEqual(dupes, [])


class ExtractTabRecoveryTests(unittest.IsolatedAsyncioTestCase):
    class FakeProgress:
        def update(self, *args, **kwargs):
            pass

    async def test_crashed_extraction_tab_is_replaced_and_href_retried(self):
        calls = {'extract': 0}
        replacement = object()

        async def fake_extract(tab, href):
            calls['extract'] += 1
            if calls['extract'] == 1:
                raise Exception('Page crashed')
            return {'title': 'Mama Mobiles', 'url': href}

        async def fake_recover(ctx, tab):
            return replacement

        results: list[dict] = []
        failures = {'n': 0, 'hrefs': []}
        with patch.object(scrape, 'extract', fake_extract), \
                patch.object(scrape, 'recover_tab', fake_recover):
            await scrape._extract_worker(
                object(), ['https://maps.example/place/1'], results,
                __import__('asyncio').Lock(), self.FakeProgress(), 0,
                ctx=object(), failures=failures)

        self.assertEqual(len(results), 1)
        self.assertEqual(results[0]['title'], 'Mama Mobiles')
        self.assertEqual(calls['extract'], 2)
        self.assertEqual(failures['n'], 0)

    async def test_dead_context_propagates_so_main_can_rebuild(self):
        async def fake_extract(tab, href):
            raise Exception('Target crashed')

        async def fake_recover(ctx, tab):
            return None

        with patch.object(scrape, 'extract', fake_extract), \
                patch.object(scrape, 'recover_tab', fake_recover):
            with self.assertRaises(Exception):
                await scrape._extract_worker(
                    object(), ['https://maps.example/place/1'], [],
                    __import__('asyncio').Lock(), self.FakeProgress(), 0,
                    ctx=object(), failures={'n': 0, 'hrefs': []})


class AuditTests(unittest.TestCase):
    def test_partial_richer_than_final_forces_rerun(self):
        with tempfile.TemporaryDirectory() as tmp:
            run = Path(tmp)
            write_workbook(run / 'strip_09_mobile_all.xlsx', 'shops',
                           ['title'], [['A']])
            write_workbook(run / 'strip_09_mobile_all_partial.xlsx', 'shops',
                           ['title'], [['A'], ['B'], ['C']])
            (run / '_logs').mkdir()
            (run / '_logs' / 'strip_09.log').write_text(
                'Page crashed\nPage crashed\n', encoding='utf-8')
            report = scan_run(run)
            self.assertIn('strip_09', report['must_rerun'])
            info = report['units']['strip_09']
            self.assertEqual(info['final'], 1)
            self.assertEqual(info['partial'], 3)
            self.assertEqual(info['crashes'], 2)

    def test_startup_probe_disconnect_is_not_a_lost_cell(self):
        with tempfile.TemporaryDirectory() as tmp:
            run = Path(tmp)
            write_workbook(run / 'strip_01_mobile_all.xlsx', 'shops',
                           ['title'], [['A']])
            (run / '_logs').mkdir()
            (run / '_logs' / 'strip_01.log').write_text(
                'Error: Page.goto: net::ERR_INTERNET_DISCONNECTED at '
                'https://www.google.com/\n', encoding='utf-8')
            report = scan_run(run)
            self.assertNotIn('strip_01', report['must_rerun'])
            self.assertEqual(report['log_total']['startup_disconnect'], 1)
            self.assertEqual(report['log_total']['internet_disconnected'], 0)

    def test_maps_disconnect_forces_rerun(self):
        with tempfile.TemporaryDirectory() as tmp:
            run = Path(tmp)
            write_workbook(run / 'strip_02_mobile_all.xlsx', 'shops',
                           ['title'], [['A']])
            (run / '_logs').mkdir()
            (run / '_logs' / 'strip_02.log').write_text(
                'Error: Page.goto: net::ERR_INTERNET_DISCONNECTED at '
                'https://www.google.com/maps?q=cell+phone\n', encoding='utf-8')
            report = scan_run(run)
            self.assertIn('strip_02', report['must_rerun'])

    def test_missing_final_with_partial_is_flagged(self):
        with tempfile.TemporaryDirectory() as tmp:
            run = Path(tmp)
            write_workbook(run / 'strip_12_mobile_all_partial.xlsx', 'shops',
                           ['title'], [['A'], ['B']])
            report = scan_run(run)
            self.assertIn('strip_12', report['must_rerun'])
            info = report['units']['strip_12']
            self.assertIsNone(info['final'])
            self.assertEqual(info['partial'], 2)
            self.assertTrue(any('final missing' in r
                                for r in info['reasons']))


class WorkbookTests(unittest.TestCase):
    def test_writer_roundtrip_and_review_sheet(self):
        shops = [
            {'title': 'Mama Mobiles', 'phone': '098604 49955',
             'relevance': 'core', 'categoryName': 'Cell phone store',
             'foundIn': 'shops:a', 'sourceCount': 1},
            {'title': 'Croma', 'phone': '', 'relevance': 'review',
             'categoryName': 'Electronics store',
             'reviewReason': 'major mobile/electronics chain',
             'foundIn': 'shops:b', 'sourceCount': 1},
        ]
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / 'out.xlsx'
            merge.write_workbook(
                out, shops, [], [], [], [], [], {}, 'test district')
            wb_path = out
            import openpyxl
            wb = openpyxl.load_workbook(wb_path, read_only=True)
            try:
                self.assertEqual(
                    wb.sheetnames[:3], ['shops', 'review', 'rescued'])
                self.assertEqual(wb['shops'].max_row, 3)
                self.assertEqual(wb['review'].max_row, 2)
            finally:
                wb.close()


if __name__ == '__main__':
    unittest.main()
