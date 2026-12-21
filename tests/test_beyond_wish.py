"""Regression tests for 千星奇域·颂愿 export support.

All fixtures are synthetic. No real authkey, URL or personal gacha record is
stored in this file.
"""
import copy
import json
import re
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path
from unittest.mock import patch
from urllib.parse import parse_qs, urlsplit

from loguru import logger

import gacha_metadata
import main
import render_html
import uigf_converter
import write_xlsx

logger.remove()  # keep unittest output readable

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "tests" / "fixtures"
UID = "100000001"
STANDARD = json.loads((FIXTURES / "standard_records.json").read_text(encoding="utf-8"))
BEYOND = json.loads((FIXTURES / "beyond_records.json").read_text(encoding="utf-8"))
FAKE_API_URL = (
    "https://public-operation-hk4e.mihoyo.com/gacha_info/api/getGachaLog"
    "?authkey=fixture-not-a-secret&authkey_ver=1&sign_type=2&game_biz=hk4e_cn"
)
FEMALE_OPS = {"20021", "20022"}
MALE_OPS = {"20011", "20012"}


class FakeResponse:
    def __init__(self, payload=None, content=None):
        if content is None:
            content = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.content = content


class FakeSettings:
    def __init__(self):
        self.values = {
            "FLAG_AUTO_ARCHIVE": False,
            "FLAG_UIGF_JSON": True,
            "FLAG_WRITE_XLSX": True,
            "FLAG_SHOW_REPORT": True,
        }

    def get_key(self, key):
        return self.values.get(key, False)


def raw_beyond_with(event_filter=None, include_permanent=True):
    return {
        "1000": copy.deepcopy(BEYOND["1000"]) if include_permanent else [],
        "2000": [
            copy.deepcopy(row)
            for row in BEYOND["2000"]
            if event_filter is None or row["op_gacha_type"] in event_filter
        ],
    }


def make_logs(standard=None, beyond=None):
    standard = copy.deepcopy(STANDARD if standard is None else standard)
    beyond = raw_beyond_with() if beyond is None else beyond
    logs = {gacha_type: [] for gacha_type in gacha_metadata.gacha_query_type_ids}
    for channel in gacha_metadata.beyond_query_type_ids:
        for raw in beyond.get(channel, []):
            record = main.normalize_beyond_record(raw, channel)
            bucket = gacha_metadata.get_beyond_report_type(record["op_gacha_type"], channel)
            logs.setdefault(bucket, []).append(record)
    for gacha_type in gacha_metadata.standard_gacha_query_type_ids:
        logs[gacha_type] = standard.get(gacha_type, [])
    return logs


def api_responder(rows_by_type, errors=None, calls=None):
    errors = errors or {}
    calls = calls if calls is not None else []

    def fake_get(url, timeout=None):
        query = parse_qs(urlsplit(url).query)
        gacha_type = query.get("gacha_type", [""])[0]
        end_id = query.get("end_id", ["0"])[0]
        calls.append({"url": url, "query": query, "timeout": timeout})
        if gacha_type in errors:
            return FakeResponse(errors[gacha_type])
        rows = rows_by_type.get(gacha_type, [])
        page_rows = rows[:20] if end_id == "0" else []
        return FakeResponse({"retcode": 0, "message": "OK", "data": {"list": page_rows}})

    return fake_get, calls


def rows_for_main(raw_beyond=None, standard=None):
    raw_beyond = raw_beyond if raw_beyond is not None else BEYOND
    standard = standard if standard is not None else STANDARD
    rows = {gacha_type: copy.deepcopy(standard.get(gacha_type, [])) for gacha_type in gacha_metadata.standard_gacha_query_type_ids}
    rows["1000"] = copy.deepcopy(raw_beyond.get("1000", []))
    rows["2000"] = copy.deepcopy(raw_beyond.get("2000", []))
    return rows


# ----- minimal XLSX reader (stdlib only) -----
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"m": MAIN_NS, "r": REL_NS}


def _column_index(letters):
    value = 0
    for char in letters:
        value = value * 26 + ord(char) - ord("A") + 1
    return value


def read_xlsx(path):
    with zipfile.ZipFile(path) as archive:
        shared = []
        if "xl/sharedStrings.xml" in archive.namelist():
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            for item in root.findall("m:si", NS):
                shared.append("".join(node.text or "" for node in item.iter(f"{{{MAIN_NS}}}t")))
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {rel.get("Id"): rel.get("Target") for rel in relationships}
        result = {}
        for sheet in workbook.find("m:sheets", NS):
            target = targets[sheet.get(f"{{{REL_NS}}}id")]
            target = target.lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            root = ET.fromstring(archive.read(target))
            rows = []
            for row in root.findall(".//m:sheetData/m:row", NS):
                values = {}
                for cell in row.findall("m:c", NS):
                    column = _column_index(re.match(r"[A-Z]+", cell.get("r")).group())
                    raw_value = cell.find("m:v", NS)
                    if raw_value is None:
                        value = ""
                    elif cell.get("t") == "s":
                        value = shared[int(raw_value.text)]
                    else:
                        value = raw_value.text
                    values[column] = value
                width = max(values) if values else 0
                rows.append([values.get(index, "") for index in range(1, width + 1)])
            result[sheet.get("name")] = rows
        return result


class MetadataTests(unittest.TestCase):
    def test_standard_ids_and_400_mapping_are_preserved(self):
        self.assertEqual(
            list(gacha_metadata.standard_gacha_query_type_ids),
            ["100", "200", "301", "302", "500"],
        )
        self.assertEqual(list(gacha_metadata.gacha_query_type_ids)[:5], ["100", "200", "301", "302", "500"])
        self.assertEqual(gacha_metadata.gacha_type_dict["400"], "角色活动祈愿-2")
        self.assertNotIn("400", gacha_metadata.gacha_query_type_ids)

    def test_beyond_channels_and_gendered_subpools_are_distinct(self):
        self.assertEqual(list(gacha_metadata.beyond_query_type_ids), ["1000", "2000"])
        self.assertEqual(gacha_metadata.beyond_query_type_dict["1000"], "常驻颂愿")
        self.assertEqual(gacha_metadata.beyond_query_type_dict["2000"], "活动颂愿")
        self.assertEqual(gacha_metadata.gacha_query_type_dict["20021"], "奇偶·女性装扮活动颂愿")
        self.assertEqual(gacha_metadata.gacha_query_type_dict["20011"], "奇偶·男性装扮活动颂愿")
        self.assertEqual(gacha_metadata.gacha_type_dict["20021"], "奇偶·女性装扮活动颂愿")
        self.assertEqual(gacha_metadata.gacha_type_dict["20011"], "奇偶·男性装扮活动颂愿")
        self.assertEqual(gacha_metadata.gacha_type_dict["20022"], "奇偶·女性装扮活动颂愿")
        self.assertEqual(gacha_metadata.gacha_type_dict["20012"], "奇偶·男性装扮活动颂愿")
        self.assertEqual(gacha_metadata.get_beyond_channel("1000"), "1000")
        self.assertEqual(gacha_metadata.get_beyond_channel("2000"), "2000")
        self.assertEqual(gacha_metadata.get_beyond_channel("20021"), "2000")
        self.assertEqual(gacha_metadata.get_beyond_channel("20011"), "2000")
        self.assertEqual(gacha_metadata.get_beyond_report_type("20021"), "20021")
        self.assertEqual(gacha_metadata.get_beyond_report_type("20022"), "20021")
        self.assertEqual(gacha_metadata.get_beyond_report_type("20011"), "20011")
        self.assertEqual(gacha_metadata.get_beyond_report_type("20012"), "20011")
        self.assertEqual(gacha_metadata.get_beyond_report_type("2000"), "2000")
        self.assertEqual(gacha_metadata.get_top_rarity("1000"), "4")
        self.assertEqual(gacha_metadata.get_top_rarity("20021"), "5")
        self.assertEqual(gacha_metadata.get_top_rarity("301"), "5")


class ApiTests(unittest.TestCase):
    def setUp(self):
        self.sleep_patch = patch.object(main, "sleep", lambda _: None)
        self.sleep_patch.start()
        self.addCleanup(self.sleep_patch.stop)

    def _with_cn_url(self):
        helper = patch.object(main, "url", FAKE_API_URL, create=True)
        helper.start()
        self.addCleanup(helper.stop)

    def test_get_api_selects_beyond_endpoint_without_mutating_credentials(self):
        self._with_cn_url()
        beyond_url = main.get_api("2000", "20", 2, "end-id", endpoint="getBeyondGachaLog")
        parsed = urlsplit(beyond_url)
        query = parse_qs(parsed.query)
        self.assertEqual(parsed.netloc, "public-operation-hk4e.mihoyo.com")
        self.assertEqual(parsed.path, "/gacha_info/api/getBeyondGachaLog")
        self.assertEqual(query["gacha_type"], ["2000"])
        self.assertEqual(query["page"], ["2"])
        self.assertEqual(query["size"], ["20"])
        self.assertEqual(query["end_id"], ["end-id"])
        self.assertEqual(query["lang"], ["zh-cn"])
        self.assertEqual(query["authkey"], ["fixture-not-a-secret"])
        standard_url = main.get_api("301", "20", 1, "0")
        self.assertEqual(urlsplit(standard_url).path, "/gacha_info/api/getGachaLog")

    def test_get_api_uses_overseas_beyond_host(self):
        overseas = "https://hk4e-api-os.hoyoverse.com/gacha_info/api/getGachaLog?authkey=fake&game_biz=hk4e_global"
        with patch.object(main, "url", overseas, create=True):
            beyond_url = main.get_api("2000", "20", 1, "0", endpoint="getBeyondGachaLog")
            standard_url = main.get_api("301", "20", 1, "0")
        self.assertEqual(urlsplit(beyond_url).netloc, "public-operation-hk4e-sg.hoyoverse.com")
        self.assertEqual(urlsplit(beyond_url).path, "/gacha_info/api/getBeyondGachaLog")
        self.assertEqual(urlsplit(standard_url).netloc, "hk4e-api-os.hoyoverse.com")

    def test_beyond_fetch_paginates_and_female_subtypes_use_aggregate_request(self):
        self._with_cn_url()
        rows = copy.deepcopy(BEYOND["2000"])
        pages = [rows[:4], rows[4:], []]
        requests_seen = []

        def fake_get(url, timeout=None):
            requests_seen.append(url)
            return FakeResponse({"retcode": 0, "message": "OK", "data": {"list": pages[len(requests_seen) - 1]}})

        with patch.object(main.requests, "get", side_effect=fake_get):
            records = main.get_gacha_logs("20021")

        self.assertEqual(len(records), 5)
        self.assertEqual(Counter(record["op_gacha_type"] for record in records), {"20021": 4, "20022": 1})
        self.assertTrue(all(urlsplit(url).path.endswith("/getBeyondGachaLog") for url in requests_seen))
        self.assertTrue(all(parse_qs(urlsplit(url).query)["gacha_type"] == ["2000"] for url in requests_seen))
        self.assertEqual(
            [parse_qs(urlsplit(url).query)["end_id"][0] for url in requests_seen],
            ["0", rows[3]["id"], rows[-1]["id"]],
        )
        newest = records[0]
        self.assertEqual(newest["name"], "测试女性传说套装")
        self.assertEqual(newest["gacha_type"], "20021")
        self.assertEqual(newest["op_gacha_type"], "20021")
        self.assertEqual(newest["uid"], UID)
        self.assertEqual(newest["count"], "1")
        self.assertEqual(newest["lang"], "zh-cn")
        self.assertEqual(newest["schedule_id"], "68")
        self.assertEqual(newest["is_up"], "1")
        self.assertEqual(newest["time"], "2026-12-20 20:00:09")

    def test_male_empty_while_female_has_records(self):
        self._with_cn_url()
        female_only = raw_beyond_with(event_filter=FEMALE_OPS, include_permanent=False)
        fake_get, calls = api_responder(rows_for_main(raw_beyond=female_only, standard={}))
        with patch.object(main.requests, "get", side_effect=fake_get):
            female = main.get_gacha_logs("20021")
            male = main.get_gacha_logs("20011")
        self.assertEqual(len(female), 5)
        self.assertEqual(male, [])
        # Even the male subpool query has to go through the aggregate 2000 channel.
        self.assertTrue(all(call["query"]["gacha_type"] == ["2000"] for call in calls))
        self.assertTrue(all(urlsplit(call["url"]).path.endswith("/getBeyondGachaLog") for call in calls))

    def test_male_bucket_accepts_both_api_subcodes(self):
        self._with_cn_url()
        fake_get, _ = api_responder(rows_for_main(standard={}))
        with patch.object(main.requests, "get", side_effect=fake_get):
            male = main.get_gacha_logs("20011")
        self.assertEqual(Counter(record["op_gacha_type"] for record in male), {"20011": 3, "20012": 1})
        self.assertTrue(all(record["gacha_type"] in MALE_OPS for record in male))

    def test_error_and_empty_data_responses_return_empty_without_raising(self):
        self._with_cn_url()
        bad_responses = [
            ("nonzero_retcode", {"retcode": -1, "message": "模拟无权限", "data": None}),
            ("null_data_success", {"retcode": 0, "message": "OK", "data": None}),
            ("null_list", {"retcode": 0, "message": "OK", "data": {"list": None}}),
            ("missing_data", {"retcode": 0, "message": "OK"}),
            ("non_json", FakeResponse(content=b"<html>gateway error</html>")),
        ]
        for label, payload in bad_responses:
            with self.subTest(label=label):
                with patch.object(main.requests, "get", return_value=payload if isinstance(payload, FakeResponse) else FakeResponse(payload)):
                    self.assertEqual(main.get_gacha_logs("2000"), [])

    def test_failed_later_page_keeps_records_already_fetched(self):
        self._with_cn_url()
        first_page = copy.deepcopy(BEYOND["2000"])[:3]
        responses = [
            FakeResponse({"retcode": 0, "message": "OK", "data": {"list": first_page}}),
            FakeResponse({"retcode": 9901, "message": "模拟限流", "data": None}),
        ]
        with patch.object(main.requests, "get", side_effect=responses):
            records = main.get_gacha_logs("2000")
        self.assertEqual([record["id"] for record in records], [record["id"] for record in first_page])

    def test_request_exception_is_contained(self):
        self._with_cn_url()
        with patch.object(main.requests, "get", side_effect=TimeoutError("contains secret which must not be logged")):
            self.assertEqual(main.get_gacha_logs("2000"), [])

    def test_uid_extraction_skips_empty_values_and_can_use_new_records(self):
        data = {"gachaLog": {"100": [{"uid": ""}], "20021": [{"uid": UID}]}}
        self.assertEqual(main.extract_uid(data), UID)
        self.assertIsNone(main.extract_uid({"gachaLog": {"20011": [], "100": [{"uid": ""}]}}))
        self.assertIsNone(main.extract_uid({"gachaLog": {"20011": []}}))


class ConverterTests(unittest.TestCase):
    def test_legacy_export_is_unchanged_without_beyond_records(self):
        logs = make_logs(beyond={})
        result = uigf_converter.convert(UID, logs)
        self.assertEqual(result["info"]["uigf_version"], "v2.2")
        self.assertNotIn("hk4e_ugc", result)
        self.assertNotIn("hk4e", result)
        self.assertEqual(len(result["list"]), sum(len(STANDARD[key]) for key in STANDARD))
        by_id = {entry["id"]: entry for entry in result["list"]}
        self.assertEqual(by_id["1000000000000000023"]["gacha_type"], "400")
        self.assertEqual(by_id["1000000000000000023"]["uigf_gacha_type"], "301")
        self.assertEqual(by_id["1000000000000000022"]["uigf_gacha_type"], "301")
        self.assertEqual(by_id["1000000000000000042"]["uigf_gacha_type"], "500")

    def test_uigf_v42_keeps_standard_and_all_beyond_records(self):
        logs = make_logs()
        result = uigf_converter.convert(UID, {"gachaLog": logs})
        self.assertEqual(result["info"]["version"], "v4.2")
        self.assertNotIn("list", result)
        self.assertEqual(len(result["hk4e"]), 1)
        self.assertEqual(len(result["hk4e_ugc"]), 1)
        self.assertEqual(result["hk4e"][0]["uid"], UID)
        self.assertEqual(result["hk4e"][0]["timezone"], 8)
        self.assertEqual(result["hk4e_ugc"][0]["uid"], UID)
        self.assertEqual(result["hk4e_ugc"][0]["timezone"], 8)
        self.assertEqual(len(result["hk4e"][0]["list"]), 10)

        old_by_id = {entry["id"]: entry for entry in result["hk4e"][0]["list"]}
        self.assertEqual(old_by_id["1000000000000000023"]["gacha_type"], "400")
        self.assertEqual(old_by_id["1000000000000000023"]["uigf_gacha_type"], "301")
        self.assertTrue(all(entry["uigf_gacha_type"] in {"100", "200", "301", "302", "500"} for entry in result["hk4e"][0]["list"]))

        beyond_list = result["hk4e_ugc"][0]["list"]
        self.assertEqual(len(beyond_list), 13)
        expected_ops = Counter(row["op_gacha_type"] for row in BEYOND["1000"] + BEYOND["2000"])
        self.assertEqual(Counter(entry["op_gacha_type"] for entry in beyond_list), expected_ops)
        self.assertEqual(len({entry["id"] for entry in beyond_list}), 13)
        required = {"id", "schedule_id", "item_type", "item_id", "item_name", "rank_type", "time", "op_gacha_type"}
        self.assertTrue(all(required <= set(entry) for entry in beyond_list))
        sample = next(entry for entry in beyond_list if entry["id"] == "1790000000000000209")
        self.assertEqual(sample["item_name"], "测试女性传说套装")
        self.assertEqual(sample["item_id"], "265201")
        self.assertEqual(sample["schedule_id"], "68")
        self.assertEqual(sample["op_gacha_type"], "20021")
        self.assertEqual(sample["rank_type"], "5")
        self.assertNotIn("uigf_gacha_type", sample)
        self.assertNotIn("name", sample)

    def test_female_only_export_has_no_male_or_phantom_records(self):
        beyond = raw_beyond_with(event_filter=FEMALE_OPS, include_permanent=False)
        logs = make_logs(beyond=beyond)
        result = uigf_converter.convert(UID, logs)
        self.assertEqual(result["info"]["version"], "v4.2")
        self.assertEqual(len(result["hk4e"][0]["list"]), 10)
        beyond_list = result["hk4e_ugc"][0]["list"]
        self.assertEqual(len(beyond_list), 5)
        self.assertTrue(all(entry["op_gacha_type"] in FEMALE_OPS for entry in beyond_list))
        self.assertEqual(Counter(entry["op_gacha_type"] for entry in beyond_list), {"20021": 4, "20022": 1})
        self.assertEqual(logs["20011"], [])

    def test_male_only_and_empty_legacy_tables_still_export(self):
        beyond = raw_beyond_with(event_filter=MALE_OPS, include_permanent=False)
        logs = make_logs(standard={key: [] for key in STANDARD}, beyond=beyond)
        result = uigf_converter.convert(UID, logs)
        self.assertNotIn("hk4e", result)
        beyond_list = result["hk4e_ugc"][0]["list"]
        self.assertEqual(len(beyond_list), 4)
        self.assertEqual(Counter(entry["op_gacha_type"] for entry in beyond_list), {"20011": 3, "20012": 1})

    def test_both_gendered_pools_are_present_when_both_have_records(self):
        result = uigf_converter.convert(UID, make_logs())
        ops = {entry["op_gacha_type"] for entry in result["hk4e_ugc"][0]["list"]}
        self.assertTrue({"20021", "20011", "20022", "20012"} <= ops)

    def test_unknown_beyond_op_is_not_silently_dropped(self):
        logs = make_logs(standard={key: [] for key in STANDARD}, beyond={"1000": [], "2000": []})
        logs["20099"] = [{
            "id": "1790000000000000999", "schedule_id": "99", "item_type": "测试类别",
            "item_id": "999", "name": "未来测试物品", "rank_type": "3", "time": "2026-12-21 00:00:00",
            "gacha_type": "20099", "op_gacha_type": "20099", "uid": UID,
        }]
        result = uigf_converter.convert(UID, logs)
        self.assertEqual(result["hk4e_ugc"][0]["list"][0]["op_gacha_type"], "20099")
        self.assertEqual(result["hk4e_ugc"][0]["list"][0]["item_name"], "未来测试物品")

    def test_missing_item_id_gets_stable_generated_id(self):
        logs = make_logs(standard={key: [] for key in STANDARD}, beyond={"1000": [], "2000": []})
        logs["20021"] = [{
            "gacha_type": "20021", "op_gacha_type": "20021", "item_type": "装扮部件",
            "name": "测试无ID", "rank_type": "3", "time": "2026-12-20 00:00:00", "uid": UID,
        }]
        result = uigf_converter.convert(UID, logs)
        entry = result["hk4e_ugc"][0]["list"][0]
        self.assertRegex(entry["id"], r"^\d{19}$")
        self.assertEqual(entry["item_name"], "测试无ID")
        self.assertEqual(entry["op_gacha_type"], "20021")


class MergeTests(unittest.TestCase):
    def test_old_local_file_without_beyond_keys_is_extended_without_losing_old_records(self):
        local = {"uid": UID, "gachaType": copy.deepcopy(gacha_metadata.standard_gacha_query_type_dict), "gachaLog": copy.deepcopy(STANDARD)}
        fetched = {"gachaLog": make_logs(beyond=raw_beyond_with(event_filter=FEMALE_OPS, include_permanent=False))}
        merged = main.merge_data_func(local, fetched)
        for key in gacha_metadata.gacha_query_type_ids:
            self.assertIn(key, merged["gachaLog"])
        for key in gacha_metadata.standard_gacha_query_type_ids:
            self.assertEqual(merged["gachaLog"][key], STANDARD[key])
        self.assertEqual(len(merged["gachaLog"]["20021"]), 5)
        self.assertEqual(merged["gachaLog"]["20011"], [])
        self.assertEqual(merged["gachaLog"]["1000"], [])

    def test_repeated_merge_is_idempotent_for_gendered_buckets(self):
        local = {"uid": UID, "gachaLog": copy.deepcopy(STANDARD)}
        main.merge_data_func(local, {"gachaLog": make_logs()})
        expected = {key: [record["id"] for record in rows] for key, rows in local["gachaLog"].items()}
        main.merge_data_func(local, {"gachaLog": make_logs()})
        actual = {key: [record["id"] for record in rows] for key, rows in local["gachaLog"].items()}
        self.assertEqual(actual, expected)
        self.assertEqual(len(local["gachaLog"]["20021"]), 5)
        self.assertEqual(len(local["gachaLog"]["20011"]), 4)

    def test_existing_beyond_records_survive_when_future_fetch_has_no_records(self):
        local = {"uid": UID, "gachaLog": make_logs()}
        expected = {key: [record["id"] for record in rows] for key, rows in local["gachaLog"].items()}
        fetched = {"gachaLog": make_logs(beyond={"1000": [], "2000": []})}
        merged = main.merge_data_func(local, fetched)
        actual = {key: [record["id"] for record in rows] for key, rows in merged["gachaLog"].items()}
        self.assertEqual(actual, expected)
        self.assertEqual(len(merged["gachaLog"]["20021"]), 5)
        self.assertEqual(len(merged["gachaLog"]["20011"]), 4)
class ExportTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.tmp = Path(self.temp_dir.name)
        patches = [
            patch.object(write_xlsx, "gen_path", self.tmp),
            patch.object(render_html, "gacha_report_path", self.tmp / "gachaReport.html"),
            patch.object(render_html.webbrowser, "open_new_tab", lambda *args, **kwargs: True),
            patch.object(render_html.webbrowser, "register", lambda *args, **kwargs: None),
        ]
        for helper in patches:
            helper.start()
            self.addCleanup(helper.stop)

    def _write_xlsx(self, logs):
        write_xlsx.write(UID, {"gachaLog": copy.deepcopy(logs)})
        files = list(self.tmp.glob("gachaExport-*.xlsx"))
        self.assertEqual(len(files), 1)
        return read_xlsx(files[0])

    def _render(self, logs):
        render_html.write(UID, {"gachaLog": copy.deepcopy(logs)})
        path = self.tmp / "gachaReport.html"
        self.assertTrue(path.is_file())
        return path.read_text(encoding="utf-8")

    def test_xlsx_has_both_gendered_sheets_and_correct_rows(self):
        sheets = self._write_xlsx(make_logs())
        self.assertTrue({"新手祈愿", "常驻祈愿", "角色活动祈愿", "武器活动祈愿", "集录祈愿", "常驻颂愿", "奇偶·男性装扮活动颂愿", "奇偶·女性装扮活动颂愿", "原始数据"} <= set(sheets))
        female = sheets["奇偶·女性装扮活动颂愿"]
        male = sheets["奇偶·男性装扮活动颂愿"]
        self.assertEqual(len(female), 1 + 5)
        self.assertEqual(len(male), 1 + 4)
        self.assertEqual(female[0][:5], ["时间", "名称", "类别", "星级", "祈愿类型"])
        self.assertTrue(all(row[4] == "奇偶·女性装扮活动颂愿" for row in female[1:]))
        self.assertTrue(all(row[4] == "奇偶·男性装扮活动颂愿" for row in male[1:]))
        # Sheet rows are chronological (oldest first), while API/storage is newest first.
        self.assertEqual(female[1][1], "测试女性最早部件")
        self.assertEqual(female[-1][1], "测试女性传说套装")
        self.assertEqual(female[-1][3], "5")
        self.assertEqual(male[1][1], "测试男性另一子池部件")
        self.assertEqual(male[-1][1], "测试男性传说套装")
        self.assertEqual(len(sheets["常驻颂愿"]), 1 + 4)
        self.assertTrue(any(row[1] == "测试常驻二星形录" for row in sheets["常驻颂愿"]))

        raw = sheets["原始数据"]
        self.assertEqual(raw[0][0:11], ["count", "gacha_type", "id", "item_id", "item_type", "lang", "name", "rank_type", "time", "uid", "uigf_gacha_type"])
        self.assertEqual(raw[0][11:15], ["schedule_id", "op_gacha_type", "region", "is_up"])
        self.assertEqual(len(raw), 1 + 10 + 13)
        beyond_rows = [row for row in raw[1:] if len(row) > 12 and row[12] in {"1000", "20011", "20012", "20021", "20022"}]
        self.assertEqual(len(beyond_rows), 13)
        self.assertEqual(Counter(row[12] for row in beyond_rows), {"1000": 4, "20011": 3, "20012": 1, "20021": 4, "20022": 1})
        self.assertTrue(all(row[10] == "" for row in beyond_rows))
        female_row = next(row for row in beyond_rows if row[2] == "1790000000000000209")
        self.assertEqual(female_row[1], "20021")
        self.assertEqual(female_row[6], "测试女性传说套装")
        self.assertEqual(female_row[11], "68")
        standard_400 = next(row for row in raw[1:] if row[2] == "1000000000000000023")
        self.assertEqual(standard_400[1], "400")
        self.assertEqual(standard_400[10], "301")

    def test_xlsx_without_male_or_even_without_any_beyond_records_does_not_crash(self):
        female_only = make_logs(beyond=raw_beyond_with(event_filter=FEMALE_OPS, include_permanent=False))
        sheets = self._write_xlsx(female_only)
        self.assertEqual(len(sheets["奇偶·男性装扮活动颂愿"]), 1)  # header only
        self.assertEqual(len(sheets["奇偶·女性装扮活动颂愿"]), 1 + 5)
        self.assertEqual(len(sheets["常驻颂愿"]), 1)

        empty = make_logs(beyond={"1000": [], "2000": []})
        sheets = self._write_xlsx(empty)
        for name in ("常驻颂愿", "奇偶·男性装扮活动颂愿", "奇偶·女性装扮活动颂愿"):
            self.assertEqual(len(sheets[name]), 1)
        self.assertEqual(len(sheets["原始数据"]), 1 + 10)

    def test_html_shows_titles_counts_rank2_and_zero_record_new_types(self):
        html = self._render(make_logs())
        for title in ("奇偶·女性装扮活动颂愿", "奇偶·男性装扮活动颂愿", "常驻颂愿"):
            self.assertIn(f"<h2>{title}<a", html)
        self.assertEqual(html.count("<td>2星</td>"), 1)  # only the permanent Ode fixture has rank-2 records
        female_title = html.index("<h2>奇偶·女性装扮活动颂愿<a")
        female_section = html[female_title:female_title + 4200]
        self.assertIn("测试女性传说套装@5", female_section)
        self.assertIn(">1</td>", female_section)  # one 5-star in fixture while total five is checked below
        # Total cell immediately follows the total label.
        self.assertRegex(female_section, r"<td>总计</td>\s*<td[^>]*>5</td>")
        permanent_title = html.index("<h2>常驻颂愿<a")
        permanent_section = html[permanent_title:permanent_title + 4200].split('<div class="col-md-12 col-lg-6 col-xl-6"', 1)[0]
        self.assertRegex(permanent_section, r"<td>2星</td>\s*<td[^>]*>1</td>")
        self.assertRegex(permanent_section, r"<td>总计</td>\s*<td[^>]*>4</td>")
        self.assertIn("装扮套装x2", permanent_section)
        self.assertIn("装扮形录x1", permanent_section)
        # 常驻颂愿按 2/3/4 星展示，4 星承担其他池 5 星的位置。
        self.assertNotIn("<td>5星</td>", permanent_section)
        self.assertRegex(permanent_section, r"<td>4星</td>\s*<td[^>]*>2</td>")
        self.assertRegex(permanent_section, r"<td>3星</td>\s*<td[^>]*>1</td>")
        self.assertNotIn("5星平均出货次数:", permanent_section)
        self.assertIn("4星平均出货次数: 2.0", permanent_section)
        # 旧→新顺序：乙@3（第1~3抽），甲@1（紧接着下一抽）。
        self.assertIn("测试常驻四星套装·乙@3", permanent_section)
        self.assertIn("测试常驻四星套装·甲@1", permanent_section)
        self.assertEqual(html.count("4星平均出货次数:"), 1)
        self.assertEqual(html.count("4星历史记录:"), 1)
        self.assertEqual(html.count("5星平均出货次数:"), len(gacha_metadata.gacha_query_type_ids) - 1)
        self.assertEqual(html.count("5星历史记录:"), len(gacha_metadata.gacha_query_type_ids) - 1)
        self.assertEqual(html.count("5星平均出货次数: 暂无（无5星记录）"), 2)  # 仅 100、200 在 fixture 中无 5 星

    def test_html_female_only_has_empty_male_card_and_missing_keys_are_filled(self):
        female_only = make_logs(beyond=raw_beyond_with(event_filter=FEMALE_OPS, include_permanent=False))
        html = self._render(female_only)
        self.assertIn("<h2>奇偶·男性装扮活动颂愿<a", html)
        male_title = html.index("<h2>奇偶·男性装扮活动颂愿<a")
        male_section = html[male_title:male_title + 3200]
        self.assertRegex(male_section, r"<td>总计</td>\s*<td[^>]*>0</td>")
        self.assertNotIn("<td>2星</td>", male_section)
        self.assertIn("5星平均出货次数: 暂无（无5星记录）", male_section)
        self.assertIn("5星历史记录: 暂无", male_section)
        self.assertIn("<h2>常驻颂愿<a", html)
        permanent_title = html.index("<h2>常驻颂愿<a")
        permanent_section = html[permanent_title:permanent_title + 4200].split('<div class="col-md-12 col-lg-6 col-xl-6"', 1)[0]
        self.assertNotIn("<td>5星</td>", permanent_section)
        self.assertIn("<td>2星</td>", permanent_section)  # 即使为空，常驻颂愿也固定展示 2/3/4 星三行
        self.assertIn("4星平均出货次数: 暂无（无4星记录）", permanent_section)
        self.assertIn("4星历史记录: 暂无", permanent_section)
        self.assertEqual(html.count("5星平均出货次数:"), len(gacha_metadata.gacha_query_type_ids) - 1)
        self.assertEqual(html.count("5星历史记录:"), len(gacha_metadata.gacha_query_type_ids) - 1)
        # Even callers that omit the new keys still get their (empty) cards.
        html = self._render({key: copy.deepcopy(STANDARD[key]) for key in STANDARD})
        for title in ("奇偶·女性装扮活动颂愿", "奇偶·男性装扮活动颂愿", "常驻颂愿"):
            self.assertIn(f"<h2>{title}<a", html)

    def _run_main(self, rows, errors=None):
        fake_get, calls = api_responder(rows, errors=errors)
        with patch.object(main, "gen_path", self.tmp), \
                patch.object(main, "url", FAKE_API_URL, create=True), \
                patch.object(main, "sleep", lambda _: None), \
                patch.object(main.requests, "get", side_effect=fake_get), \
                patch.object(main, "press_any_key_to_exit", lambda *args, **kwargs: None), \
                patch.object(main, "s", FakeSettings(), create=True):
            main.main()
        return calls

    def _one(self, pattern):
        files = list(self.tmp.glob(pattern))
        self.assertEqual(len(files), 1, (pattern, files))
        return files[0]

    def test_main_end_to_end_with_both_new_gendered_pools(self):
        calls = self._run_main(rows_for_main())
        data_file = self.tmp / f"gachaData-{UID}.json"
        self.assertTrue(data_file.is_file())
        self.assertTrue((self.tmp / f"gachaData-{UID}-{self._backup_stamp(data_file)}.json").is_file())
        data = json.loads(data_file.read_text(encoding="utf-8"))
        self.assertEqual(data["uid"], UID)
        for key in gacha_metadata.standard_gacha_query_type_ids:
            self.assertEqual(len(data["gachaLog"][key]), len(STANDARD[key]))
        self.assertEqual(len(data["gachaLog"]["1000"]), 4)
        self.assertEqual(len(data["gachaLog"]["20021"]), 5)
        self.assertEqual(len(data["gachaLog"]["20011"]), 4)
        self.assertEqual(data["gachaType"]["20021"], "奇偶·女性装扮活动颂愿")
        self.assertEqual(data["gachaType"]["20011"], "奇偶·男性装扮活动颂愿")
        self.assertNotIn("400", data["gachaType"])  # raw record type 400 stays under storage bucket 301
        # Every API call for the new endpoint used an aggregate channel, never a subtype.
        beyond_calls = [call for call in calls if call["url"].split("?")[0].endswith("/getBeyondGachaLog")]
        self.assertTrue(beyond_calls)
        self.assertTrue(all(call["query"]["gacha_type"][0] in {"1000", "2000"} for call in beyond_calls))
        self.assertTrue(all("authkey=fixture-not-a-secret" in call["url"] for call in beyond_calls))

        uigf_path = self._one(f"UIGF_gachaData-{UID}-*.json")
        uigf_data = json.loads(uigf_path.read_text(encoding="utf-8"))
        self.assertEqual(uigf_data["info"]["version"], "v4.2")
        self.assertEqual(len(uigf_data["hk4e"][0]["list"]), 10)
        self.assertEqual(len(uigf_data["hk4e_ugc"][0]["list"]), 13)
        ops = Counter(entry["op_gacha_type"] for entry in uigf_data["hk4e_ugc"][0]["list"])
        self.assertEqual(ops, {"1000": 4, "20021": 4, "20022": 1, "20011": 3, "20012": 1})

        xlsx_path = self._one(f"gachaExport-{UID}-*.xlsx")
        sheets = read_xlsx(xlsx_path)
        self.assertEqual(len(sheets["奇偶·女性装扮活动颂愿"]), 1 + 5)
        self.assertEqual(len(sheets["奇偶·男性装扮活动颂愿"]), 1 + 4)
        html = (self.tmp / "gachaReport.html").read_text(encoding="utf-8")
        self.assertIn("<h2>奇偶·女性装扮活动颂愿<a", html)
        self.assertIn("<h2>奇偶·男性装扮活动颂愿<a", html)

    def _backup_stamp(self, data_file):
        # gachaData-{uid}-{YYYYmmddHHMMSS}.json; exclude the live file.
        matches = [path for path in data_file.parent.glob(f"gachaData-{UID}-*.json")]
        self.assertEqual(len(matches), 1)
        return matches[0].stem.rsplit("-", 1)[1]

    def test_main_male_empty_and_one_api_error_do_not_abort_other_types(self):
        rows = rows_for_main(raw_beyond=raw_beyond_with(event_filter=FEMALE_OPS, include_permanent=False))
        errors = {"302": {"retcode": -1, "message": "模拟该池无权限", "data": None}}
        self._run_main(rows, errors=errors)
        data = json.loads((self.tmp / f"gachaData-{UID}.json").read_text(encoding="utf-8"))
        self.assertEqual(data["gachaLog"]["302"], [])
        self.assertEqual(data["gachaLog"]["20011"], [])
        self.assertEqual(data["gachaLog"]["1000"], [])
        self.assertEqual(len(data["gachaLog"]["20021"]), 5)
        self.assertEqual(data["uid"], UID)
        # The old types unaffected by the simulated error still have their records.
        for key in ("100", "200", "301", "500"):
            self.assertEqual(len(data["gachaLog"][key]), len(STANDARD[key]))
        uigf_data = json.loads(self._one(f"UIGF_gachaData-{UID}-*.json").read_text(encoding="utf-8"))
        self.assertEqual(uigf_data["info"]["version"], "v4.2")
        ops = Counter(entry["op_gacha_type"] for entry in uigf_data["hk4e_ugc"][0]["list"])
        self.assertEqual(ops, {"20021": 4, "20022": 1})
        sheets = read_xlsx(self._one(f"gachaExport-{UID}-*.xlsx"))
        self.assertEqual(len(sheets["奇偶·男性装扮活动颂愿"]), 1)
        self.assertEqual(len(sheets["奇偶·女性装扮活动颂愿"]), 6)
        html = (self.tmp / "gachaReport.html").read_text(encoding="utf-8")
        male_section = html[html.index("<h2>奇偶·男性装扮活动颂愿<a"):][:3200]
        self.assertRegex(male_section, r"<td>总计</td>\s*<td[^>]*>0</td>")

    def test_main_with_no_beyond_records_keeps_old_types_and_legacy_uigf(self):
        rows = rows_for_main(raw_beyond={"1000": [], "2000": []})
        self._run_main(rows)
        data = json.loads((self.tmp / f"gachaData-{UID}.json").read_text(encoding="utf-8"))
        for key in ("1000", "20011", "20021"):
            self.assertEqual(data["gachaLog"][key], [])
        for key in gacha_metadata.standard_gacha_query_type_ids:
            self.assertEqual(data["gachaLog"][key], STANDARD[key])
        uigf_data = json.loads(self._one(f"UIGF_gachaData-{UID}-*.json").read_text(encoding="utf-8"))
        self.assertEqual(uigf_data["info"]["uigf_version"], "v2.2")
        self.assertEqual(len(uigf_data["list"]), 10)
        sheets = read_xlsx(self._one(f"gachaExport-{UID}-*.xlsx"))
        for key in ("1000", "20011", "20021"):
            self.assertEqual(len(sheets[gacha_metadata.gacha_query_type_dict[key]]), 1)
        html = (self.tmp / "gachaReport.html").read_text(encoding="utf-8")
        self.assertIn("<h2>奇偶·男性装扮活动颂愿<a", html)

    def test_main_uid_can_be_found_from_new_records_when_all_old_types_are_empty(self):
        rows = rows_for_main(
            raw_beyond=raw_beyond_with(event_filter=MALE_OPS, include_permanent=False),
            standard={key: [] for key in STANDARD},
        )
        self._run_main(rows)
        data = json.loads((self.tmp / f"gachaData-{UID}.json").read_text(encoding="utf-8"))
        self.assertEqual(data["uid"], UID)
        self.assertEqual(len(data["gachaLog"]["20011"]), 4)
        self.assertEqual(len(data["gachaLog"]["20021"]), 0)
        for key in gacha_metadata.standard_gacha_query_type_ids:
            self.assertEqual(data["gachaLog"][key], [])
        uigf_data = json.loads(self._one(f"UIGF_gachaData-{UID}-*.json").read_text(encoding="utf-8"))
        self.assertNotIn("hk4e", uigf_data)
        self.assertEqual(len(uigf_data["hk4e_ugc"][0]["list"]), 4)
        self.assertTrue((self.tmp / "gachaReport.html").is_file())
        sheets = read_xlsx(self._one(f"gachaExport-{UID}-*.xlsx"))
        self.assertEqual(len(sheets["奇偶·男性装扮活动颂愿"]), 5)

    def test_main_all_empty_returns_cleanly_without_files(self):
        rows = rows_for_main(raw_beyond={"1000": [], "2000": []}, standard={key: [] for key in STANDARD})
        self._run_main(rows)
        self.assertEqual(list(self.tmp.glob("gachaData-*.json")), [])
        self.assertEqual(list(self.tmp.glob("UIGF_gachaData-*.json")), [])

    def test_xlsx_keeps_account_uid_when_beyond_records_have_blank_uid(self):
        raw_events = [copy.deepcopy(row) for row in BEYOND["2000"] if row["op_gacha_type"] == "20021"]
        for row in raw_events:
            row["uid"] = ""
        logs = make_logs(beyond={"1000": [], "2000": raw_events})
        sheets = self._write_xlsx(logs)
        raw = sheets["原始数据"]
        beyond_rows = [row for row in raw[1:] if len(row) > 12 and row[12] == "20021"]
        self.assertEqual(len(beyond_rows), 4)
        # The writer must not let an empty record-level uid overwrite the account UID argument.
        self.assertTrue(all(row[9] == UID for row in beyond_rows))
        self.assertEqual(sheets["原始数据"][0][9], "uid")

if __name__ == "__main__":
    unittest.main()
