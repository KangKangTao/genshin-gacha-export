import pathlib
import sys
import time

from gacha_metadata import (
    is_beyond_gacha_type,
    standard_gacha_query_type_ids,
)

from utils import logger

gen_path = pathlib.Path(sys.argv[0]).parent
from config import version


def id_generator():
    id = 1000000000000000000
    while True:
        id = id + 1
        yield str(id)


def _log_map(gachaLog):
    if "gachaLog" in gachaLog:
        logger.debug("gachaLog key 存在")
        return gachaLog["gachaLog"]
    return gachaLog


def _uid_timezone(uid):
    """UID 首位数推断服务器时区（UIGF v4 必填）；国服/亚服/台港澳均为 UTC+8。"""
    uid = str(uid)
    if uid.startswith("6"):
        return -5
    if uid.startswith("7"):
        return 1
    return 8


def _is_beyond_bucket(gacha_type, logs=None):
    if gacha_type in standard_gacha_query_type_ids:
        return False
    if is_beyond_gacha_type(gacha_type):
        return True
    return bool(logs)


def convert_legacy(uid, gachaLog):
    """UIGF v2.2：只包含传统祈愿，输出结构与旧版本保持一致。"""
    logger.debug("开始转换UIGF v2.2")
    all_gachaDictList = []

    for gacha_type in standard_gacha_query_type_ids:
        gacha_log = gachaLog.get(gacha_type, [])
        gacha_log = sorted(gacha_log, key=lambda gacha: gacha["time"], reverse=True)
        gacha_log.reverse()
        for gacha in gacha_log:
            gacha["uigf_gacha_type"] = gacha_type
        all_gachaDictList.extend(gacha_log)
    all_gachaDictList = sorted(all_gachaDictList, key=lambda gacha: gacha["time"])

    id = id_generator()
    for gacha in all_gachaDictList:
        if gacha.get("id", "") == "":
            gacha["id"] = next(id)
    all_gachaDictList = sorted(all_gachaDictList, key=lambda gacha: gacha["id"])

    UIGF_data = {}
    UIGF_data["info"] = {}
    UIGF_data["info"]["uid"] = uid
    UIGF_data["info"]["lang"] = "zh-cn"
    UIGF_data["info"]["export_time"] = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime())
    UIGF_data["info"]["export_app"] = "genshin-gacha-export"
    UIGF_data["info"]["export_app_version"] = version
    UIGF_data["info"]["uigf_version"] = "v2.2"
    UIGF_data["info"]["export_timestamp"] = int(time.time())
    UIGF_data["list"] = all_gachaDictList
    logger.debug("转换完成 {} 条", len(all_gachaDictList))
    return UIGF_data


def _standard_uigf_entry(gacha, bucket):
    entry = dict(gacha)
    entry["uigf_gacha_type"] = bucket
    return entry


def _beyond_uigf_entry(gacha, bucket, id_gen):
    op_gacha_type = str(gacha.get("op_gacha_type") or gacha.get("gacha_type") or bucket)
    gacha_id = str(gacha.get("id") or "")
    if not gacha_id:
        gacha_id = next(id_gen)
    item_name = gacha.get("item_name")
    if item_name is None:
        item_name = gacha.get("name", "")
    return {
        "id": gacha_id,
        "schedule_id": str(gacha.get("schedule_id") or gacha.get("gacha_id") or ""),
        "item_type": str(gacha.get("item_type") or ""),
        "item_id": str(gacha.get("item_id") or ""),
        "item_name": str(item_name or ""),
        "rank_type": str(gacha.get("rank_type") or ""),
        "time": str(gacha.get("time") or ""),
        "op_gacha_type": op_gacha_type,
    }


def convert_v4(uid, gachaLog):
    """UIGF v4.2：传统祈愿写入 hk4e，千星奇域颂愿写入 hk4e_ugc。"""
    logger.debug("开始转换UIGF v4.2")
    id_gen = id_generator()
    UIGF_data = {}
    UIGF_data["info"] = {
        "export_timestamp": int(time.time()),
        "export_app": "genshin-gacha-export",
        "export_app_version": version,
        "version": "v4.2",
    }
    timezone = _uid_timezone(uid)

    standard_entries = []
    lang = "zh-cn"
    for gacha_type in standard_gacha_query_type_ids:
        for gacha in gachaLog.get(gacha_type, []) or []:
            if gacha.get("lang"):
                lang = gacha["lang"]
            standard_entries.append(_standard_uigf_entry(gacha, gacha_type))
    standard_entries.sort(key=lambda gacha: gacha.get("time", ""))
    for gacha in standard_entries:
        if gacha.get("id", "") == "":
            gacha["id"] = next(id_gen)
    standard_entries.sort(key=lambda gacha: gacha.get("id", ""))

    if standard_entries:
        UIGF_data["hk4e"] = [
            {
                "uid": str(uid),
                "timezone": timezone,
                "lang": lang,
                "list": standard_entries,
            }
        ]

    beyond_entries = []
    beyond_lang = "zh-cn"
    for bucket, logs in gachaLog.items():
        if not _is_beyond_bucket(bucket, logs or []):
            continue
        for gacha in logs or []:
            if gacha.get("lang"):
                beyond_lang = gacha["lang"]
            beyond_entries.append(_beyond_uigf_entry(gacha, bucket, id_gen))

    if beyond_entries:
        beyond_entries.sort(key=lambda entry: entry["time"])
        UIGF_data["hk4e_ugc"] = [
            {
                "uid": str(uid),
                "timezone": timezone,
                "lang": beyond_lang,
                "list": beyond_entries,
            }
        ]
    logger.debug(
        "转换完成 {} 条（传统祈愿 {} 条，颂愿 {} 条）",
        len(standard_entries) + len(beyond_entries),
        len(standard_entries),
        len(beyond_entries),
    )
    return UIGF_data


def convert(uid, gachaLog):
    logger.debug("开始转换UIGF")
    gachaLog = _log_map(gachaLog)
    has_beyond_records = any(
        (logs or []) and _is_beyond_bucket(gacha_type, logs or [])
        for gacha_type, logs in gachaLog.items()
    )
    if has_beyond_records:
        return convert_v4(uid, gachaLog)
    # 没有颂愿记录时不改变旧导出文件的格式，旧工具仍可直接导入 v2.2。
    return convert_legacy(uid, gachaLog)
