import json
import platform
import re
import time
import traceback
from pathlib import Path
from time import sleep
from urllib import parse

import requests

import uigf_converter
from config import Config, version
from gacha_metadata import (
    WEB_CACHE_PATH,
    WEB_CACHE_PATH_GLOB,
    beyond_query_type_ids,
    gacha_query_type_ids,
    gacha_query_type_dict,
    get_beyond_channel,
    get_beyond_report_type,
    get_gacha_type_name,
    standard_gacha_query_type_ids,
)
from utils import config_path, gen_path, logger, press_any_key_to_exit


def get_cloud_log_files():
    """返回按修改时间从新到旧排列的云·原神日志候选。

    每日日志可能很多，只取最近 10 份；NativeSDK.log、MiHoYoSDK.log
    是固定路径的 SDK 日志，不参与这个截断。
    """
    local = Path.home() / "AppData/Local"
    cloud_dirs = [
        local / "miHoYo/GenshinImpactCloudGame",
        local / "GenshinImpactCloudGame",
        local / "HoYoverse/GenshinImpactCloudGame",
    ]

    def mtime(path):
        try:
            return path.stat().st_mtime if path.is_file() else None
        except OSError:
            return None

    daily_logs = []
    sdk_logs = []
    for cloud_dir in cloud_dirs:
        for path in cloud_dir.glob("logs/GenshinImpactCloudGame_*.log"):
            m = mtime(path)
            if m is not None:
                daily_logs.append((m, path))
        for name in ("NativeSDK.log", "MiHoYoSDK.log"):
            path = cloud_dir / "config/logs" / name
            m = mtime(path)
            if m is not None:
                sdk_logs.append((m, path))

    daily_logs = sorted(daily_logs, key=lambda item: item[0], reverse=True)[:10]
    candidates = sorted(daily_logs + sdk_logs, key=lambda item: item[0], reverse=True)
    return [path for _, path in candidates]


def fetch_gacha_data():
    """获取传统祈愿与千星奇域颂愿，并把颂愿按实际子池分类。

    单个类型请求失败只记录警告并保留已获取的页，不中断其余类型。
    """
    gacha_logs = {gacha_type_id: [] for gacha_type_id in gacha_query_type_ids}
    for gacha_type_id in standard_gacha_query_type_ids:
        try:
            logs = get_gacha_logs(gacha_type_id)
        except Exception:
            logger.warning(f"获取 {get_gacha_type_name(gacha_type_id)} 失败，跳过该类型")
            logger.debug(traceback.format_exc())
            logs = []
        gacha_logs[gacha_type_id] = logs or []

    for channel in beyond_query_type_ids:
        try:
            logs = get_gacha_logs(channel)
        except Exception:
            logger.warning(f"获取 {get_gacha_type_name(channel)} 失败，跳过该类型")
            logger.debug(traceback.format_exc())
            logs = []
        for log in logs or []:
            report_type = get_beyond_report_type(log.get("op_gacha_type"), channel)
            gacha_logs.setdefault(report_type, []).append(log)
    return {"gachaLog": gacha_logs}


def extract_uid(gacha_data):
    for logs in gacha_data.get("gachaLog", {}).values():
        for log in logs or []:
            uid = log.get("uid")
            if uid:
                return str(uid)
    return None


def main():
    logger.info("开始获取抽卡记录")

    gacha_data = fetch_gacha_data()
    uid = extract_uid(gacha_data)
    if not uid:
        logger.error("没有从任何祈愿或颂愿记录中获取到 UID，无法保存导出文件")
        return
    gacha_data["uid"] = uid
    local_data_file_path = gen_path / f"gachaData-{uid}.json"

    if local_data_file_path.is_file():
        with open(local_data_file_path, "r", encoding="utf-8") as f:
            local_data = json.load(f)
        merge_data = merge_data_func(local_data, gacha_data)
    else:
        merge_data = gacha_data

    gacha_type_map = dict(gacha_query_type_dict)
    for gacha_type in merge_data["gachaLog"]:
        gacha_type_map.setdefault(gacha_type, get_gacha_type_name(gacha_type))
    merge_data["gachaType"] = gacha_type_map
    logger.info("开始写入JSON")
    # 待合并数据 gachaData-{uid}.json
    with open(gen_path / f"gachaData-{uid}.json", "w", encoding="utf-8") as f:
        json.dump(merge_data, f, ensure_ascii=False, sort_keys=False, indent=4)
    # 备份历史数据防止爆炸 gachaData-{uid}-{t}.json
    t = time.strftime("%Y%m%d%H%M%S", time.localtime())
    with open(gen_path / f"gachaData-{uid}-{t}.json", "w", encoding="utf-8") as f:
        json.dump(merge_data, f, ensure_ascii=False, sort_keys=False, indent=4)
    logger.debug("写入完成")

    if s.get_key("FLAG_AUTO_ARCHIVE"):
        logger.info("开始自动归档")
        archive_path = gen_path / "archive"
        if not archive_path.exists():
            archive_path.mkdir()
        logger.debug("归档目录 {} 已创建".format(archive_path))
        files = list(gen_path.iterdir())
        archive_uigf = [f for f in files if re.match(r"UIGF_gachaData-\d+-\d+.json", f.name)]
        archive_json = [f for f in files if re.match(r"gachaData-\d+-\d+.json", f.name)]
        archive_xlsx = [f for f in files if re.match(r"gachaExport-\d+-\d+.xlsx", f.name)]
        archive_files = archive_uigf + archive_json + archive_xlsx
        logger.debug("待归档文件 {}".format(archive_files))
        for file in archive_files:
            try:
                file.rename(archive_path / file.name)
                logger.info("已归档 {}".format(file))
            except Exception:
                logger.error("归档失败 {}".format(file))
                logger.debug(traceback.format_exc())
                try:
                    file.unlink()
                except Exception:
                    pass
        logger.debug("归档完成")

    if s.get_key("FLAG_UIGF_JSON"):
        logger.info("开始写入UIGF JSON")
        with open(gen_path / f"UIGF_gachaData-{uid}-{t}.json", "w", encoding="utf-8") as f:
            UIGF_data = uigf_converter.convert(uid, merge_data)
            json.dump(UIGF_data, f, ensure_ascii=False, sort_keys=False, indent=4)
        logger.debug("写入完成")

    if s.get_key("FLAG_WRITE_XLSX"):
        import write_xlsx

        write_xlsx.write(uid, merge_data)

    if s.get_key("FLAG_SHOW_REPORT"):
        import render_html

        render_html.write(uid, merge_data)

    press_any_key_to_exit()


def merge_data_func(local_data, gacha_data):
    local_logs = local_data.get("gachaLog")
    if not isinstance(local_logs, dict):
        local_logs = {}
        local_data["gachaLog"] = local_logs
    fetched_logs = gacha_data.get("gachaLog")
    if not isinstance(fetched_logs, dict):
        fetched_logs = {}
        gacha_data["gachaLog"] = fetched_logs

    # 旧版本保存的 JSON 没有颂愿键；新请求也可能没有某一性别。
    # 两边都补齐空列表，并保留历史文件中已有、当前未出现的额外类型。
    banners = list(gacha_query_type_ids)
    banners += [banner for banner in list(local_logs) + list(fetched_logs) if banner not in banners]
    for banner in banners:
        if local_logs.get(banner) is None:
            local_logs[banner] = []
        if fetched_logs.get(banner) is None:
            fetched_logs[banner] = []
        banner_local = local_logs[banner]
        banner_get = fetched_logs[banner]

        if banner_get == banner_local:
            pass
        else:
            flaglist = [1] * len(banner_get)
            loc = [[i.get("time"), i.get("name", i.get("item_name"))] for i in banner_local]
            for i in range(len(banner_get)):
                gachaGet = banner_get[i]
                get = [gachaGet.get("time"), gachaGet.get("name", gachaGet.get("item_name"))]
                if get in loc:
                    pass
                else:
                    flaglist[i] = 0

            tempData = []
            for i in range(len(banner_get)):
                if flaglist[i] == 0:
                    gachaGet = banner_get[i]
                    tempData.insert(0, gachaGet)
            logger.info("合并 {} 追加了 {} 条记录".format(get_gacha_type_name(banner), len(tempData)))
            for i in tempData:
                local_logs[banner].insert(0, i)

    return local_data


def normalize_beyond_record(log, channel):
    """把颂愿原始记录规范成内部祈愿记录，同时保留颂愿专有字段。"""
    op_gacha_type = str(log.get("op_gacha_type") or log.get("gacha_type") or channel)
    return {
        "uid": str(log.get("uid") or ""),
        # 现有导出逻辑用 gacha_type 识别物品所属卡池；颂愿的真实池号是 op_gacha_type。
        "gacha_type": op_gacha_type,
        "op_gacha_type": op_gacha_type,
        "item_id": str(log.get("item_id") or ""),
        "count": str(log.get("count") or "1"),
        "time": str(log.get("time") or ""),
        "name": log.get("item_name") or log.get("name") or "",
        "lang": log.get("lang") or "zh-cn",
        "item_type": str(log.get("item_type") or ""),
        "rank_type": str(log.get("rank_type") or ""),
        "id": str(log.get("id") or ""),
        "schedule_id": str(log.get("schedule_id") or ""),
        "region": str(log.get("region") or ""),
        "is_up": str(log.get("is_up") or ""),
    }


def _get_page(gacha_type_id, endpoint, size, page, end_id):
    """请求一页；正常返回 list，错误返回 None（调用方保留已取到的记录）。"""
    display_name = get_gacha_type_name(gacha_type_id)
    api = get_api(gacha_type_id, size, page, end_id, endpoint=endpoint)
    try:
        r = requests.get(api, timeout=20)
    except Exception as e:
        # 不直接记录异常文本：requests 的异常里可能带含 authkey 的完整 URL。
        logger.warning(f"请求 {display_name} 第 {page} 页失败（{type(e).__name__}），停止获取该类型")
        return None
    try:
        j = json.loads(r.content.decode())
    except Exception as e:
        logger.warning(f"解析 {display_name} 第 {page} 页响应失败（{type(e).__name__}），停止获取该类型")
        return None
    if not isinstance(j, dict):
        logger.warning(f"获取 {display_name} 返回的响应不是对象，停止获取该类型")
        return None

    retcode = j.get("retcode", 0)
    if retcode not in (0, "0", None):
        logger.warning(f"获取 {display_name} 返回错误 retcode={retcode} message={j.get('message', '')}，停止获取该类型")
        return None
    data = j.get("data")
    if not isinstance(data, dict):
        logger.warning(f"获取 {display_name} 返回空 data，停止获取该类型")
        return None
    gacha = data.get("list")
    if not isinstance(gacha, list):
        logger.warning(f"获取 {display_name} 返回的 list 无效，停止获取该类型")
        return None
    return gacha


def _fetch_gacha_logs(gacha_type_id, endpoint, normalize=None):
    size = "20"
    # api限制一页最大20
    gacha_list = []
    end_id = "0"
    display_name = get_gacha_type_name(gacha_type_id)
    for page in range(1, 9999):
        logger.info(f"正在获取 {display_name} 第 {page} 页")
        gacha = _get_page(gacha_type_id, endpoint, size, page, end_id)
        if gacha is None or not len(gacha):
            break
        for item in gacha:
            gacha_list.append(normalize(item) if normalize else item)
        next_end_id = str(gacha[-1].get("id") or "") if isinstance(gacha[-1], dict) else ""
        if not next_end_id or next_end_id == end_id:
            logger.warning(f"{display_name} 返回的分页游标没有变化，停止获取该类型以避免重复请求")
            break
        end_id = next_end_id
        # 颂愿接口对请求频率更敏感，放慢到约 1 秒/页，避免请求过快时提前返回空列表。
        sleep(1.0 if endpoint == "getBeyondGachaLog" else 0.5)

    return gacha_list


def get_gacha_logs(gacha_type_id):
    gacha_type_id = str(gacha_type_id)
    channel = get_beyond_channel(gacha_type_id)
    if channel:
        # 颂愿接口只接受聚合频道 1000/2000；按响应中的 op_gacha_type 分类。
        logs = _fetch_gacha_logs(
            channel,
            "getBeyondGachaLog",
            normalize=lambda log: normalize_beyond_record(log, channel),
        )
        if gacha_type_id in beyond_query_type_ids:
            return logs
        wanted = get_beyond_report_type(gacha_type_id, gacha_type_id)
        return [log for log in logs if get_beyond_report_type(log.get("op_gacha_type"), channel) == wanted]
    return _fetch_gacha_logs(gacha_type_id, "getGachaLog")


def to_api(url):
    url = str(url)
    logger.debug(url)
    spliturl = url.split("?")
    if "hoyoverse" in spliturl[0] or "webstatic-sea" in spliturl[0] or "hk4e-api-os" in spliturl[0]:
        # https://gs.hoyoverse.com/genshin/event/e20190909gacha-v3/index.html?lang=zh-cn#/log
        spliturl[0] = "https://hk4e-api-os.hoyoverse.com/gacha_info/api/getGachaLog"
    else:
        # https://webstatic.mihoyo.com/hk4e/event/e20190909gacha-v3/index.html?lang=zh-cn#/log
        spliturl[0] = "https://public-operation-hk4e.mihoyo.com/gacha_info/api/getGachaLog"
    url = "?".join(spliturl)
    return url


def safe_int(s):
    try:
        return int(s)
    except ValueError:
        return 0


def url_query_dict(url):
    parsed = parse.urlparse(url)
    querys = parse.parse_qsl(parsed.query)
    return dict(querys)


def get_api(gachaType, size, page, end_id="", endpoint="getGachaLog"):
    param_dict = url_query_dict(url)
    param_dict["size"] = size
    param_dict["gacha_type"] = gachaType
    param_dict["page"] = page
    param_dict["lang"] = "zh-cn"
    param_dict["end_id"] = end_id
    param = parse.urlencode(param_dict)
    path = str(url).split("?")[0]
    if endpoint == "getBeyondGachaLog":
        # 颂愿有独立接口；国际服域名也与传统祈愿不同。
        if "hoyoverse" in path or "hk4e-api-os" in path:
            path = "https://public-operation-hk4e-sg.hoyoverse.com/gacha_info/api/getBeyondGachaLog"
        else:
            path = "https://public-operation-hk4e.mihoyo.com/gacha_info/api/getBeyondGachaLog"
    elif endpoint != "getGachaLog":
        path = path.rsplit("/", 1)[0] + "/" + endpoint
    api = path + "?" + param
    return api


def check_api(url):
    if "?" not in url:
        logger.error("链接错误")
        return False
    try:
        r = requests.get(url)
        s = r.content.decode("utf-8")
        j = json.loads(s)
    except Exception:
        logger.error("API请求解析出错: " + traceback.format_exc())
        return False
    logger.debug(j)
    if not j["data"]:
        if j["message"] == "authkey timeout":
            logger.warning("链接过期")
        elif j["message"] == "authkey error":
            logger.warning("链接错误")
        else:
            logger.warning("数据为空，错误代码：" + j["message"])
        return False
    return True


if __name__ == "__main__":
    global url
    url = ""
    s = Config(config_path)
    logger.debug(f"config: {s.setting}")

    logger.info("项目主页: https://github.com/sunfkny/genshin-gacha-export")
    logger.info("作者: sunfkny")
    logger.info(f"版本: {version}")

    FLAG_CHECK_UPDATE = s.get_key("FLAG_CHECK_UPDATE")
    if FLAG_CHECK_UPDATE:
        try:
            import updater

            updater.update()
        except Exception:
            logger.error("检查更新失败: " + traceback.format_exc())

    FLAG_USE_CONFIG_URL = s.get_key("FLAG_USE_CONFIG_URL")
    if FLAG_USE_CONFIG_URL:
        logger.info("检查配置文件中的链接")
        url = s.get_key("url")
        url = to_api(url)
        if check_api(url):
            logger.info("配置文件中的链接可用")
            logger.warning("如需多账号请设置 FLAG_USE_CONFIG_URL 为 false 关闭链接缓存")
            main()

    FLAG_USE_CLIPBOARD = s.get_key("FLAG_USE_CLIPBOARD")
    if platform.system() not in ["Windows", "Darwin", "Linux"]:
        logger.warning(f"{platform.system()} 无法使用剪贴板获取链接")
        FLAG_USE_CLIPBOARD = False
    if FLAG_USE_CLIPBOARD:
        try:
            from clipboard_utils import get_url_from_clipboard

            logger.info("使用剪贴板模式")
            url = get_url_from_clipboard()
            if url:
                url = to_api(url)
                logger.info("检查链接")
                if check_api(url):
                    main()
            else:
                logger.info("剪贴板中无链接")

        except Exception:
            logger.error("剪贴板模块出错: " + traceback.format_exc())

    FLAG_USE_CLOUDYS_LOG_URL = s.get_key("FLAG_USE_CLOUDYS_LOG_URL")
    if FLAG_USE_CLOUDYS_LOG_URL:
        from clipboard_utils import get_url_from_string

        cloud_logs = get_cloud_log_files()
        if not cloud_logs:
            logger.info("云·原神日志不存在")
        for log_cloudys in cloud_logs:
            try:
                log_text = log_cloudys.read_text(encoding="utf8", errors="ignore")
            except OSError as e:
                logger.warning(f"读取云·原神日志失败 {log_cloudys}: {e}")
                continue
            url = get_url_from_string(log_text)
            if not url:
                continue
            logger.info(f"使用云·原神日志 {log_cloudys}")
            url = to_api(url)
            logger.info("检查云·原神日志中的链接")
            if check_api(url):
                try:
                    s.set_key("url", url)
                except OSError as e:
                    logger.warning(f"保存链接到配置文件失败 {e}")
                main()
                break
            else:
                logger.warning(f"云·原神日志中的链接已失效 {log_cloudys}")
        else:
            if cloud_logs:
                logger.warning("云·原神日志中没有可用链接，请先在云·原神中打开抽卡记录页面再运行")

    FLAG_USE_LOG_URL = s.get_key("FLAG_USE_LOG_URL")
    if platform.system() != "Windows":
        logger.warning("非 Windows 系统无法使用日志获取链接")
        FLAG_USE_LOG_URL = False
    if FLAG_USE_LOG_URL:
        try:
            from win32api import CopyFile, GetTempFileName, GetTempPath

            log_cn = Path().home() / "AppData/LocalLow/miHoYo/原神/output_log.txt"
            log_os = Path().home() / "AppData/LocalLow/miHoYo/Genshin Impact/output_log.txt"
            modifiy_time_cn = log_cn.stat().st_mtime if log_cn.exists() else 0
            modifiy_time_os = log_os.stat().st_mtime if log_os.exists() else 0
            log = None
            prefix = None
            if modifiy_time_cn > modifiy_time_os >= 0:
                log = log_cn
                logger.info(f"使用日志 {log}")
                prefix = b"https://webstatic.mihoyo.com/hk4e/event/e20190909gacha-v3/index.html"
            if modifiy_time_os > modifiy_time_cn >= 0:
                log = log_os
                logger.info(f"使用国际服日志 {log}")
                prefix = b"https://gs.hoyoverse.com/genshin/event/e20190909gacha-v3/index.html"
            assert log and prefix, "日志不存在"

            try:
                log_text = log.read_text(encoding="utf8")
            except UnicodeDecodeError as e:
                logger.debug(f"日志文件编码不是utf8, 尝试默认编码 {e}")
                log_text = log.read_text(errors="ignore")  # 忽略编码错误

            res = re.search("([A-Z]:/.+(GenshinImpact_Data|YuanShen_Data))", log_text)
            game_data = Path(res.group()) if res else None
            assert game_data, "未找到游戏路径"

            data_2 = game_data / WEB_CACHE_PATH
            modifiy_time_data_2 = data_2.stat().st_mtime if data_2.is_file() else 0
            for file in game_data.glob(WEB_CACHE_PATH_GLOB):
                if file.is_file() and file.stat().st_mtime > modifiy_time_data_2:
                    modifiy_time_data_2 = file.stat().st_mtime
                    data_2 = file

            assert data_2.is_file(), (
                f"缓存文件不存在: {data_2}（output_log.txt 最后修改于 "
                f"{time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(log.stat().st_mtime))}）"
            )
            logger.info(f"缓存文件 {data_2}")

            gge_tmp, _ = GetTempFileName(GetTempPath(), "gge", 0)
            gge_tmp = Path(gge_tmp)
            CopyFile(str(data_2), str(gge_tmp))

            logger.info("开始读取缓存")

            cache_file_bytes = gge_tmp.read_bytes()
            url_start = cache_file_bytes.rfind(prefix)
            url_end = cache_file_bytes.find(b"\0", url_start)
            url = cache_file_bytes[url_start:url_end].decode(errors="ignore")

            if gge_tmp.is_file():
                gge_tmp.unlink()
                logger.debug(f"删除临时文件{gge_tmp}")

            if url:
                url = to_api(url)
                logger.info("检查缓存文件中的最新链接")
                if check_api(url):
                    s = Config(config_path)
                    s.set_key("url", url)
                    main()
            else:
                logger.error("缓存文件中没有链接")
        except Exception as e:
            logger.error("日志读取模块出错: " + traceback.format_exc())
            press_any_key_to_exit()

    FLAG_USE_CAPTURE = s.get_key("FLAG_USE_CAPTURE")
    if platform.system() != "Windows":
        logger.warning("非 Windows 系统无法使用抓包获取链接")
        FLAG_USE_CAPTURE = False
    if FLAG_USE_CAPTURE:
        logger.info("使用抓包模式")
        try:
            from capture import capture

            FLAG_USE_CAPTURE_BINARY = str(s.get_key("FLAG_USE_CAPTURE_BINARY"))
            url = capture(FLAG_USE_CAPTURE_BINARY)
        except ModuleNotFoundError:
            logger.error("此版本没有抓包功能")
            press_any_key_to_exit()
        except Exception:
            logger.error("抓包模块出错: " + traceback.format_exc())
        if url:
            sleep(1)
            logger.info("检查链接")
            sleep(1)
            if check_api(url):
                main()
        else:
            logger.info("抓包模式获取链接失败")

    press_any_key_to_exit()
