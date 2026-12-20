import gacha_metadata
import uigf_converter
from utils import logger, gen_path
from gacha_metadata import (
    gacha_type_dict,
    get_gacha_type_name,
    standard_gacha_query_type_ids,
)


gachaInfo = []
gachaLog = []


def _safe_worksheet_name(name):
    name = str(name)
    for char in "[]:*?/\\":
        name = name.replace(char, "_")
    return name[:31]


def _raw_row(gacha, uigf_gacha_type=None):
    return [
        gacha.get("count", ""),
        gacha.get("gacha_type", ""),
        gacha.get("id", ""),
        gacha.get("item_id", ""),
        gacha.get("item_type", ""),
        gacha.get("lang", ""),
        gacha.get("name", ""),
        gacha.get("rank_type", ""),
        gacha.get("time", ""),
        gacha.get("uid", ""),
        uigf_gacha_type if uigf_gacha_type is not None else gacha.get("uigf_gacha_type", ""),
    ]


def write_logs(uid, gacha_log):
    import xlsxwriter
    import time

    t = time.strftime("%Y%m%d%H%M%S", time.localtime())
    workbook_path = gen_path / f"gachaExport-{uid}-{t}.xlsx"
    logger.debug(f"创建工作簿: {workbook_path}")
    workbook = xlsxwriter.Workbook(workbook_path)
    for key in gacha_log:
        gachaDictList = (gacha_log[key] or [])[::-1]
        gachaTypeName = _safe_worksheet_name(get_gacha_type_name(key))
        logger.debug("开始写入 {} {}", gachaTypeName, len(gachaDictList))
        worksheet = workbook.add_worksheet(gachaTypeName)
        content_css = workbook.add_format({"align": "left", "font_name": "微软雅黑", "border_color": "#c4c2bf", "bg_color": "#ebebeb", "border": 1})
        title_css = workbook.add_format(
            {"align": "left", "font_name": "微软雅黑", "color": "#757575", "bg_color": "#dbd7d3", "border_color": "#c4c2bf", "border": 1, "bold": True}
        )
        excel_header = ["时间", "名称", "类别", "星级", "祈愿类型", "总次数", "保底内"]
        worksheet.set_column("A:A", 22)
        worksheet.set_column("B:B", 14)
        worksheet.set_column("E:E", 14)
        worksheet.write_row(0, 0, excel_header, title_css)
        worksheet.freeze_panes(1, 0)
        counter = 0
        pity_counter = 0
        for gacha in gachaDictList:
            time_str = gacha["time"]
            name = gacha["name"]
            item_type = gacha["item_type"]
            rank_type = gacha["rank_type"]
            gacha_type = str(gacha["gacha_type"])
            # 记录级 uid 可能为空，不要覆盖函数参数 uid（后面 UIGF 导出需要账号 UID）。
            gacha_type_name = gacha_type_dict.get(gacha_type, "") or get_gacha_type_name(gacha_type)
            counter = counter + 1
            pity_counter = pity_counter + 1
            excel_data = [time_str, name, item_type, rank_type, gacha_type_name, counter, pity_counter]
            excel_data[3] = int(excel_data[3])
            worksheet.write_row(counter, 0, excel_data, content_css)
            if excel_data[3] == 5:
                pity_counter = 0

        star_5 = workbook.add_format({"color": "#bd6932", "bold": True})
        star_4 = workbook.add_format({"color": "#a256e1", "bold": True})
        star_3 = workbook.add_format({"color": "#8e8e8e"})
        first_row = 1  # 不包含表头第一行 (zero indexed)
        first_col = 0  # 第一列
        last_row = len(gachaDictList)  # 最后一行
        last_col = len(excel_header) - 1  # 最后一列，zero indexed 所以要减 1
        if gachaDictList:
            worksheet.conditional_format(first_row, first_col, last_row, last_col, {"type": "formula", "criteria": "=$D2=5", "format": star_5})
            worksheet.conditional_format(first_row, first_col, last_row, last_col, {"type": "formula", "criteria": "=$D2=4", "format": star_4})
            worksheet.conditional_format(first_row, first_col, last_row, last_col, {"type": "formula", "criteria": "=$D2=3", "format": star_3})

    worksheet = workbook.add_worksheet("原始数据")
    raw_data_header = [
        "count", "gacha_type", "id", "item_id", "item_type", "lang", "name",
        "rank_type", "time", "uid", "uigf_gacha_type",
        "schedule_id", "op_gacha_type", "region", "is_up",
    ]
    worksheet.write_row(0, 0, raw_data_header)

    uigf_data = uigf_converter.convert(uid, gacha_log)
    all_counter = 0
    if "list" in uigf_data:
        for gacha in uigf_data["list"]:
            worksheet.write_row(all_counter + 1, 0, _raw_row(gacha) + ["", "", "", ""])
            all_counter += 1
    else:
        # UIGF v4：传统祈愿在 hk4e，颂愿在 hk4e_ugc，两边的字段名并不完全相同。
        for account in uigf_data.get("hk4e", []):
            for gacha in account.get("list", []):
                worksheet.write_row(all_counter + 1, 0, _raw_row(gacha) + ["", "", "", ""])
                all_counter += 1

        # hk4e_ugc 不含 lang/count/region 等内部字段，从原始颂愿记录补回表格列。
        beyond_source = {}
        for bucket, logs in gacha_log.items():
            if bucket in standard_gacha_query_type_ids:
                continue
            for gacha in logs or []:
                beyond_source[str(gacha.get("id", ""))] = gacha
        for account in uigf_data.get("hk4e_ugc", []):
            for gacha in account.get("list", []):
                source = beyond_source.get(str(gacha.get("id", "")), {})
                op_gacha_type = gacha.get("op_gacha_type", "")
                excel_data = [
                    source.get("count", "1"),
                    op_gacha_type,
                    gacha.get("id", ""),
                    gacha.get("item_id", ""),
                    gacha.get("item_type", ""),
                    source.get("lang", account.get("lang", "zh-cn")),
                    gacha.get("item_name", ""),
                    gacha.get("rank_type", ""),
                    gacha.get("time", ""),
                    source.get("uid") or account.get("uid", ""),
                    "",
                    gacha.get("schedule_id", ""),
                    op_gacha_type,
                    source.get("region", ""),
                    source.get("is_up", ""),
                ]
                worksheet.write_row(all_counter + 1, 0, excel_data)
                all_counter += 1

    workbook.close()
    logger.debug("工作簿写入完成")


def write(uid, gachaLog):
    if "gachaLog" in gachaLog:
        logger.debug("gachaLog key 存在")
        gachaLog = gachaLog["gachaLog"]
    logger.info("开始写入XLSX")
    write_logs(uid, gachaLog)
    logger.debug("写入完成")
