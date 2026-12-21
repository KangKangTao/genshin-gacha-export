# 传统祈愿：查询参数 gacha_type 与落盘 / 展示用的卡池键一致。
standard_gacha_query_type_ids = ("100", "200", "301", "302", "500")

standard_gacha_query_type_dict = {
    "100": "新手祈愿",
    "200": "常驻祈愿",
    "301": "角色活动祈愿",
    "302": "武器活动祈愿",
    "500": "集录祈愿",
}

gacha_type_dict = {
    "100": "新手祈愿",
    "200": "常驻祈愿",
    "301": "角色活动祈愿",
    "302": "武器活动祈愿",
    "400": "角色活动祈愿-2",
    "500": "集录祈愿",
}

# 千星奇域·颂愿走独立的 getBeyondGachaLog 接口。
# 该接口实际只接受聚合频道：1000=常驻颂愿，2000=活动颂愿。
# 活动颂愿记录里的 op_gacha_type 才是具体子池：
#   20011 / 20012：奇偶·男性装扮活动颂愿
#   20021 / 20022：奇偶·女性装扮活动颂愿
# 直接拿 20011/20021 当请求参数会得到空列表，不能把它们当成查询频道。
beyond_query_type_dict = {
    "1000": "常驻颂愿",
    "2000": "活动颂愿",
}
beyond_query_type_ids = beyond_query_type_dict.keys()

beyond_gacha_type_dict = {
    "1000": "常驻颂愿",
    "2000": "活动颂愿",
    "20011": "奇偶·男性装扮活动颂愿",
    "20012": "奇偶·男性装扮活动颂愿",
    "20021": "奇偶·女性装扮活动颂愿",
    "20022": "奇偶·女性装扮活动颂愿",
}

# 活动颂愿的两种性别入口共用活动频道，按 op_gacha_type 的性别归类。
# 20012/20022 是同一性别下的另一子池，展示时归并、原始池号仍原样保留。
beyond_op_to_report_type = {
    "1000": "1000",
    "2000": "2000",
    "20011": "20011",
    "20012": "20011",
    "20021": "20021",
    "20022": "20021",
}

# 落盘、合并、HTML 与 XLSX 的展示卡池。前五项保持原顺序和原语义。
# 2000 只是查询聚合频道，真实记录会按 op_gacha_type 分到 20011/20021；
# 若以后 API 返回无法细分的 2000 记录，会作为额外卡池保留，而不是丢弃。
gacha_query_type_dict = {
    **standard_gacha_query_type_dict,
    "1000": "常驻颂愿",
    "20011": "奇偶·男性装扮活动颂愿",
    "20021": "奇偶·女性装扮活动颂愿",
}
gacha_query_type_ids = gacha_query_type_dict.keys()
gacha_query_type_names = gacha_query_type_dict.values()

gacha_type_dict.update(beyond_gacha_type_dict)


def get_gacha_type_name(gacha_type):
    """返回展示名；未知的新池号也保留下来，不用空字符串或旧池名代替。"""
    gacha_type = str(gacha_type)
    return (
        gacha_query_type_dict.get(gacha_type)
        or gacha_type_dict.get(gacha_type)
        or f"未知祈愿（{gacha_type}）"
    )


def is_beyond_gacha_type(gacha_type):
    return str(gacha_type) in beyond_gacha_type_dict


def get_beyond_channel(gacha_type):
    """把子池号映射到 getBeyondGachaLog 接受的聚合频道。"""
    gacha_type = str(gacha_type)
    if gacha_type in beyond_query_type_dict:
        return gacha_type
    if gacha_type in beyond_op_to_report_type:
        return "1000" if gacha_type == "1000" else "2000"
    return None


def get_beyond_report_type(op_gacha_type, channel="2000"):
    """把 API 返回的 op_gacha_type 归到落盘卡池；未知值原样返回以保留数据。"""
    op_gacha_type = str(op_gacha_type or channel)
    if op_gacha_type in beyond_op_to_report_type:
        return beyond_op_to_report_type[op_gacha_type]
    return op_gacha_type


def get_top_rarity(gacha_type):
    """常驻颂愿只产出 2~4 星，以 4 星作为最高星级；其他祈愿仍以 5 星为最高。"""
    return "4" if str(gacha_type) == "1000" else "5"


WEB_CACHE_PATH = "webCaches/Cache/Cache_Data/data_2"
WEB_CACHE_PATH_GLOB = "webCaches/*/Cache/Cache_Data/data_2"
