import streamlit as st
import pandas as pd
import numpy as np
import cv2, os, math, io, requests, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as OpenPyxlImage

st.set_page_config(page_title="配達エリア・トンキロ最適化シミュレーター（大阪府版）", page_icon="🚚", layout="wide")
st.title("🚚 運送2社 営業所受持エリア・トンキロ最適化シミュレーター（大阪府版）")
st.caption("大阪府の市区町村別・会社別の受持選択を行い、「現状」と「4つの改正案（案1〜案4）」の実道路ルート距離・トンキロ・配達重量を一括比較・シミュレーションします。")

# NAVITIME基準 大阪府全72市区町村役場 緯度・経度
MUNICIPAL_HALL_COORDS = {
    '大阪市都島区': (34.701269, 135.528071), '大阪市福島区': (34.692327, 135.472181),
    '大阪市此花区': (34.683038, 135.452308), '大阪市西区': (34.676221, 135.486039),
    '大阪市港区': (34.663908, 135.460661), '大阪市大正区': (34.650392, 135.472680),
    '大阪市天王寺区': (34.657907, 135.519342), '大阪市浪速区': (34.659434, 135.499611),
    '大阪市西淀川区': (34.711338, 135.456182), '大阪市東淀川区': (34.741203, 135.529402),
    '大阪市東成区': (34.669992, 135.541249), '大阪市生野区': (34.653741, 135.534394),
    '大阪市旭区': (34.721167, 135.544199), '大阪市城東区': (34.703200, 135.544783),
    '大阪市阿倍野区': (34.638959, 135.518477), '大阪市住吉区': (34.603662, 135.500613),
    '大阪市東住吉区': (34.622153, 135.526582), '大阪市西成区': (34.634862, 135.494354),
    '大阪市淀川区': (34.721016, 135.486690), '大阪市鶴見区': (34.704320, 135.574178),
    '大阪市住之江区': (34.609672, 135.482700), '大阪市平野区': (34.621133, 135.545959),
    '大阪市北区': (34.705351, 135.510005), '大阪市中央区': (34.681252, 135.509781),
    '堺市堺区': (34.573243, 135.483082), '堺市中区': (34.528332, 135.498618),
    '堺市東区': (34.538182, 135.536573), '堺市西区': (34.534989, 135.463954),
    '堺市南区': (34.486517, 135.490550), '堺市北区': (34.565340, 135.517159),
    '堺市美原区': (34.538535, 135.559815), '岸和田市': (34.460624, 135.370812),
    '豊中市': (34.781415, 135.469682), '池田市': (34.821675, 135.428533),
    '吹田市': (34.761428, 135.515644), '泉大津市': (34.504269, 135.410446),
    '高槻市': (34.848215, 135.616921), '貝塚市': (34.442610, 135.357812),
    '守口市': (34.735777, 135.561730), '枚方市': (34.814312, 135.650318),
    '茨木市': (34.816325, 135.568514), '八尾市': (34.626918, 135.600812),
    '泉佐野市': (34.408312, 135.328215), '富田林市': (34.499518, 135.597111),
    '寝屋川市': (34.766114, 135.627912), '河内長野市': (34.455812, 135.563615),
    '松原市': (34.577715, 135.551712), '大東市': (34.711815, 135.623812),
    '和泉市': (34.484215, 135.425318), '箕面市': (34.826915, 135.470612),
    '柏原市': (34.578615, 135.625812), '羽曳野市': (34.558215, 135.606412),
    '門真市': (34.739215, 135.586712), '摂津市': (34.777915, 135.561912),
    '高石市': (34.521415, 135.441412), '藤井寺市': (34.573915, 135.596712),
    '東大阪市': (34.679315, 135.600912), '泉南市': (34.365815, 135.273612),
    '四條畷市': (34.736915, 135.641912), '交野市': (34.787815, 135.680612),
    '大阪狭山市': (34.503615, 135.554212), '阪南市': (34.359215, 135.240312),
    '島本町': (34.883715, 135.662612), '豊能町': (34.918935, 135.494149),
    '能勢町': (34.973410, 135.413855), '忠岡町': (34.486715, 135.391712),
    '熊取町': (34.403615, 135.353912), '田尻町': (34.398615, 135.291412),
    '岬町': (34.316815, 135.146212), '太子町': (34.522215, 135.648912),
    '河南町': (34.488315, 135.635812), '千早赤阪村': (34.456915, 135.618912)
}

EXISTING_OFFICES_INFO = {
    ('J社', '大阪'): {'address': '大阪府茨木市宿久庄2-10-2', 'coords': (34.8583, 135.5383)},
    ('J社', '尼崎'): {'address': '兵庫県尼崎市西高洲町16-19', 'coords': (34.7083, 135.4083)},
    ('J社', '大阪南港'): {'address': '大阪府大阪市住之江区南港南1-1-125', 'coords': (34.6183, 135.4083)},
    ('J社', '東大阪'): {'address': '大阪府八尾市西高安町4-57-1', 'coords': (34.6308, 135.6383)},
    ('J社', '松原'): {'address': '大阪府松原市三宅西6-891-1', 'coords': (34.5883, 135.5383)},
    ('J社', '貝塚'): {'address': '大阪府貝塚市港17-8', 'coords': (34.4483, 135.3483)},
    ('J社', '京都'): {'address': '京都府久世郡久御山町下津屋上ノ浜28-2', 'coords': (34.8883, 135.7383)},
    ('T社', '大阪中央'): {'address': '大阪府大阪市鶴見区焼野3-2-11', 'coords': (34.7139, 135.5839)},
    ('T社', '尼崎'): {'address': '兵庫県尼崎市東海岸町21-10', 'coords': (34.6983, 135.4183)},
    ('T社', '南大阪'): {'address': '大阪府堺市堺区築港八幡町1-1', 'coords': (34.6083, 135.4383)},
    ('T社', '北大阪'): {'address': '大阪府茨木市宮島2-5-1', 'coords': (34.8039, 135.5839)},
    ('T社', '東大阪'): {'address': '大阪府東大阪市本庄中1-4-90', 'coords': (34.6883, 135.6083)},
    ('T社', '泉佐野'): {'address': '大阪府泉佐野市下瓦屋町2-2-50', 'coords': (34.4239, 135.3339)},
    ('T社', '京都'): {'address': '京都府京都市伏見区横大路一本木22', 'coords': (34.9283, 135.7483)},
}

# 1209_お試し反映 の「現状」シートから直接抽出した正確な固定距離マスタ（計144件）
FIXED_CURRENT_DISTANCES = {
    (('J社', '大阪'), '大阪市都島区'): 23.2, (('T社', '大阪中央'), '大阪市都島区'): 6.6,
    (('J社', '尼崎'), '大阪市福島区'): 8.1, (('T社', '大阪中央'), '大阪市福島区'): 11.3,
    (('J社', '大阪南港'), '大阪市此花区'): 14.0, (('T社', '尼崎'), '大阪市此花区'): 5.0,
    (('J社', '大阪南港'), '大阪市西区'): 14.0, (('T社', '南大阪'), '大阪市西区'): 13.1,
    (('J社', '大阪南港'), '大阪市港区'): 11.2, (('T社', '南大阪'), '大阪市港区'): 13.8,
    (('J社', '大阪南港'), '大阪市大正区'): 13.2, (('T社', '南大阪'), '大阪市大正区'): 10.9,
    (('J社', '東大阪'), '大阪市天王寺区'): 14.0, (('T社', '南大阪'), '大阪市天王寺区'): 13.1,
    (('J社', '大阪南港'), '大阪市浪速区'): 13.8, (('T社', '南大阪'), '大阪市浪速区'): 11.5,
    (('J社', '尼崎'), '大阪市西淀川区'): 6.0, (('T社', '尼崎'), '大阪市西淀川区'): 4.2,
    (('J社', '大阪'), '大阪市東淀川区'): 16.9, (('T社', '北大阪'), '大阪市東淀川区'): 11.2,
    (('J社', '東大阪'), '大阪市東成区'): 12.4, (('T社', '大阪中央'), '大阪市東成区'): 8.3,
    (('J社', '松原'), '大阪市生野区'): 10.2, (('T社', '東大阪'), '大阪市生野区'): 10.6,
    (('J社', '大阪'), '大阪市旭区'): 19.7, (('T社', '大阪中央'), '大阪市旭区'): 5.6,
    (('J社', '東大阪'), '大阪市城東区'): 17.4, (('T社', '大阪中央'), '大阪市城東区'): 4.6,
    (('J社', '東大阪'), '大阪市阿倍野区'): 12.9, (('T社', '南大阪'), '大阪市阿倍野区'): 11.2,
    (('J社', '松原'), '大阪市住吉区'): 5.7, (('T社', '南大阪'), '大阪市住吉区'): 7.3,
    (('J社', '松原'), '大阪市東住吉区'): 4.9, (('T社', '南大阪'), '大阪市東住吉区'): 10.4,
    (('J社', '大阪南港'), '大阪市西成区'): 11.2, (('T社', '南大阪'), '大阪市西成区'): 8.8,
    (('J社', '大阪'), '大阪市淀川区'): 23.7, (('T社', '北大阪'), '大阪市淀川区'): 15.8,
    (('J社', '東大阪'), '大阪市鶴見区'): 14.5, (('T社', '大阪中央'), '大阪市鶴見区'): 1.6,
    (('J社', '大阪南港'), '大阪市住之江区'): 7.7, (('T社', '南大阪'), '大阪市住之江区'): 5.3,
    (('J社', '松原'), '大阪市平野区'): 5.4, (('T社', '東大阪'), '大阪市平野区'): 12.6,
    (('J社', '大阪'), '大阪市北区'): 21.3, (('T社', '大阪中央'), '大阪市北区'): 8.5,
    (('J社', '大阪南港'), '大阪市中央区'): 16.6, (('T社', '南大阪'), '大阪市中央区'): 15.4,
    (('J社', '大阪南港'), '堺市堺区'): 11.3, (('T社', '南大阪'), '堺市堺区'): 7.1,
    (('J社', '松原'), '堺市中区'): 10.4, (('T社', '南大阪'), '堺市中区'): 14.4,
    (('J社', '松原'), '堺市東区'): 7.8, (('T社', '南大阪'), '堺市東区'): 15.2,
    (('J社', '大阪南港'), '堺市西区'): 16.5, (('T社', '南大阪'), '堺市西区'): 12.9,
    (('J社', '松原'), '堺市南区'): 16.9, (('T社', '南大阪'), '堺市南区'): 21.7,
    (('J社', '松原'), '堺市北区'): 4.4, (('T社', '南大阪'), '堺市北区'): 11.0,
    (('J社', '松原'), '堺市美原区'): 6.9, (('T社', '南大阪'), '堺市美原区'): 17.0,
    (('J社', '貝塚'), '岸和田市'): 3.2, (('T社', '泉佐野'), '岸和田市'): 5.5,
    (('J社', '大阪'), '豊中市'): 14.4, (('T社', '尼崎'), '豊中市'): 13.3,
    (('J社', '大阪'), '池田市'): 15.3, (('T社', '北大阪'), '池田市'): 18.2,
    (('J社', '大阪'), '吹田市'): 14.1, (('T社', '北大阪'), '吹田市'): 9.7,
    (('J社', '貝塚'), '泉大津市'): 10.7, (('T社', '泉佐野'), '泉大津市'): 14.1,
    (('J社', '大阪'), '高槻市'): 10.3, (('T社', '北大阪'), '高槻市'): 7.4,
    (('J社', '貝塚'), '貝塚市'): 1.9, (('T社', '泉佐野'), '貝塚市'): 4.2,
    (('J社', '東大阪'), '守口市'): 18.0, (('T社', '大阪中央'), '守口市'): 4.0,
    (('J社', '京都'), '枚方市'): 13.0, (('T社', '京都'), '枚方市'): 19.3,
    (('J社', '大阪'), '茨木市'): 7.4, (('T社', '北大阪'), '茨木市'): 2.5,
    (('J社', '東大阪'), '八尾市'): 4.0, (('T社', '東大阪'), '八尾市'): 8.4,
    (('J社', '貝塚'), '泉佐野市'): 7.2, (('T社', '泉佐野'), '泉佐野市'): 2.5,
    (('J社', '松原'), '富田林市'): 13.5, (('T社', '東大阪'), '富田林市'): 26.6,
    (('J社', '大阪'), '寝屋川市'): 17.2, (('T社', '北大阪'), '寝屋川市'): 6.8,
    (('J社', '松原'), '河内長野市'): 17.6, (('T社', '東大阪'), '河内長野市'): 30.2,
    (('J社', '松原'), '松原市'): 2.3, (('T社', '東大阪'), '松原市'): 17.6,
    (('J社', '東大阪'), '大東市'): 11.1, (('T社', '大阪中央'), '大東市'): 4.4,
    (('J社', '松原'), '和泉市'): 19.1, (('T社', '泉佐野'), '和泉市'): 12.1,
    (('J社', '大阪'), '箕面市'): 9.7, (('T社', '北大阪'), '箕面市'): 13.5,
    (('J社', '松原'), '柏原市'): 10.4, (('T社', '東大阪'), '柏原市'): 17.2,
    (('J社', '松原'), '羽曳野市'): 10.1, (('T社', '東大阪'), '羽曳野市'): 18.6,
    (('J社', '東大阪'), '門真市'): 17.0, (('T社', '大阪中央'), '門真市'): 3.7,
    (('J社', '大阪'), '摂津市'): 11.6, (('T社', '北大阪'), '摂津市'): 4.7,
    (('J社', '貝塚'), '高石市'): 14.1, (('T社', '南大阪'), '高石市'): 14.4,
    (('J社', '松原'), '藤井寺市'): 8.3, (('T社', '東大阪'), '藤井寺市'): 17.4,
    (('J社', '東大阪'), '東大阪市'): 9.4, (('T社', '東大阪'), '東大阪市'): 1.7,
    (('J社', '貝塚'), '泉南市'): 14.3, (('T社', '泉佐野'), '泉南市'): 9.6,
    (('J社', '大阪'), '四條畷市'): 20.8, (('T社', '大阪中央'), '四條畷市'): 7.2,
    (('J社', '大阪'), '交野市'): 22.6, (('T社', '京都'), '交野市'): 18.6,
    (('J社', '松原'), '大阪狭山市'): 11.9, (('T社', '東大阪'), '大阪狭山市'): 24.8,
    (('J社', '貝塚'), '阪南市'): 18.6, (('T社', '泉佐野'), '阪南市'): 13.8,
    (('J社', '大阪'), '島本町'): 17.3, (('T社', '北大阪'), '島本町'): 13.6,
    (('J社', '大阪'), '豊能町'): 12.5, (('T社', '北大阪'), '豊能町'): 19.6,
    (('J社', '大阪'), '能勢町'): 27.8, (('T社', '北大阪'), '能勢町'): 36.3,
    (('J社', '貝塚'), '忠岡町'): 7.5, (('T社', '泉佐野'), '忠岡町'): 11.4,
    (('J社', '貝塚'), '熊取町'): 8.3, (('T社', '泉佐野'), '熊取町'): 3.8,
    (('J社', '貝塚'), '田尻町'): 9.4, (('T社', '泉佐野'), '田尻町'): 6.9,
    (('J社', '貝塚'), '岬町'): 28.6, (('T社', '泉佐野'), '岬町'): 23.8,
    (('J社', '松原'), '太子町'): 16.6, (('T社', '東大阪'), '太子町'): 25.1,
    (('J社', '松原'), '河南町'): 19.5, (('T社', '東大阪'), '河南町'): 28.4,
    (('J社', '松原'), '千早赤阪村'): 20.3, (('T社', '東大阪'), '千早赤阪村'): 32.4,
}

J_PALETTE = [(220,38,38),(249,115,22),(236,72,153),(185,28,28),(245,158,11),(225,29,72),(153,27,27),(251,146,60)]
T_PALETTE = [(37,99,235),(6,182,212),(79,70,229),(14,165,233),(29,78,216),(20,184,166),(30,58,138),(56,189,248)]
MIX_PALETTE = [
    (22,163,74),(147,51,234),(234,179,8),(132,204,22),(192,38,211),(13,148,136),(168,85,247),(101,163,13),
    (217,70,239),(5,150,105),(250,204,21),(124,58,237),(74,222,128),(232,121,249),(163,230,53),(139,92,246)
]

CITY_SEEDS = {
    '能勢町': (542, 143), '豊能町': (635, 232), '島本町': (897, 293), '高槻市': (816, 331), '枚方市': (923, 331),
    '池田市': (553, 351), '箕面市': (618, 359), '茨木市': (702, 292), '交野市': (932, 517), '豊中市': (592, 473),
    '吹田市': (702, 497), '摂津市': (750, 517), '寝屋川市': (832, 504), '守口市': (750, 583), '門真市': (818, 584),
    '四條畷市': (923, 584), '大東市': (818, 600), '東大阪市': (867, 672), '大阪市西淀川区': (566, 619),
    '大阪市東淀川区': (670, 550), '大阪市淀川区': (603, 593), '大阪市北区': (637, 625), '大阪市都島区': (680, 594),
    '大阪市旭区': (715, 588), '大阪市城東区': (714, 638), '大阪市鶴見区': (761, 619), '大阪市福島区': (594, 647),
    '大阪市此花区': (545, 673), '大阪市西区': (617, 673), '大阪市中央区': (653, 671), '大阪市東成区': (719, 676),
    '大阪市生野区': (708, 712), '大阪市港区': (555, 713), '大阪市浪速区': (628, 702), '大阪市天王寺区': (665, 707),
    '大阪市大正区': (582, 740), '大阪市西成区': (620, 736), '大阪市阿倍野区': (660, 741), '大阪市平野区': (724, 795),
    '大阪市住之江区': (533, 748), '大阪市住吉区': (660, 799), '大阪市東住吉区': (680, 799), '八尾市': (818, 769),
    '柏原市': (881, 837), '松原市': (723, 842), '藤井寺市': (817, 853), '羽曳野市': (811, 911), '太子町': (890, 962),
    '富田林市': (811, 1011), '大阪狭山市': (724, 1011), '河南町': (866, 1011), '千早赤阪村': (881, 1104),
    '河内長野市': (743, 1147), '堺市堺区': (607, 848), '堺市北区': (665, 850), '堺市西区': (565, 930),
    '堺市中区': (640, 930), '堺市東区': (682, 911), '堺市美原区': (754, 932), '堺市南区': (641, 1011),
    '高石市': (535, 930), '泉大津市': (504, 1000), '忠岡町': (504, 1011), '和泉市': (565, 1096),
    '岸和田市': (504, 1179), '貝塚市': (494, 1220), '熊取町': (426, 1179), '泉佐野市': (370, 1179),
    '田尻町': (308, 1187), '泉南市': (318, 1251), '阪南市': (239, 1280), '岬町': (118, 1336)
}
EXTRA_SEEDS = {'大阪市此花区': [(477, 710), (503, 713)], '泉佐野市': [(236, 1101)]}

def geocode_address(addr):
    if not addr: return (34.693727, 135.502145)
    try:
        r = requests.get("https://msearch.gsi.go.jp/address-search/AddressSearch", params={"q": addr}, timeout=5).json()
        if isinstance(r, list) and r and "geometry" in r[0]:
            lng, lat = r[0]["geometry"]["coordinates"]
            return (round(float(lat), 6), round(float(lng), 6))
    except Exception:
        pass
    for kw, coords in sorted(MUNICIPAL_HALL_COORDS.items(), key=lambda x: len(x[0]), reverse=True):
        if kw.replace('大阪市', '').replace('堺市', '') in addr:
            return coords
    return (34.693727, 135.502145)

def calc_hubeny_km(lat1, lon1, lat2, lon2):
    rad = math.pi / 180.0
    dy, dx, p = (lat1 - lat2) * rad, (lon1 - lon2) * rad, ((lat1 + lat2) / 2.0) * rad
    w = math.sqrt(1.0 - 0.0066943799901413165 * math.sin(p) ** 2)
    m, n = (6378137.0 * (1.0 - 0.0066943799901413165)) / (w ** 3), 6378137.0 / w
    return math.sqrt((dy * m) ** 2 + (dx * n * math.cos(p)) ** 2) / 1000.0

@st.cache_data(show_spinner=False)
def get_osrm_road_distances(origin_lat, origin_lng):
    cities = list(MUNICIPAL_HALL_COORDS.keys())
    dests = [MUNICIPAL_HALL_COORDS[c] for c in cities]
    coords_str = ";".join([f"{origin_lng},{origin_lat}"] + [f"{lng},{lat}" for lat, lng in dests])
    try:
        res = requests.get(f"https://router.project-osrm.org/table/v1/driving/{coords_str}?sources=0&annotations=distance", timeout=10).json()
        if res.get("code") == "Ok" and res.get("distances"):
            dists = res["distances"][0][1:]
            return {
                c: round(float(dists[i]) / 1000.0, 1) if (i < len(dists) and dists[i] is not None)
                else round(calc_hubeny_km(origin_lat, origin_lng, *dests[i]) * 1.28, 1)
                for i, c in enumerate(cities)
            }
    except Exception:
        pass
    return {c: round(calc_hubeny_km(origin_lat, origin_lng, *coords) * 1.28, 1) for c, coords in MUNICIPAL_HALL_COORDS.items()}

def norm_off(s): return str(s).strip().replace('（委託）', '(委託)')
def is_sub(s): return '委託' in str(s)
def is_plan_office(s): return any(f'{c}案{p}' in str(s) for c in ('J社', 'T社') for p in (1, 2, 3, 4))
def parse_patterns(val):
    s = str(val).strip()
    res = [p for p in [1, 2, 3, 4] if str(p) in s or f"案{p}" in s or f"案{chr(ord('１')+p-1)}" in s]
    return res if res else ([1, 2, 3, 4] if any(k in s.upper() for k in ['全', '一括', 'ALL']) else [1, 2, 3, 4])

# サイドバー：基本データ読込
st.sidebar.header("📁 基本データ読み込み")
uploaded_file = st.sidebar.file_uploader("「営業所受持地域.xlsx」をドラッグ＆ドロップ", type=["xlsx"])
if not uploaded_file:
    st.info("👈 左側のサイドバーから「営業所受持地域.xlsx」をアップロードしてシミュレーションを開始してください。")
    st.stop()

@st.cache_data
def load_base_excel(file):
    xls = pd.ExcelFile(file)
    return pd.read_excel(xls, sheet_name='J'), pd.read_excel(xls, sheet_name='T')

try:
    df_j, df_t = load_base_excel(uploaded_file)
except Exception:
    st.error("データの読み込みに失敗しました。J, T シートが含まれるExcelファイルであることを確認してください。")
    st.stop()

def check_row_sub(df_in, idx):
    return any(str(df_in.loc[idx, c]).strip() in ['◯', '○', '〇', '有', '1', 'True', 'TRUE', 'Yes', 'YES'] for c in df_in.columns if '委託' in str(c))

J_SUB_MAP, T_SUB_MAP = {}, {}
for i in range(len(df_j)):
    cname = str(df_j.loc[i, '市区町村名\n（漢字）']).strip()
    jo, to = norm_off(df_j.loc[i, 'J社営業所名']), norm_off(df_t.loc[i, 'T社営業所名'])
    jf, tf = is_sub(jo) or check_row_sub(df_j, i), is_sub(to) or check_row_sub(df_t, i)
    if jf and jo not in ['-', 'nan', 'None', ''] and '(委託)' not in jo: jo += '(委託)'
    if tf and to not in ['-', 'nan', 'None', ''] and '(委託)' not in to: to += '(委託)'
    J_SUB_MAP[cname], T_SUB_MAP[cname] = (jf, jo), (tf, to)

# テンプレート出力・変更案Excel読込
st.sidebar.markdown("---")
st.sidebar.header("📄 入力用Excelの準備・読込")
def make_template():
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as w:
        pd.DataFrame([
            {'対象パターン': f'案{p}', '所在地住所（備考）': addr, '緯度': lat, '経度': lng}
            for p, addr, (lat, lng) in [
                (1, '大阪府茨木市駅前1-1-1', MUNICIPAL_HALL_COORDS['茨木市']),
                (2, '大阪府堺市堺区南瓦町3-1', MUNICIPAL_HALL_COORDS['堺市堺区']),
                (3, '大阪府東大阪市荒本北1-1-1', MUNICIPAL_HALL_COORDS['東大阪市']),
                (4, '大阪府岸和田市岸城町7-1', MUNICIPAL_HALL_COORDS['岸和田市']),
            ]
        ]).to_excel(w, sheet_name='新規営業所一覧', index=False)
        base_rows = [{
            '市町村コード': df_j.loc[i, '市区町村コード'],
            '市町村名': str(df_j.loc[i, '市区町村名\n（漢字）']).strip(),
            '市町村一括担当': 'なし', '市町村一括担当営業所': '-',
            'J社個別': J_SUB_MAP[str(df_j.loc[i, '市区町村名\n（漢字）']).strip()][1],
            'T社個別': T_SUB_MAP[str(df_j.loc[i, '市区町村名\n（漢字）']).strip()][1]
        } for i in range(len(df_j))]
        for p in [1, 2, 3, 4]:
            pd.DataFrame(base_rows).to_excel(w, sheet_name=f'案{p}', index=False)
    return buf.getvalue()

st.sidebar.download_button("📄 変更案設定テンプレートをダウンロード", make_template(), "変更案設定_テンプレート.xlsx", use_container_width=True)

for p in [1, 2, 3, 4]:
    st.session_state.setdefault(f"custom_offices_p{p}", [])

def build_p_info(p):
    info = {**EXISTING_OFFICES_INFO}
    for c in st.session_state[f"custom_offices_p{p}"]:
        info[(c['company'], c['name'])] = c
        if c['name'] == f"{c['company']}案{p}":
            info[(c['company'], f"{c['company']}案")] = c
    return info

def compute_row_metrics(city, b_comp, b_off, j_ind, t_ind, wt_j, wt_t, off_info):
    if b_comp in ['なし', '-', 'nan', 'None', '']: b_off = '-'

    def get_dist(pref, off):
        if not off or off == '-': return 0.0
        clean = norm_off(off).replace('(委託)', '').strip()
        # 1) 1209固定距離マスタにあれば優先使用
        if ((pref, clean), city) in FIXED_CURRENT_DISTANCES:
            return FIXED_CURRENT_DISTANCES[((pref, clean), city)]
        other = 'T社' if pref == 'J社' else 'J社'
        if ((other, clean), city) in FIXED_CURRENT_DISTANCES:
            return FIXED_CURRENT_DISTANCES[((other, clean), city)]
        # 2) 固定マスタにない組み合わせ（新規営業所や移管先など）は OSRM で取得
        info = off_info.get((pref, off)) or off_info.get((pref, clean)) or off_info.get((other, off)) or off_info.get((other, clean))
        if not info: return 0.0
        return get_osrm_road_distances(*info['coords']).get(city, 0.0)

    if b_off != '-':
        d = get_dist(b_comp if b_comp in ['J社', 'T社'] else 'J社', b_off)
        dj = dt = d
    else:
        dj = get_dist('J社', j_ind)
        dt = get_dist('T社', t_ind)
    return dj, round(dj * wt_j / 1000.0, 2), dt, round(dt * wt_t / 1000.0, 2)

def build_initial_df():
    rows = []
    for i in range(len(df_j)):
        city = str(df_j.loc[i, '市区町村名\n（漢字）']).strip()
        wj, wt = df_j.loc[i, '配達重量\n(日当たり)'], df_t.loc[i, '配達重量\n(日当たり)']
        jo, to = J_SUB_MAP[city][1], T_SUB_MAP[city][1]
        dj, tkj, dt, tkt = compute_row_metrics(city, 'なし', '-', jo, to, wj, wt, EXISTING_OFFICES_INFO)
        rows.append({
            '市町村コード': df_j.loc[i, '市区町村コード'], '市町村名': city,
            '市町村一括担当': 'なし', '市町村一括担当営業所': '-', 'J社個別': jo, 'T社個別': to,
            'J社 距離(km)': dj, 'J社 配達重量(kg)': wj, 'J社 トンキロ(t・km)': tkj,
            'T社 距離(km)': dt, 'T社 配達重量(kg)': wt, 'T社 トンキロ(t・km)': tkt
        })
    return pd.DataFrame(rows)

base_0_df = build_initial_df()
for p in [1, 2, 3, 4]:
    st.session_state.setdefault(f"table_data_p{p}", base_0_df.copy(deep=True))

imp_file = st.sidebar.file_uploader("変更案設定Excelを選択 (案1〜4)", type=["xlsx"])
if imp_file:
    try:
        xls_imp = pd.ExcelFile(imp_file)
        if '新規営業所一覧' in xls_imp.sheet_names:
            df_c = pd.read_excel(xls_imp, sheet_name='新規営業所一覧')
            for _, r in df_c.iterrows():
                p_nums = parse_patterns(r.iloc[0] if len(r) > 0 else '')
                addr = str(r.iloc[1]).strip() if len(r) > 1 and pd.notna(r.iloc[1]) else ''
                lat_r = r.get('緯度') if '緯度' in df_c.columns else (r.iloc[2] if len(r) > 2 else None)
                lng_r = r.get('経度') if '経度' in df_c.columns else (r.iloc[3] if len(r) > 3 else None)
                coords = None
                try:
                    if pd.notna(lat_r) and pd.notna(lng_r) and str(lat_r).strip() and str(lng_r).strip():
                        coords = (round(float(lat_r), 6), round(float(lng_r), 6))
                except Exception:
                    pass
                if not coords and addr and addr != 'nan':
                    coords = geocode_address(addr)
                if coords:
                    disp = addr if (addr and addr != 'nan') else f"緯度:{coords[0]}, 経度:{coords[1]}"
                    for pn in p_nums:
                        jn, tn = f"J社案{pn}", f"T社案{pn}"
                        st.session_state[f"custom_offices_p{pn}"] = [x for x in st.session_state[f"custom_offices_p{pn}"] if x['name'] not in [jn, tn]]
                        st.session_state[f"custom_offices_p{pn}"].extend([
                            {'company': 'J社', 'name': jn, 'address': disp, 'coords': coords},
                            {'company': 'T社', 'name': tn, 'address': disp, 'coords': coords}
                        ])
        for p in [1, 2, 3, 4]:
            if f'案{p}' in xls_imp.sheet_names:
                df_p = pd.read_excel(xls_imp, sheet_name=f'案{p}')
                cur_df = st.session_state[f"table_data_p{p}"]
                p_info = build_p_info(p)
                for _, r in df_p.iterrows():
                    cname = str(r.get('市町村名', '')).strip()
                    m = cur_df[cur_df['市町村名'] == cname].index
                    if len(m):
                        idx = m[0]
                        bc = str(r.get('市町村一括担当', 'なし')).strip()
                        bo = norm_off(r.get('市町村一括担当営業所', '-'))
                        ji, ti = norm_off(r.get('J社個別', '-')), norm_off(r.get('T社個別', '-'))
                        if bc in ['nan', 'None', '', 'なし', '-']: bc, bo = 'なし', '-'
                        if bo in ['nan', 'None', '']: bo = '-'
                        if ji in ['nan', 'None', '']: ji = '-'
                        if ti in ['nan', 'None', '']: ti = '-'
                        if J_SUB_MAP.get(cname, (False, ''))[0] and ji == J_SUB_MAP[cname][1].replace('(委託)', ''): ji = J_SUB_MAP[cname][1]
                        if T_SUB_MAP.get(cname, (False, ''))[0] and ti == T_SUB_MAP[cname][1].replace('(委託)', ''): ti = T_SUB_MAP[cname][1]
                        dj, tkj, dt, tkt = compute_row_metrics(cname, bc, bo, ji, ti, cur_df.loc[idx, 'J社 配達重量(kg)'], cur_df.loc[idx, 'T社 配達重量(kg)'], p_info)
                        cur_df.loc[idx, ['市町村一括担当', '市町村一括担当営業所', 'J社個別', 'T社個別', 'J社 距離(km)', 'J社 トンキロ(t・km)', 'T社 距離(km)', 'T社 トンキロ(t・km)']] = [bc, bo, ji, ti, dj, tkj, dt, tkt]
                st.session_state[f"table_data_p{p}"] = cur_df
        st.sidebar.success("変更案設定Excelを取り込みました！")
    except Exception as e:
        st.sidebar.error(f"Excel取り込みエラー: {e}")

# カラーマップ＆白地図描画
def get_cmaps(customs, p_idx):
    jb = [J_SUB_MAP[c][1] for c in J_SUB_MAP]
    tb = [T_SUB_MAP[c][1] for c in T_SUB_MAP]
    jc = [norm_off(o['name']) for o in customs if o['company'] == 'J社'] + [f"J社案{p_idx}", "J社案"]
    tc = [norm_off(o['name']) for o in customs if o['company'] == 'T社'] + [f"T社案{p_idx}", "T社案"]
    jo = sorted(list(set(jb + jc + [f"{n}(委託)" for n in jc if '(委託)' not in n])))
    to = sorted(list(set(tb + tc + [f"{n}(委託)" for n in tc if '(委託)' not in n])))
    return {o: J_PALETTE[i % len(J_PALETTE)] for i, o in enumerate(jo)}, {o: T_PALETTE[i % len(T_PALETTE)] for i, o in enumerate(to)}, jo, to

def render_map(df_src, j_cmap, t_cmap, bulk_only=False):
    img_path = next((p for p in ["画像4_2.png", "画像4_2.jpg", "画像4.png", "画像3.jpg"] if os.path.exists(p)), None)
    leg = {'J': {}, 'T': {}, 'MIX': {}, 'GRAY': False}
    if not img_path: return None, leg
    src = cv2.resize(cv2.imread(img_path), (1024, 1400), interpolation=cv2.INTER_AREA)
    h, w, _ = src.shape
    line_bin = cv2.dilate((cv2.cvtColor(src, cv2.COLOR_BGR2GRAY) > 40).astype(np.uint8) * 255, np.ones((3, 3), np.uint8), iterations=1)
    canvas = np.full((h, w, 3), 255, dtype=np.uint8)
    canvas[line_bin == 255] = (0, 0, 0)
    mask = np.zeros((h + 2, w + 2), np.uint8)
    cv2.floodFill(canvas.copy(), mask, (0, 0), (255, 255, 255), (15, 15, 15), (15, 15, 15), cv2.FLOODFILL_FIXED_RANGE)

    row_map = {str(r['市町村名']).strip(): r for _, r in df_src.iterrows()}
    mix_colors = {}

    def lookup_c(off, pref=None):
        cl = off.replace('(委託)', '').strip()
        if pref == 'J社' and (off in j_cmap or cl in j_cmap): return 'J', off if off in j_cmap else cl, j_cmap.get(off, j_cmap.get(cl))
        if pref == 'T社' and (off in t_cmap or cl in t_cmap): return 'T', off if off in t_cmap else cl, t_cmap.get(off, t_cmap.get(cl))
        if off in j_cmap or cl in j_cmap: return 'J', off if off in j_cmap else cl, j_cmap.get(off, j_cmap.get(cl))
        if off in t_cmap or cl in t_cmap: return 'T', off if off in t_cmap else cl, t_cmap.get(off, t_cmap.get(cl))
        return None

    for cname, (sx, sy) in CITY_SEEDS.items():
        r = row_map.get(cname)
        fill, usage = ((255, 255, 255), None) if bulk_only else ((200, 200, 200), ('GRAY', '', (200, 200, 200)))
        if r is not None:
            bc, bo = str(r.get('市町村一括担当', 'なし')).strip(), norm_off(r.get('市町村一括担当営業所', '-'))
            ji, ti = norm_off(r.get('J社個別', '-')), norm_off(r.get('T社個別', '-'))
            if bulk_only:
                if bo not in ['-', 'nan', 'None', '']:
                    res = lookup_c(bo, bc if bc in ['J社', 'T社'] else None)
                    if res: fill, usage = res[2], res
            else:
                if bo not in ['-', 'nan', 'None', '']:
                    res = lookup_c(bo, bc if bc in ['J社', 'T社'] else None)
                    if res: fill, usage = res[2], res
                elif ji != '-' and ti != '-':
                    lbl = f"J社:{ji} × T社:{ti}"
                    mix_colors.setdefault(lbl, MIX_PALETTE[len(mix_colors) % len(MIX_PALETTE)])
                    fill, usage = mix_colors[lbl], ('MIX', lbl, mix_colors[lbl])
                elif ji != '-':
                    res = lookup_c(ji, 'J社')
                    fill, usage = (res[2], res) if res else ((220, 38, 38), ('J', ji, (220, 38, 38)))
                elif ti != '-':
                    res = lookup_c(ti, 'T社')
                    fill, usage = (res[2], res) if res else ((37, 99, 235), ('T', ti, (37, 99, 235)))
        if usage:
            if usage[0] == 'GRAY': leg['GRAY'] = True
            else: leg[usage[0]][usage[1]] = usage[2]

        for cx, cy in [(sx, sy)] + EXTRA_SEEDS.get(cname, []):
            if 0 <= cx < w and 0 <= cy < h:
                if line_bin[cy, cx] == 255:
                    for rad in range(1, 15):
                        pts = [(cx+dx, cy+dy) for dy in range(-rad, rad+1) for dx in range(-rad, rad+1) if 0 <= cx+dx < w and 0 <= cy+dy < h and line_bin[cy+dy, cx+dx] == 0]
                        if pts: cx, cy = pts[0]; break
                if line_bin[cy, cx] == 0:
                    cv2.floodFill(canvas, mask.copy(), (cx, cy), fill, (15, 15, 15), (15, 15, 15), cv2.FLOODFILL_FIXED_RANGE)

    canvas[line_bin == 255] = (0, 0, 0)
    nb = np.where(cv2.cvtColor(canvas, cv2.COLOR_RGB2GRAY) < 250)
    if len(nb[0]):
        canvas = canvas[max(0, np.min(nb[0])-12):min(h, np.max(nb[0])+12), max(0, np.min(nb[1])-12):min(w, np.max(nb[1])+12)]
    return canvas, leg

# 集計ヘルパー関数
def calc_company_stats(df_in, label, ref_j=None, ref_t=None):
    j_tk = t_tk = j_wt = t_wt = 0.0
    j_c = t_c = 0
    for _, r in df_in.iterrows():
        cn, bc = str(r['市町村名']).strip(), str(r['市町村一括担当']).strip()
        bo, ji, ti = norm_off(r['市町村一括担当営業所']), norm_off(r['J社個別']), norm_off(r['T社個別'])
        tkj, tkt = float(r['J社 トンキロ(t・km)']), float(r['T社 トンキロ(t・km)'])
        wj, wt = float(r['J社 配達重量(kg)']) / 1000.0, float(r['T社 配達重量(kg)']) / 1000.0
        if bc == 'J社':
            j_wt += wj + wt; j_c += 1
            if not is_sub(bo): j_tk += tkj + tkt
        elif bc == 'T社':
            t_wt += wj + wt; t_c += 1
            if not is_sub(bo): t_tk += tkj + tkt
        else:
            if ji != '-':
                j_wt += wj; j_c += 1
                if not (is_sub(ji) or (J_SUB_MAP[cn][0] and ji == J_SUB_MAP[cn][1].replace('(委託)', ''))): j_tk += tkj
            if ti != '-':
                t_wt += wt; t_c += 1
                if not (is_sub(ti) or (T_SUB_MAP[cn][0] and ti == T_SUB_MAP[cn][1].replace('(委託)', ''))): t_tk += tkt
    jd, td = (ref_j - j_tk if ref_j is not None else 0.0), (ref_t - t_tk if ref_t is not None else 0.0)
    return [
        {'パターン': label, '会社': 'J社', '担当自治体数': j_c, '配達重量_t': round(j_wt, 2), 'トンキロ': round(j_tk, 2), 'トンキロ削減量': round(jd, 2), '削減率(%)': round(jd/ref_j*100, 1) if ref_j else 0.0},
        {'パターン': label, '会社': 'T社', '担当自治体数': t_c, '配達重量_t': round(t_wt, 2), 'トンキロ': round(t_tk, 2), 'トンキロ削減量': round(td, 2), '削減率(%)': round(td/ref_t*100, 1) if ref_t else 0.0}
    ]

cur_stats = calc_company_stats(base_0_df, '現状（基本）')
CUR_J_TK, CUR_T_TK = cur_stats[0]['トンキロ'], cur_stats[1]['トンキロ']
CUR_TOT_TK = CUR_J_TK + CUR_T_TK

def get_office_maps(df_in):
    wm, tkm = {}, {}
    for _, r in df_in.iterrows():
        cn, bc = str(r['市町村名']).strip(), str(r['市町村一括担当']).strip()
        bo, ji, ti = norm_off(r['市町村一括担当営業所']), norm_off(r['J社個別']), norm_off(r['T社個別'])
        if J_SUB_MAP[cn][0] and ji == J_SUB_MAP[cn][1].replace('(委託)', ''): ji = J_SUB_MAP[cn][1]
        if T_SUB_MAP[cn][0] and ti == T_SUB_MAP[cn][1].replace('(委託)', ''): ti = T_SUB_MAP[cn][1]
        wj, wt = float(r['J社 配達重量(kg)'])/1000.0, float(r['T社 配達重量(kg)'])/1000.0
        tkj, tkt = float(r['J社 トンキロ(t・km)']), float(r['T社 トンキロ(t・km)'])
        if bc in ['J社', 'T社']:
            wm[(bc, bo)] = wm.get((bc, bo), 0.0) + wj + wt
            tkm[(bc, bo)] = tkm.get((bc, bo), 0.0) + tkj + tkt
        else:
            if ji != '-': wm[('J社', ji)] = wm.get(('J社', ji), 0.0) + wj; tkm[('J社', ji)] = tkm.get(('J社', ji), 0.0) + tkj
            if ti != '-': wm[('T社', ti)] = wm.get(('T社', ti), 0.0) + wt; tkm[('T社', ti)] = tkm.get(('T社', ti), 0.0) + tkt
    return wm, tkm

# タブ構成（全体サマリー・営業所別比較・案1〜案4）
tabs = st.tabs(["📊 全体サマリー＆現状比較", "🏢 営業所別 集計比較", "📝 案1：受持選択", "📝 案2：受持選択", "📝 案3：受持選択", "📝 案4：受持選択"])
display_cols = ['市町村コード', '市町村名', '市町村一括担当', '市町村一括担当営業所', 'J社個別', 'T社個別', 'J社 距離(km)', 'J社 配達重量(kg)', 'J社 トンキロ(t・km)', 'T社 距離(km)', 'T社 配達重量(kg)', 'T社 トンキロ(t・km)']
pat_maps, pat_bulk_maps, pat_legends = {}, {}, {}

# タブ3〜6: 案1〜案4
for p in [1, 2, 3, 4]:
    with tabs[p + 1]:
        st.subheader(f"📝 案{p}：市町村別・受持選択テーブル（実道路ルート距離算出）")
        jc_map, tc_map, j_offs, t_offs = get_cmaps(st.session_state[f"custom_offices_p{p}"], p)
        p_info = build_p_info(p)

        c1, c2, c3, c4 = st.columns([1.2, 1.2, 2.2, 1.4])
        lat_in = c1.number_input("緯度", value=34.816325, format="%.6f", step=0.0001, key=f"lat_p{p}")
        lng_in = c2.number_input("経度", value=135.568514, format="%.6f", step=0.0001, key=f"lng_p{p}")
        memo_in = c3.text_input("所在地・拠点メモ（任意）", key=f"memo_p{p}", placeholder="例: 大阪府茨木市駅前1-1-1")
        c4.write(""); c4.write("")
        if c4.button(f"J社案{p} / T社案{p} を追加", key=f"add_p{p}"):
            coords = (round(float(lat_in), 6), round(float(lng_in), 6))
            disp = memo_in.strip() or f"緯度:{coords[0]}, 経度:{coords[1]}"
            jn, tn = f"J社案{p}", f"T社案{p}"
            st.session_state[f"custom_offices_p{p}"] = [x for x in st.session_state[f"custom_offices_p{p}"] if x['name'] not in [jn, tn]] + [
                {'company': 'J社', 'name': jn, 'address': disp, 'coords': coords},
                {'company': 'T社', 'name': tn, 'address': disp, 'coords': coords}
            ]
            st.success(f"案{p} に新規営業所（{coords[0]}, {coords[1]}）を登録しました！")
            st.rerun()

        cur_df = st.session_state[f"table_data_p{p}"]
        recalc = st.button(f"🔄 案{p} の配達支店変更を反映（実道路ルート再計算）", type="primary", key=f"recalc_p{p}", use_container_width=True)
        ed_df = st.data_editor(
            cur_df[display_cols],
            column_config={
                "市町村一括担当": st.column_config.SelectboxColumn("市町村一括担当", options=["なし", "J社", "T社"], required=True),
                "市町村一括担当営業所": st.column_config.SelectboxColumn("市町村一括担当営業所", options=sorted(list(set(j_offs + t_offs))) + ["-"], required=True),
                "J社個別": st.column_config.SelectboxColumn("J社個別", options=j_offs + ["-"], required=True),
                "T社個別": st.column_config.SelectboxColumn("T社個別", options=t_offs + ["-"], required=True),
                "J社 距離(km)": st.column_config.NumberColumn(format="%.1f"), "J社 トンキロ(t・km)": st.column_config.NumberColumn(format="%.2f"),
                "T社 距離(km)": st.column_config.NumberColumn(format="%.1f"), "T社 トンキロ(t・km)": st.column_config.NumberColumn(format="%.2f"),
            },
            disabled=['市町村コード', '市町村名', 'J社 距離(km)', 'J社 配達重量(kg)', 'J社 トンキロ(t・km)', 'T社 距離(km)', 'T社 配達重量(kg)', 'T社 トンキロ(t・km)'],
            use_container_width=True, hide_index=True, key=f"ed_p{p}"
        )

        for idx, r in ed_df.iterrows():
            cn = cur_df.loc[idx, '市町村名']
            bc, bo, ji, ti = r['市町村一括担当'], norm_off(r['市町村一括担当営業所']), norm_off(r['J社個別']), norm_off(r['T社個別'])
            dj, tkj, dt, tkt = compute_row_metrics(cn, bc, bo, ji, ti, cur_df.loc[idx, 'J社 配達重量(kg)'], cur_df.loc[idx, 'T社 配達重量(kg)'], p_info)
            cur_df.loc[idx, ['市町村一括担当', '市町村一括担当営業所', 'J社個別', 'T社個別', 'J社 距離(km)', 'J社 トンキロ(t・km)', 'T社 距離(km)', 'T社 トンキロ(t・km)']] = [bc, bo, ji, ti, dj, tkj, dt, tkt]
        st.session_state[f"table_data_p{p}"] = cur_df
        if recalc:
            st.rerun()

        pat_maps[p], pat_legends[p] = render_map(cur_df, jc_map, tc_map, False)
        pat_bulk_maps[p], bulk_leg = render_map(cur_df, jc_map, tc_map, True)

        st.markdown("---")
        st.subheader(f"🗺️ 案{p} 白地図エリアマップ（全体受持 / 一括担当限定）")
        lc1, lc2, lc3 = st.columns(3)
        for col, title, items in [(lc1, "**🔴 J社 営業所**", pat_legends[p]['J'].items()), (lc2, "**🔵 T社 営業所**", pat_legends[p]['T'].items()), (lc3, "**🎨 併用組み合わせ**", pat_legends[p]['MIX'].items())]:
            col.write(title)
            for k, rgb in sorted(items):
                col.markdown(f'<span style="color:#{rgb[0]:02x}{rgb[1]:02x}{rgb[2]:02x}; font-size:32px; vertical-align:middle;">■</span> <b>{k}</b>', unsafe_allow_html=True)
        mc1, mc2 = st.columns(2)
        if pat_maps[p] is not None: mc1.image(pat_maps[p], caption="全体受持マップ", use_container_width=True)
        if pat_bulk_maps[p] is not None: mc2.image(pat_bulk_maps[p], caption="一括担当限定マップ", use_container_width=True)

# 営業所別比較テーブル構築
base_j_offs = sorted(list(set(J_SUB_MAP[c][1] for c in J_SUB_MAP)))
base_t_offs = sorted(list(set(T_SUB_MAP[c][1] for c in T_SUB_MAP)))
metrics_all = [get_office_maps(base_0_df)] + [get_office_maps(st.session_state[f"table_data_p{p}"]) for p in [1, 2, 3, 4]]

def build_office_df(comp, base_offs, is_weight=True):
    idx_m = 0 if is_weight else 1
    suf = "_配達重量_t" if is_weight else "_トンキロ"
    labels = ['現状', '案1', '案2', '案3', '案4']
    rows = [{'営業所名': off, **{f'{l}{suf}': round(m[idx_m].get((comp, off), 0.0), 2) for l, m in zip(labels, metrics_all)}} for off in base_offs]
    # J社案・T社案（数字なし表記、および案1〜4の表記すべて）を「J社案」「T社案」（および委託分）にまとめて集計
    for sub_s in ["", "(委託)"]:
        row_plan = {'営業所名': f"{comp}案{sub_s}", f'現状{suf}': 0.0}
        for p in [1, 2, 3, 4]:
            m_dict = metrics_all[p][idx_m]
            val = m_dict.get((comp, f"{comp}案{sub_s}"), 0.0) + sum(
                m_dict.get((comp, f"{comp}案{k}{sub_s}"), 0.0) for k in [1, 2, 3, 4]
            )
            row_plan[f'案{p}{suf}'] = round(val, 2)
        rows.append(row_plan)
    df_s = pd.DataFrame(rows)
    df_t_calc = df_s if is_weight else df_s[~df_s['営業所名'].apply(is_sub)]
    tot = {'営業所名': '合計', **{c: round(df_t_calc[c].sum(), 2) for c in df_s.columns if c != '営業所名'}}
    return pd.concat([df_s, pd.DataFrame([tot])], ignore_index=True)

# タブ1: 全体サマリー ＆ Excel一括出力
with tabs[0]:
    st.subheader("📈 会社毎の「現状」vs「4つの変更案（案1〜案4）」一括比較サマリー")
    st.caption("※ 実道路ルート距離に基づき算出しています（現状距離は1209固定マスタを適用）。トンキロの合計は外部委託（委託）分を除外した自社営業所のみの合計値です。")

    sum_rows = list(cur_stats)
    for p in [1, 2, 3, 4]:
        sum_rows.extend(calc_company_stats(st.session_state[f"table_data_p{p}"], f'案{p}', CUR_J_TK, CUR_T_TK))
    sum_df = pd.DataFrame(sum_rows)

    comb_rows = [{'パターン': '現状（基本）', 'J社_トンキロ': round(CUR_J_TK, 2), 'T社_トンキロ': round(CUR_T_TK, 2), '合計_トンキロ': round(CUR_TOT_TK, 2), '合計_削減量': 0.0, '合計_削減率(%)': 0.0}]
    for p in [1, 2, 3, 4]:
        lbl = f'案{p}'
        jt = sum_df[(sum_df['パターン'] == lbl) & (sum_df['会社'] == 'J社')].iloc[0]['トンキロ']
        tt = sum_df[(sum_df['パターン'] == lbl) & (sum_df['会社'] == 'T社')].iloc[0]['トンキロ']
        diff = CUR_TOT_TK - (jt + tt)
        comb_rows.append({'パターン': lbl, 'J社_トンキロ': jt, 'T社_トンキロ': tt, '合計_トンキロ': round(jt + tt, 2), '合計_削減量': round(diff, 2), '合計_削減率(%)': round(diff / CUR_TOT_TK * 100, 1) if CUR_TOT_TK else 0.0})

    # Excel出力生成
    xls_buf = io.BytesIO()
    with pd.ExcelWriter(xls_buf, engine='openpyxl') as writer:
        cust_rows = [
            {'対象パターン': f'案{p}', '担当会社': c['company'], '新規営業所名': c['name'], '緯度': c['coords'][0], '経度': c['coords'][1], '所在地住所': c['address']}
            for p in [1, 2, 3, 4] for c in st.session_state[f"custom_offices_p{p}"]
        ]
        pd.DataFrame(cust_rows).to_excel(writer, sheet_name='新規営業所一覧', index=False)
        base_0_df[display_cols].to_excel(writer, sheet_name='現状', index=False)
        for p in [1, 2, 3, 4]:
            st.session_state[f"table_data_p{p}"][display_cols].to_excel(writer, sheet_name=f'案{p}', index=False)

        wb = writer.book
        f_hdr = Font(name='BIZ UDPゴシック', size=11, color='FFFFFF')
        fill_hdr = PatternFill(start_color='C00000', end_color='C00000', fill_type='solid')
        f_dat = Font(name='BIZ UDPゴシック', size=11)
        f_bold = Font(name='BIZ UDPゴシック', size=11, bold=True)
        f_red = Font(name='BIZ UDPゴシック', size=11, bold=True, color='FF0000')
        fill_yel = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
        fill_tot = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
        fill_dif = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
        b_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

        base_assign = {str(r['市町村名']).strip(): (str(r['市町村一括担当']).strip(), norm_off(r['市町村一括担当営業所']), norm_off(r['J社個別']), norm_off(r['T社個別'])) for _, r in base_0_df.iterrows()}

        for sname in ['新規営業所一覧', '現状', '案1', '案2', '案3', '案4']:
            ws = wb[sname]
            ws.views.sheetView[0].showGridLines = True
            for c in ws[1]: c.font, c.fill, c.alignment, c.border = f_hdr, fill_hdr, Alignment(horizontal='center', vertical='center'), b_thin
            for row in ws.iter_rows(min_row=2):
                for c in row: c.font, c.border = f_dat, b_thin

        # ① M列: 合計トンキロ(=I+L) / ② N列: 現状との差異(=M-'現状'!M) / ③ 変更セル黄色+赤文字
        for sname in ['現状', '案1', '案2', '案3', '案4']:
            ws = wb[sname]
            mr = ws.max_row
            cm1 = ws.cell(1, 13, "合計トンキロ(t・km)")
            cm1.font, cm1.fill, cm1.alignment, cm1.border = f_hdr, fill_hdr, Alignment(horizontal='center', vertical='center'), b_thin
            ws.column_dimensions['M'].width = 21.0
            for r in range(2, mr + 1):
                cm = ws.cell(r, 13, f"=I{r}+L{r}")
                cm.font, cm.border, cm.number_format = f_dat, b_thin, '#,##0.00'
            if sname != '現状':
                cn1 = ws.cell(1, 14, "現状との差異(t・km)")
                cn1.font, cn1.fill, cn1.alignment, cn1.border = f_hdr, fill_hdr, Alignment(horizontal='center', vertical='center'), b_thin
                ws.column_dimensions['N'].width = 21.5
                for r in range(2, mr + 1):
                    cn = ws.cell(r, 14, f"=M{r}-'現状'!M{r}")
                    cn.font, cn.border, cn.number_format = f_dat, b_thin, '+#,##0.00;-#,##0.00;0.00'
                    b_vals = base_assign.get(str(ws.cell(r, 2).value or '').strip())
                    if b_vals:
                        for idx_c, col_i in enumerate([3, 4, 5, 6]):
                            cell = ws.cell(r, col_i)
                            val = str(cell.value or '').strip() if idx_c == 0 else norm_off(cell.value)
                            if val != b_vals[idx_c]:
                                cell.fill, cell.font = fill_yel, f_red

        for col_l, w_v in [('A', 13.5), ('B', 9.6), ('C', 13.9), ('D', 12.5), ('E', 13.5), ('F', 37.5)]:
            wb['新規営業所一覧'].column_dimensions[col_l].width = w_v
        for sname in ['現状', '案1', '案2', '案3', '案4']:
            for col_l, w_v in [('A', 12.5), ('B', 16.1), ('C', 14.0), ('D', 22.2), ('E', 12.7), ('F', 12.7), ('G', 14.9), ('H', 18.6), ('I', 20.4), ('J', 15.2), ('K', 18.9), ('L', 20.6)]:
                wb[sname].column_dimensions[col_l].width = w_v

        # 白地図エリアマップシート
        ws_map = wb.create_sheet(title="白地図エリアマップ")
        ws_map.views.sheetView[0].showGridLines = True
        ws_map['A1'] = "🗺️ 大阪府 市区町村別受持選択 白地図エリアマップ（現状 vs 案1〜案4）"
        ws_map['A1'].font = f_bold
        for ci, ht in enumerate(['パターン', 'J社 トンキロ(t・km)', 'T社 トンキロ(t・km)', '合計 トンキロ(t・km)', '合計 削減量', '合計 削減率(%)'], 1):
            c = ws_map.cell(3, ci, ht)
            c.font, c.fill, c.alignment, c.border = f_hdr, fill_hdr, Alignment(horizontal='center', vertical='center'), b_thin
        for ri, cr in enumerate(comb_rows, 4):
            for ci, val in enumerate([cr['パターン'], cr['J社_トンキロ'], cr['T社_トンキロ'], cr['合計_トンキロ'], cr['合計_削減量'], f"{cr['合計_削減率(%)']:+.1f}%"], 1):
                c = ws_map.cell(ri, ci, val)
                c.font, c.border = f_dat, b_thin

        pos_map = {1: ('B', 2), 2: ('E', 5), 3: ('M', 13), 4: ('X', 24)}
        for p in [1, 2, 3, 4]:
            cl, cn = pos_map[p]
            ws_map[f"{cl}11"], ws_map[f"{cl}11"].font = f"■ 案{p} 全体マップ", f_bold
            if pat_maps[p] is not None:
                ok, buf = cv2.imencode(".png", cv2.cvtColor(pat_maps[p], cv2.COLOR_RGB2BGR))
                if ok:
                    im = OpenPyxlImage(io.BytesIO(buf)); im.width, im.height = 380, 520
                    ws_map.add_image(im, f"{cl}12")
            ws_map[f"{cl}41"], ws_map[f"{cl}41"].font = f"■ 案{p} 一括担当マップ", f_bold
            if pat_bulk_maps[p] is not None:
                ok2, buf2 = cv2.imencode(".png", cv2.cvtColor(pat_bulk_maps[p], cv2.COLOR_RGB2BGR))
                if ok2:
                    im2 = OpenPyxlImage(io.BytesIO(buf2)); im2.width, im2.height = 380, 520
                    ws_map.add_image(im2, f"{cl}42")
            rr = 72
            ws_map.cell(rr, cn, "【凡例】").font = f_bold; rr += 1
            for pref, kk in [("J社: ", 'J'), ("T社: ", 'T')]:
                for oname, rgb in sorted(pat_legends[p][kk].items()):
                    hx = f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
                    cb = ws_map.cell(rr, cn, ""); cb.fill = PatternFill(start_color=hx, end_color=hx, fill_type="solid"); cb.border = b_thin
                    ws_map.cell(rr, cn + 1, f"{pref}{oname}").font = Font(name='BIZ UDPゴシック', size=9); rr += 1
            for mlbl, rgb in pat_legends[p]['MIX'].items():
                hx = f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
                cb = ws_map.cell(rr, cn, ""); cb.fill = PatternFill(start_color=hx, end_color=hx, fill_type="solid"); cb.border = b_thin
                ws_map.cell(rr, cn + 1, mlbl).font = Font(name='BIZ UDPゴシック', size=9); rr += 1

        for cl, wv in [('A', 14.3), ('B', 21.5), ('C', 21.9), ('D', 21.5), ('E', 13.7), ('F', 17.0)]:
            ws_map.column_dimensions[cl].width = wv
        for hc in ['J', 'K', 'S', 'T', 'U']:
            ws_map.column_dimensions[hc].hidden = True

        # ④ & ⑤ 営業所別集計比較シート（総合計＝J社合計＋T社合計 ＆ 現状総合計との差異）
        ws_off = wb.create_sheet(title="営業所別集計比較")
        ws_off.views.sheetView[0].showGridLines = True

        def write_section(start_r, title_sec, is_wt):
            ws_off.cell(start_r, 1, title_sec).font = f_bold
            df_j_s = build_office_df('J社', base_j_offs, is_wt)
            df_t_s = build_office_df('T社', base_t_offs, is_wt)
            
            def write_tbl(r0, sub_title, df_sub):
                ws_off.cell(r0, 1, sub_title).font = f_bold
                for ci, cn in enumerate(df_sub.columns, 1):
                    c = ws_off.cell(r0 + 1, ci, cn); c.font, c.fill, c.border = f_hdr, fill_hdr, b_thin
                for ri, rv in df_sub.iterrows():
                    is_t = (rv['営業所名'] == '合計')
                    for ci, cn in enumerate(df_sub.columns, 1):
                        c = ws_off.cell(r0 + 2 + ri, ci, rv[cn])
                        c.font, c.border = (f_bold if is_t else f_dat), b_thin
                        if is_t: c.fill = fill_tot
                        if ci > 1: c.number_format = '#,##0.00'
                return r0 + 1 + len(df_sub)

            j_tot_r = write_tbl(start_r + 2, f"🔴 J社 営業所別 {'配達重量（t）' if is_wt else 'トンキロ（t・km）'}比較表", df_j_s)
            t_tot_r = write_tbl(j_tot_r + 3, f"🔵 T社 営業所別 {'配達重量（t）' if is_wt else 'トンキロ（t・km）'}比較表", df_t_s)
            
            gt_r, df_r = t_tot_r + 2, t_tot_r + 3
            c_gt_lbl = ws_off.cell(gt_r, 1, "総合計（J社合計＋T社合計）" if is_wt else "総合計（J社合計＋T社合計 ※委託分除く）")
            c_gt_lbl.font, c_gt_lbl.fill, c_gt_lbl.border = f_bold, fill_tot, b_thin
            c_df_lbl = ws_off.cell(df_r, 1, "現状総合計との差異")
            c_df_lbl.font, c_df_lbl.fill, c_df_lbl.border = f_bold, fill_dif, b_thin
            
            for ci in range(2, len(df_j_s.columns) + 1):
                cl = openpyxl.utils.get_column_letter(ci)
                c1 = ws_off.cell(gt_r, ci, f"={cl}{j_tot_r}+{cl}{t_tot_r}")
                c1.font, c1.fill, c1.border, c1.number_format = f_bold, fill_tot, b_thin, '#,##0.00'
                c2 = ws_off.cell(df_r, ci, f"={cl}{gt_r}-$B${gt_r}")
                c2.font, c2.fill, c2.border, c2.number_format = f_bold, fill_dif, b_thin, '+#,##0.00;-#,##0.00;0.00'
            return df_r

        next_r = write_section(1, "【1. 各営業所の「現状」vs「案1〜4」合計配達重量（t）比較】", True)
        write_section(next_r + 3, "【2. 各営業所の「現状」vs「案1〜4」合計トンキロ（t・km）比較（※合計欄は委託分除く）】", False)
        ws_off.column_dimensions['A'].width = 34.0
        for ci in range(2, 7): ws_off.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = 18.0

    st.download_button("📥 全体シミュレーション結果Excel出力（現状・案1〜4・白地図・営業所別集計）", xls_buf.getvalue(), "大阪府配達エリア最適化シミュレーション_比較結果.xlsx", use_container_width=True, type="primary")

    st.markdown("---")
    st.markdown("### 🚚 J社 ＋ T社 全体合計：現状 vs 案1〜案4のトンキロ比較（※委託分除く・実道路ルート）")
    cols_m = st.columns(5)
    for i, rc in enumerate(comb_rows):
        dv, pv = rc['合計_削減量'], rc['合計_削減率(%)']
        dl = None if i == 0 else (f"削減: {dv:,.1f} ({pv:+.1f}%)" if dv >= 0 else f"増加: +{abs(dv):,.1f} (+{abs(pv):.1f}%)")
        cols_m[i].markdown(f"#### {rc['パターン']}")
        cols_m[i].metric("合計トンキロ", f"{rc['合計_トンキロ']:,.1f} ton-km", delta=dl)
        cols_m[i].caption(f"J社: {rc['J社_トンキロ']:,.1f} / T社: {rc['T社_トンキロ']:,.1f}")



# タブ2: 営業所別 集計比較
with tabs[1]:
    st.subheader("🏬 各営業所の「現状」vs「案1〜案4」集計比較")
    st.markdown("### 📦 1. 合計配達重量（t）比較")
    cw1, cw2 = st.columns(2)
    for col, comp, offs in [(cw1, 'J社', base_j_offs), (cw2, 'T社', base_t_offs)]:
        col.markdown(f"#### {'🔴' if comp=='J社' else '🔵'} {comp} 営業所別 配達重量（t）比較表")
        d_disp = build_office_df(comp, offs, True)
        col.dataframe(d_disp.style.format({c: '{:,.2f}' for c in d_disp.columns if c != '営業所名'}), use_container_width=True, hide_index=True)

    st.markdown("---")
    st.markdown("### 🚚 2. 合計トンキロ（t・km）比較（※合計欄は委託分除く）")
    ct1, ct2 = st.columns(2)
    for col, comp, offs in [(ct1, 'J社', base_j_offs), (ct2, 'T社', base_t_offs)]:
        col.markdown(f"#### {'🔴' if comp=='J社' else '🔵'} {comp} 営業所別 トンキロ（t・km）比較表")
        d_disp = build_office_df(comp, offs, False)
        col.dataframe(d_disp.style.format({c: '{:,.2f}' for c in d_disp.columns if c != '営業所名'}), use_container_width=True, hide_index=True)