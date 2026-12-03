import streamlit as st
import pandas as pd
import numpy as np
import cv2
import os
import math
import io
import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as OpenPyxlImage

# 1. ページ基本設定
st.set_page_config(
    page_title="配達エリア・トンキロ最適化シミュレーター（大阪府版）",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.title("🚚 運送2社 営業所受持エリア・トンキロ最適化シミュレーター（大阪府版）")
st.caption("大阪府の市区町村別・会社別の受持選択を行い、「現状」「4つの改正案」「最適解1〜5」の実道路ルート距離・トンキロ・配達重量の変化を一括比較・シミュレーションします。")

# 2. 大阪府 全72市区町村役場（区役所・市役所・町役場・村役場）NAVITIME基準 緯度・経度定義
MUNICIPAL_HALL_COORDS = {
    '大阪市都島区': (34.701269, 135.528071), '大阪市福島区': (34.692327, 135.472181), '大阪市此花区': (34.683038, 135.452308),
    '大阪市西区': (34.676221, 135.486039), '大阪市港区': (34.663908, 135.460661), '大阪市大正区': (34.650392, 135.472680),
    '大阪市天王寺区': (34.657907, 135.519342), '大阪市浪速区': (34.659434, 135.499611), '大阪市西淀川区': (34.711338, 135.456182),
    '大阪市東淀川区': (34.741203, 135.529402), '大阪市東成区': (34.669992, 135.541249), '大阪市生野区': (34.653741, 135.534394),
    '大阪市旭区': (34.721167, 135.544199), '大阪市城東区': (34.703200, 135.544783), '大阪市阿倍野区': (34.638959, 135.518477),
    '大阪市住吉区': (34.603662, 135.500613), '大阪市東住吉区': (34.622153, 135.526582), '大阪市西成区': (34.634862, 135.494354),
    '大阪市淀川区': (34.721016, 135.486690), '大阪市鶴見区': (34.704320, 135.574178), '大阪市住之江区': (34.609672, 135.482700),
    '大阪市平野区': (34.621133, 135.545959), '大阪市北区': (34.705351, 135.510005), '大阪市中央区': (34.681252, 135.509781),
    '堺市堺区': (34.573243, 135.483082), '堺市中区': (34.528332, 135.498618), '堺市東区': (34.538182, 135.536573),
    '堺市西区': (34.534989, 135.463954), '堺市南区': (34.486517, 135.490550), '堺市北区': (34.565340, 135.517159),
    '堺市美原区': (34.538535, 135.559815), '岸和田市': (34.460624, 135.370812), '豊中市': (34.781415, 135.469682),
    '池田市': (34.821675, 135.428533), '吹田市': (34.761428, 135.515644), '泉大津市': (34.504269, 135.410446),
    '高槻市': (34.848215, 135.616921), '貝塚市': (34.442610, 135.357812), '守口市': (34.735777, 135.561730),
    '枚方市': (34.814312, 135.650318), '茨木市': (34.816325, 135.568514), '八尾市': (34.626918, 135.600812),
    '泉佐野市': (34.408312, 135.328215), '富田林市': (34.499518, 135.597111), '寝屋川市': (34.766114, 135.627912),
    '河内長野市': (34.455812, 135.563615), '松原市': (34.577715, 135.551712), '大東市': (34.711815, 135.623812),
    '和泉市': (34.484215, 135.425318), '箕面市': (34.826915, 135.470612), '柏原市': (34.578615, 135.625812),
    '羽曳野市': (34.558215, 135.606412), '門真市': (34.739215, 135.586712), '摂津市': (34.777915, 135.561912),
    '高石市': (34.521415, 135.441412), '藤井寺市': (34.573915, 135.596712), '東大阪市': (34.679315, 135.600912),
    '泉南市': (34.365815, 135.273612), '四條畷市': (34.736915, 135.641912), '交野市': (34.787815, 135.680612),
    '大阪狭山市': (34.503615, 135.554212), '阪南市': (34.359215, 135.240312), '島本町': (34.883715, 135.662612),
    '豊能町': (34.918935, 135.494149), '能勢町': (34.973410, 135.413855), '忠岡町': (34.486715, 135.391712),
    '熊取町': (34.403615, 135.353912), '田尻町': (34.398615, 135.291412), '岬町': (34.316815, 135.146212),
    '太子町': (34.522215, 135.648912), '河南町': (34.488315, 135.635812), '千早赤阪村': (34.456915, 135.618912)
}

MUNICIPAL_ADDRESS_LOOKUP = {
    '大阪市都島区': '大阪府大阪市都島区中野町2-16-20', '堺市堺区': '大阪府堺市堺区南瓦町3-1',
    '岸和田市': '大阪府岸和田市岸城町7-1', '東大阪市': '大阪府東大阪市荒本北1-1-1',
    '堺市美原区': '大阪府堺市美原区黒山167-1', '茨木市': '大阪府茨木市駅前3-8-13',
    '泉佐野市': '大阪府泉佐野市市場東1-1-1', '松原市': '大阪府松原市阿保1-1-1',
    '羽曳野市': '大阪府羽曳野市誉田4-1-1', '八尾市': '大阪府八尾市本町1-1-1',
    '藤井寺市': '大阪府藤井寺市岡1-1-1', '貝塚市': '大阪府貝塚市畠中1-17-1'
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

FULL_CITY_COORDS_LOOKUP = {
    '東大阪市': (34.679315, 135.600912), '東大阪': (34.679315, 135.600912),
    '大阪市都島区': (34.701269, 135.528071), '都島区': (34.701269, 135.528071), '都島': (34.701269, 135.528071),
    '大阪市福島区': (34.692327, 135.472181), '福島区': (34.692327, 135.472181),
    '大阪市此花区': (34.683038, 135.452308), '此花区': (34.683038, 135.452308),
    '大阪市西区': (34.676221, 135.486039), '大阪市港区': (34.663908, 135.460661),
    '大阪市大正区': (34.650392, 135.472680), '大正区': (34.650392, 135.472680),
    '大阪市天王寺区': (34.657907, 135.519342), '天王寺区': (34.657907, 135.519342), '天王寺': (34.657907, 135.519342),
    '大阪市浪速区': (34.659434, 135.499611), '浪速区': (34.659434, 135.499611),
    '大阪市西淀川区': (34.711338, 135.456182), '西淀川区': (34.711338, 135.456182),
    '大阪市東淀川区': (34.741203, 135.529402), '東淀川区': (34.741203, 135.529402),
    '大阪市東成区': (34.669992, 135.541249), '東成区': (34.669992, 135.541249),
    '大阪市生野区': (34.653741, 135.534394), '生野区': (34.653741, 135.534394),
    '大阪市旭区': (34.721167, 135.544199), '大阪市城東区': (34.703200, 135.544783),
    '城東区': (34.703200, 135.544783), '大阪市阿倍野区': (34.638959, 135.518477),
    '阿倍野区': (34.638959, 135.518477), '阿倍野': (34.638959, 135.518477),
    '大阪市住吉区': (34.603662, 135.500613), '大阪市東住吉区': (34.622153, 135.526582),
    '東住吉区': (34.622153, 135.526582), '大阪市西成区': (34.634862, 135.494354),
    '西成区': (34.634862, 135.494354), '大阪市淀川区': (34.721016, 135.486690),
    '淀川区': (34.721016, 135.486690), '大阪市鶴見区': (34.704320, 135.574178),
    '鶴見区': (34.704320, 135.574178), '大阪市住之江区': (34.609672, 135.482700),
    '住之江区': (34.609672, 135.482700), '住之江': (34.609672, 135.482700),
    '大阪市平野区': (34.621133, 135.545959), '平野区': (34.621133, 135.545959),
    '大阪市北区': (34.705351, 135.510005), '大阪市中央区': (34.681252, 135.509781),
    '堺市堺区': (34.573243, 135.483082), '堺区': (34.573243, 135.483082),
    '堺市中区': (34.528332, 135.498618), '堺市東区': (34.538182, 135.536573),
    '堺市西区': (34.534989, 135.463954), '堺市南区': (34.486517, 135.490550),
    '堺市北区': (34.565340, 135.517159), '堺市美原区': (34.538535, 135.559815),
    '美原区': (34.538535, 135.559815), '美原': (34.538535, 135.559815),
    '岸和田市': (34.460624, 135.370812), '岸和田': (34.460624, 135.370812),
    '豊中市': (34.781415, 135.469682), '豊中': (34.781415, 135.469682),
    '池田市': (34.821675, 135.428533), '池田': (34.821675, 135.428533),
    '吹田市': (34.761428, 135.515644), '吹田': (34.761428, 135.515644),
    '泉大津市': (34.504269, 135.410446), '泉大津': (34.504269, 135.410446),
    '高槻市': (34.848215, 135.616921), '高槻': (34.848215, 135.616921),
    '貝塚市': (34.442610, 135.357812), '貝塚': (34.442610, 135.357812),
    '守口市': (34.735777, 135.561730), '守口': (34.735777, 135.561730),
    '枚方市': (34.814312, 135.650318), '枚方': (34.814312, 135.650318),
    '茨木市': (34.816325, 135.568514), '茨木': (34.816325, 135.568514),
    '八尾市': (34.626918, 135.600812), '八尾': (34.626918, 135.600812),
    '泉佐野市': (34.408312, 135.328215), '泉佐野': (34.408312, 135.328215),
    '富田林市': (34.499518, 135.597111), '富田林': (34.499518, 135.597111),
    '寝屋川市': (34.766114, 135.627912), '寝屋川': (34.766114, 135.627912),
    '河内長野市': (34.455812, 135.563615), '河内長野': (34.455812, 135.563615),
    '松原市': (34.577715, 135.551712), '松原': (34.577715, 135.551712),
    '大東市': (34.711815, 135.623812), '大東': (34.711815, 135.623812),
    '和泉市': (34.484215, 135.425318), '和泉': (34.484215, 135.425318),
    '箕面市': (34.826915, 135.470612), '箕面': (34.826915, 135.470612),
    '柏原市': (34.578615, 135.625812), '柏原': (34.578615, 135.625812),
    '羽曳野市': (34.558215, 135.606412), '羽曳野': (34.558215, 135.606412),
    '門真市': (34.739215, 135.586712), '門真': (34.739215, 135.586712),
    '摂津市': (34.777915, 135.561912), '摂津': (34.777915, 135.561912),
    '高石市': (34.521415, 135.441412), '高石': (34.521415, 135.441412),
    '藤井寺市': (34.573915, 135.596712), '藤井寺': (34.573915, 135.596712),
    '泉南市': (34.365815, 135.273612), '泉南': (34.365815, 135.273612),
    '四條畷市': (34.736915, 135.641912), '四條畷': (34.736915, 135.641912),
    '交野市': (34.787815, 135.680612), '交野': (34.787815, 135.680612),
    '大阪狭山市': (34.503615, 135.554212), '大阪狭山': (34.503615, 135.554212),
    '阪南市': (34.359215, 135.240312), '阪南': (34.359215, 135.240312),
    '島本町': (34.883715, 135.662612), '島本': (34.883715, 135.662612),
    '豊能町': (34.918935, 135.494149), '豊能': (34.918935, 135.494149),
    '能勢町': (34.973410, 135.413855), '能勢': (34.973410, 135.413855),
    '忠岡町': (34.486715, 135.391712), '忠岡': (34.486715, 135.391712),
    '熊取町': (34.403615, 135.353912), '熊取': (34.403615, 135.353912),
    '田尻町': (34.398615, 135.291412), '田尻': (34.398615, 135.291412),
    '岬町': (34.316815, 135.146212), '太子町': (34.522215, 135.648912),
    '河南町': (34.488315, 135.635812), '千早赤阪村': (34.456915, 135.618912),
    '千早赤阪': (34.456915, 135.618912), '尼崎市': (34.708300, 135.408300),
    '尼崎': (34.708300, 135.408300), '神戸市': (34.690100, 135.195500),
    '神戸': (34.690100, 135.195500), '西宮市': (34.737600, 135.341400),
    '西宮': (34.737600, 135.341400), '京都市': (34.985800, 135.758300),
    '京都': (34.985800, 135.758300), '堺市': (34.573243, 135.483082),
    '堺': (34.573243, 135.483082), '大阪市': (34.693727, 135.502145),
    '大阪': (34.693727, 135.502145)
}

def geocode_address_precise(address_str):
    if not address_str:
        return (34.693727, 135.502145)
    try:
        res = requests.get("https://msearch.gsi.go.jp/address-search/AddressSearch", params={"q": address_str}, timeout=5)
        if res.status_code == 200:
            data = res.json()
            if isinstance(data, list) and len(data) > 0 and "geometry" in data[0]:
                lng, lat = data[0]["geometry"]["coordinates"]
                return (round(float(lat), 6), round(float(lng), 6))
    except Exception:
        pass
    for kw, coords in sorted(FULL_CITY_COORDS_LOOKUP.items(), key=lambda x: len(x[0]), reverse=True):
        if kw in address_str:
            return coords
    return (34.693727, 135.502145)

def calc_hubeny_distance_km(lat1, lon1, lat2, lon2):
    rad = math.pi / 180.0
    dy, dx = (lat1 - lat2) * rad, (lon1 - lon2) * rad
    p = ((lat1 + lat2) / 2.0) * rad
    a, e2 = 6378137.0, 0.0066943799901413165
    w = math.sqrt(1.0 - e2 * math.sin(p) * math.sin(p))
    m, n = (a * (1.0 - e2)) / (w ** 3), a / w
    return math.sqrt((dy * m) ** 2 + (dx * n * math.cos(p)) ** 2) / 1000.0

@st.cache_data(show_spinner=False)
def get_osrm_road_distances_from_origin(origin_lat, origin_lng):
    city_names = list(MUNICIPAL_HALL_COORDS.keys())
    dest_coords = [MUNICIPAL_HALL_COORDS[c] for c in city_names]
    coords_param = ";".join([f"{origin_lng},{origin_lat}"] + [f"{lng},{lat}" for (lat, lng) in dest_coords])
    url = f"https://router.project-osrm.org/table/v1/driving/{coords_param}?sources=0&annotations=distance"
    result_map = {}
    used_osrm = False
    try:
        resp = requests.get(url, timeout=10)
        if resp.status_code == 200:
            data = resp.json()
            if data.get("code") == "Ok" and data.get("distances") and len(data["distances"][0]) > 1:
                raw_distances = data["distances"][0][1:]
                for idx, c_name in enumerate(city_names):
                    dist_m = raw_distances[idx] if idx < len(raw_distances) else None
                    if dist_m is not None:
                        result_map[c_name] = round((float(dist_m) / 1000.0), 1)
                    else:
                        d_lat, d_lng = dest_coords[idx]
                        result_map[c_name] = round(calc_hubeny_distance_km(origin_lat, origin_lng, d_lat, d_lng) * 1.28, 1)
                used_osrm = True
    except Exception:
        used_osrm = False
    if not used_osrm:
        for c_name, (d_lat, d_lng) in MUNICIPAL_HALL_COORDS.items():
            result_map[c_name] = round(calc_hubeny_distance_km(origin_lat, origin_lng, d_lat, d_lng) * 1.28, 1)
    return result_map

def get_road_distance_km(origin_lat, origin_lng, city_name, municipal_coords):
    dist_map = get_osrm_road_distances_from_origin(round(float(origin_lat), 6), round(float(origin_lng), 6))
    if city_name in dist_map:
        return dist_map[city_name]
    c_lat, c_lon = municipal_coords.get(city_name, (34.681252, 135.509781))
    return round(calc_hubeny_distance_km(origin_lat, origin_lng, c_lat, c_lon) * 1.28, 1)

def parse_pattern_num(val):
    s = str(val).strip()
    res = [p for p in [1, 2, 3, 4] if str(p) in s or f"案{p}" in s or f"案{chr(ord('１')+p-1)}" in s]
    if not res and ('全' in s or '一括' in s or 'ALL' in s.upper()):
        return [1, 2, 3, 4]
    return res

def normalize_office_name(name_str):
    return str(name_str).strip().replace('（委託）', '(委託)')

def is_outsourced_office(name_str):
    return '委託' in str(name_str)

def check_df_row_outsourced(df_in, row_idx):
    for col in df_in.columns:
        if '委託' in str(col):
            val = str(df_in.loc[row_idx, col]).strip()
            if val in ['◯', '○', '〇', '有', '1', 'True', 'TRUE', 'Yes', 'YES']:
                return True
    return False

# 3. 基本データファイルアップロード
st.sidebar.header("📁 基本データ読み込み")
uploaded_file = st.sidebar.file_uploader("「営業所受持地域.xlsx」をドラッグ＆ドロップ", type=["xlsx"], key="base_excel_uploader")

if uploaded_file is None:
    st.info("👈 左側のサイドバーから「営業所受持地域.xlsx」をアップロードしてシミュレーションを開始してください。")
    st.stop()

@st.cache_data
def load_data(file):
    xls = pd.ExcelFile(file)
    return pd.read_excel(xls, sheet_name='J'), pd.read_excel(xls, sheet_name='T')

try:
    df_j, df_t = load_data(uploaded_file)
except Exception:
    st.error("データの読み込みに失敗しました。J, T シートが含まれるExcelファイルであることを確認してください。")
    st.stop()

J_SUB_CITY_MAP, T_SUB_CITY_MAP = {}, {}
for _i in range(len(df_j)):
    _c_name = str(df_j.loc[_i, '市区町村名\n（漢字）']).strip()
    _j_raw = normalize_office_name(df_j.loc[_i, 'J社営業所名'])
    _t_raw = normalize_office_name(df_t.loc[_i, 'T社営業所名'])
    _j_flag = is_outsourced_office(_j_raw) or check_df_row_outsourced(df_j, _i)
    _t_flag = is_outsourced_office(_t_raw) or check_df_row_outsourced(df_t, _i)
    if _j_flag and _j_raw not in ['-', 'nan', 'None', ''] and '(委託)' not in _j_raw:
        _j_raw = f"{_j_raw}(委託)"
    if _t_flag and _t_raw not in ['-', 'nan', 'None', ''] and '(委託)' not in _t_raw:
        _t_raw = f"{_t_raw}(委託)"
    J_SUB_CITY_MAP[_c_name] = (_j_flag, _j_raw)
    T_SUB_CITY_MAP[_c_name] = (_t_flag, _t_raw)

st.sidebar.markdown("---")
st.sidebar.header("📄 入力用Excelファイルの準備")
st.sidebar.caption("「新規営業所一覧」シートのC列に緯度・D列に経度を入力して取り込むと、その座標から実道路距離を算出します。")

def create_full_import_template(df_j_in, df_t_in):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as t_writer:
        df_cust_sample = pd.DataFrame([
            {'対象パターン': '案1', '所在地住所（備考）': '大阪府茨木市駅前1-1-1', '緯度': 34.816325, '経度': 135.568514},
            {'対象パターン': '案2', '所在地住所（備考）': '大阪府堺市堺区南瓦町3-1', '緯度': 34.573243, '経度': 135.483082},
            {'対象パターン': '案3', '所在地住所（備考）': '大阪府東大阪市荒本北1-1-1', '緯度': 34.679315, '経度': 135.600912},
            {'対象パターン': '案4', '所在地住所（備考）': '大阪府岸和田市岸城町7-1', '緯度': 34.460624, '経度': 135.370812},
        ])
        df_cust_sample.to_excel(t_writer, sheet_name='新規営業所一覧', index=False)
        tmpl_rows = []
        for i in range(len(df_j_in)):
            code = df_j_in.loc[i, '市区町村コード']
            city = str(df_j_in.loc[i, '市区町村名\n（漢字）']).strip()
            off_j = J_SUB_CITY_MAP.get(city, (False, normalize_office_name(df_j_in.loc[i, 'J社営業所名'])))[1]
            off_t = T_SUB_CITY_MAP.get(city, (False, normalize_office_name(df_t_in.loc[i, 'T社営業所名'])))[1]
            tmpl_rows.append({'市町村コード': code, '市町村名': city, '市町村一括担当': 'なし', '市町村一括担当営業所': '-', 'J社個別': off_j, 'T社個別': off_t})
        df_tmpl_base = pd.DataFrame(tmpl_rows)
        for p_i in [1, 2, 3, 4]:
            df_tmpl_base.to_excel(t_writer, sheet_name=f'案{p_i}', index=False)
    return buf.getvalue()

st.sidebar.download_button(
    label="📄 一括取り込み用Excelテンプレートをダウンロード（C列:緯度・D列:経度対応）",
    data=create_full_import_template(df_j, df_t),
    file_name="変更案設定_一括取り込み用テンプレート.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True
)

st.sidebar.markdown("---")
st.sidebar.header("📥 変更案設定Excelを取り込み")

for p_idx in [1, 2, 3, 4]:
    if f"custom_offices_p{p_idx}" not in st.session_state:
        st.session_state[f"custom_offices_p{p_idx}"] = []

J_PALETTE = [(220, 38, 38), (249, 115, 22), (236, 72, 153), (185, 28, 28), (245, 158, 11), (225, 29, 72), (153, 27, 27), (251, 146, 60)]
T_PALETTE = [(37, 99, 235), (6, 182, 212), (79, 70, 229), (14, 165, 233), (29, 78, 216), (20, 184, 166), (30, 58, 138), (56, 189, 248)]
MIX_PALETTE = [
    (22, 163, 74), (147, 51, 234), (234, 179, 8), (132, 204, 22), (192, 38, 211),
    (13, 148, 136), (168, 85, 247), (101, 163, 13), (217, 70, 239), (5, 150, 105),
    (250, 204, 21), (124, 58, 237), (74, 222, 128), (232, 121, 249), (163, 230, 53),
    (139, 92, 246), (16, 185, 129), (190, 24, 93), (202, 138, 4), (109, 40, 217)
]

def generate_office_colors(df_j, df_t, custom_offices, p_idx=None):
    j_base = [J_SUB_CITY_MAP.get(str(df_j.loc[i, '市区町村名\n（漢字）']).strip(), (False, normalize_office_name(df_j.loc[i, 'J社営業所名'])))[1] for i in range(len(df_j))]
    t_base = [T_SUB_CITY_MAP.get(str(df_t.loc[i, '市区町村名\n（漢字）']).strip(), (False, normalize_office_name(df_t.loc[i, 'T社営業所名'])))[1] for i in range(len(df_t))]
    j_cust = [normalize_office_name(o['name']) for o in custom_offices if o['company'] == 'J社']
    t_cust = [normalize_office_name(o['name']) for o in custom_offices if o['company'] == 'T社']
    j_cust_sub = [f"{name}(委託)" for name in j_cust if '(委託)' not in name]
    t_cust_sub = [f"{name}(委託)" for name in t_cust if '(委託)' not in name]
    if p_idx is not None:
        for default_new, cust_l, sub_l in [(f"J社案{p_idx}", j_cust, j_cust_sub), (f"T社案{p_idx}", t_cust, t_cust_sub)]:
            if default_new not in cust_l:
                cust_l.append(default_new)
            if f"{default_new}(委託)" not in sub_l:
                sub_l.append(f"{default_new}(委託)")
    j_offices = sorted(list(set(j_base + j_cust + j_cust_sub)))
    t_offices = sorted(list(set(t_base + t_cust + t_cust_sub)))
    j_color_map = {off: J_PALETTE[idx % len(J_PALETTE)] for idx, off in enumerate(j_offices)}
    t_color_map = {off: T_PALETTE[idx % len(T_PALETTE)] for idx, off in enumerate(t_offices)}
    return j_color_map, t_color_map, j_offices, t_offices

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

def get_city_fill_color_and_usage(bulk_comp, bulk_off, j_indiv, t_indiv, j_cmap, t_cmap, assigned_mix_colors):
    bulk_comp = str(bulk_comp).strip()
    bulk_off = normalize_office_name(bulk_off)
    j_indiv = normalize_office_name(j_indiv)
    t_indiv = normalize_office_name(t_indiv)

    def find_office(off_name, pref_comp=None):
        clean_name = off_name.replace('(委託)', '').strip()
        order = [('J', j_cmap), ('T', t_cmap)] if pref_comp != 'T社' else [('T', t_cmap), ('J', j_cmap)]
        for code, cmap in order:
            if off_name in cmap: return (code, off_name, cmap[off_name])
            if clean_name in cmap: return (code, clean_name, cmap[clean_name])
        return None

    if bulk_off not in ['-', 'nan', 'None', '']:
        res = find_office(bulk_off, bulk_comp if bulk_comp in ['J社', 'T社'] else None)
        if res: return res[2], res

    has_j = j_indiv not in ['-', 'nan', 'None', '']
    has_t = t_indiv not in ['-', 'nan', 'None', '']
    if has_j and has_t:
        mix_label = f"J社:{j_indiv} × T社:{t_indiv}"
        if mix_label not in assigned_mix_colors:
            assigned_mix_colors[mix_label] = MIX_PALETTE[len(assigned_mix_colors) % len(MIX_PALETTE)]
        rgb = assigned_mix_colors[mix_label]
        return rgb, ('MIX', mix_label, rgb)
    elif has_j:
        res = find_office(j_indiv, 'J社')
        return (res[2], res) if res else ((220, 38, 38), ('J', j_indiv, (220, 38, 38)))
    elif has_t:
        res = find_office(t_indiv, 'T社')
        return (res[2], res) if res else ((37, 99, 235), ('T', t_indiv, (37, 99, 235)))
    return (200, 200, 200), ('GRAY', '未割り当て（灰色）', (200, 200, 200))

def get_bulk_only_fill_color(bulk_comp, bulk_off, j_cmap, t_cmap):
    bulk_comp = str(bulk_comp).strip()
    bulk_off = normalize_office_name(bulk_off)
    if bulk_off not in ['-', 'nan', 'None', '']:
        clean_name = bulk_off.replace('(委託)', '').strip()
        order = [('J', j_cmap), ('T', t_cmap)] if bulk_comp != 'T社' else [('T', t_cmap), ('J', j_cmap)]
        for code, cmap in order:
            if bulk_off in cmap: return cmap[bulk_off], (code, bulk_off, cmap[bulk_off])
            if clean_name in cmap: return cmap[clean_name], (code, clean_name, cmap[clean_name])
    return (255, 255, 255), None

def compute_distance_and_tonkm(city_name, bulk_comp, bulk_off, j_indiv_off, t_indiv_off, wt_j_kg, wt_t_kg, office_info, municipal_coords):
    if bulk_comp in ['なし', '-', 'nan', 'None', '']:
        bulk_off = '-'

    def lookup_coords(comp_prefix, off_str):
        if not off_str or off_str == '-':
            return None
        clean_off = normalize_office_name(off_str).replace('(委託)', '').strip()
        info = office_info.get((comp_prefix, off_str)) or office_info.get((comp_prefix, clean_off))
        if not info:
            other_prefix = 'T社' if comp_prefix == 'J社' else 'J社'
            info = office_info.get((other_prefix, off_str)) or office_info.get((other_prefix, clean_off))
        return info.get('coords') if info else None

    if bulk_off != '-' and bulk_off is not None:
        c_prefix = bulk_comp if bulk_comp in ['J社', 'T社'] else 'J社'
        coords = lookup_coords(c_prefix, bulk_off)
        dist = get_road_distance_km(coords[0], coords[1], city_name, municipal_coords) if coords else 0.0
        dist_j, dist_t = dist, dist
    else:
        j_coords = lookup_coords('J社', j_indiv_off) if (j_indiv_off and j_indiv_off != '-') else None
        t_coords = lookup_coords('T社', t_indiv_off) if (t_indiv_off and t_indiv_off != '-') else None
        dist_j = get_road_distance_km(j_coords[0], j_coords[1], city_name, municipal_coords) if j_coords else 0.0
        dist_t = get_road_distance_km(t_coords[0], t_coords[1], city_name, municipal_coords) if t_coords else 0.0

    return dist_j, round(dist_j * (wt_j_kg / 1000.0), 2), dist_t, round(dist_t * (wt_t_kg / 1000.0), 2)

def build_initial_scenario_df(office_info_dict):
    rows = []
    for i in range(len(df_j)):
        code = df_j.loc[i, '市区町村コード']
        city = str(df_j.loc[i, '市区町村名\n（漢字）']).strip()
        wt_j_kg, wt_t_kg = df_j.loc[i, '配達重量\n(日当たり)'], df_t.loc[i, '配達重量\n(日当たり)']
        off_j_def = J_SUB_CITY_MAP.get(city, (False, normalize_office_name(df_j.loc[i, 'J社営業所名'])))[1]
        off_t_def = T_SUB_CITY_MAP.get(city, (False, normalize_office_name(df_t.loc[i, 'T社営業所名'])))[1]
        dist_j, tk_j, dist_t, tk_t = compute_distance_and_tonkm(city, 'なし', '-', off_j_def, off_t_def, wt_j_kg, wt_t_kg, office_info_dict, MUNICIPAL_HALL_COORDS)
        rows.append({
            '市町村コード': code, '市町村名': city, '市町村一括担当': 'なし', '市町村一括担当営業所': '-',
            'J社個別': off_j_def, 'T社個別': off_t_def,
            'J社 距離(km)': dist_j, 'J社 配達重量(kg)': wt_j_kg, 'J社 トンキロ(t・km)': tk_j,
            'T社 距離(km)': dist_t, 'T社 配達重量(kg)': wt_t_kg, 'T社 トンキロ(t・km)': tk_t,
            '_j_def_off': off_j_def, '_t_def_off': off_t_def
        })
    return pd.DataFrame(rows)

for p_idx in [1, 2, 3, 4]:
    if f"table_data_p{p_idx}" not in st.session_state:
        st.session_state[f"table_data_p{p_idx}"] = build_initial_scenario_df(EXISTING_OFFICES_INFO).copy(deep=True)

@st.cache_data(show_spinner="実道路ルート距離による全体最適解を解析中...")
def solve_optimal_scenario_v7_navitime(df_j_in, df_t_in, exclude_cities=(), j_new_name='J社最適', t_new_name='T社最適', j_close_fixed=None, t_close_fixed='東大阪'):
    j_close_candidates = [j_close_fixed] if j_close_fixed else [k[1] for k in EXISTING_OFFICES_INFO.keys() if k[0] == 'J社' and k[1] != '京都']
    best_total_tk = float('inf')
    best_config = None
    cities = []
    for i in range(len(df_j_in)):
        c_name = str(df_j_in.loc[i, '市区町村名\n（漢字）']).strip()
        is_j_sub, off_j_def = J_SUB_CITY_MAP.get(c_name, (False, normalize_office_name(df_j_in.loc[i, 'J社営業所名'])))
        is_t_sub, off_t_def = T_SUB_CITY_MAP.get(c_name, (False, normalize_office_name(df_t_in.loc[i, 'T社営業所名'])))
        cities.append({
            'code': df_j_in.loc[i, '市区町村コード'], 'name': c_name,
            'wt_j': df_j_in.loc[i, '配達重量\n(日当たり)'], 'wt_t': df_t_in.loc[i, '配達重量\n(日当たり)'],
            'orig_j': off_j_def, 'orig_t': off_t_def, 'is_j_sub': is_j_sub, 'is_t_sub': is_t_sub
        })

    existing_road_maps = {k: get_osrm_road_distances_from_origin(v['coords'][0], v['coords'][1]) for k, v in EXISTING_OFFICES_INFO.items()}

    for candidate_city, cand_coords in MUNICIPAL_HALL_COORDS.items():
        if candidate_city in exclude_cities:
            continue
        cand_road_map = get_osrm_road_distances_from_origin(cand_coords[0], cand_coords[1])
        for j_close in j_close_candidates:
            active_j_names = [k[1] for k in EXISTING_OFFICES_INFO.keys() if k[0] == 'J社' and k[1] != j_close] + [j_new_name]
            active_t_names = [k[1] for k in EXISTING_OFFICES_INFO.keys() if k[0] == 'T社' and k[1] != t_close_fixed] + [t_new_name]
            total_tk = 0.0
            city_assignments = []
            for c_item in cities:
                c_name = c_item['name']
                wt_j_ton, wt_t_ton = c_item['wt_j'] / 1000.0, c_item['wt_t'] / 1000.0
                if c_item['is_j_sub']:
                    j_ind_cand = c_item['orig_j']
                    best_j_dist = existing_road_maps.get(('J社', j_ind_cand.replace('(委託)', '').strip()), {}).get(c_name, 0.0)
                else:
                    j_ind_cand, best_j_dist = min(
                        ((off, cand_road_map.get(c_name, 0.0) if off == j_new_name else existing_road_maps.get(('J社', off), {}).get(c_name, 0.0)) for off in active_j_names),
                        key=lambda x: x[1]
                    )
                if c_item['is_t_sub']:
                    t_ind_cand = c_item['orig_t']
                    best_t_dist = existing_road_maps.get(('T社', t_ind_cand.replace('(委託)', '').strip()), {}).get(c_name, 0.0)
                else:
                    t_ind_cand, best_t_dist = min(
                        ((off, cand_road_map.get(c_name, 0.0) if off == t_new_name else existing_road_maps.get(('T社', off), {}).get(c_name, 0.0)) for off in active_t_names),
                        key=lambda x: x[1]
                    )
                tk_indiv = (best_j_dist * wt_j_ton) + (best_t_dist * wt_t_ton)
                if not c_item['is_j_sub'] and not c_item['is_t_sub']:
                    d_bulk = cand_road_map.get(c_name, 0.0)
                    tk_bulk = d_bulk * (wt_j_ton + wt_t_ton)
                    if tk_bulk < tk_indiv and wt_t_ton > 0:
                        bulk_comp, bulk_off, j_ind, t_ind, dj, dt = 'J社', j_new_name, '-', '-', d_bulk, d_bulk
                    else:
                        bulk_comp, bulk_off, j_ind, t_ind, dj, dt = 'なし', '-', j_ind_cand, t_ind_cand, best_j_dist, best_t_dist
                else:
                    bulk_comp, bulk_off, j_ind, t_ind, dj, dt = 'なし', '-', j_ind_cand, t_ind_cand, best_j_dist, best_t_dist

                tk_j_c, tk_t_c = round(dj * wt_j_ton, 2), round(dt * wt_t_ton, 2)
                if not c_item['is_j_sub']: total_tk += tk_j_c
                if not c_item['is_t_sub']: total_tk += tk_t_c
                city_assignments.append({
                    '市町村コード': c_item['code'], '市町村名': c_name,
                    '市町村一括担当': bulk_comp, '市町村一括担当営業所': bulk_off,
                    'J社個別': j_ind, 'T社個別': t_ind,
                    'J社 距離(km)': dj, 'J社 配達重量(kg)': c_item['wt_j'], 'J社 トンキロ(t・km)': tk_j_c,
                    'T社 距離(km)': dt, 'T社 配達重量(kg)': c_item['wt_t'], 'T社 トンキロ(t・km)': tk_t_c,
                    '_j_def_off': c_item['orig_j'], '_t_def_off': c_item['orig_t']
                })
            if total_tk < best_total_tk:
                best_total_tk = total_tk
                best_config = {
                    'cand_city': candidate_city, 'cand_coords': cand_coords,
                    'cand_address': MUNICIPAL_ADDRESS_LOOKUP.get(candidate_city, f"大阪府{candidate_city}"),
                    'j_close': j_close, 't_close': t_close_fixed,
                    'total_tk': round(total_tk, 2), 'df': pd.DataFrame(city_assignments)
                }
    return best_config

best_opt_res = solve_optimal_scenario_v7_navitime(df_j, df_t, (), 'J社最適', 'T社最適', None, '東大阪')
best_opt2_res = solve_optimal_scenario_v7_navitime(df_j, df_t, ('東大阪市',), 'J社最適2', 'T社最適2', None, '東大阪')
best_opt3_res = solve_optimal_scenario_v7_navitime(df_j, df_t, (), 'J社最適3', 'T社最適3', '松原', '東大阪')
best_opt4_res = solve_optimal_scenario_v7_navitime(df_j, df_t, ('東大阪市',), 'J社最適4', 'T社最適4', '東大阪', '東大阪')
best_opt5_res = solve_optimal_scenario_v7_navitime(df_j, df_t, (), 'J社最適5', 'T社最適5', '貝塚', '泉佐野')

# 変更案設定Excelファイルの取り込み処理
imported_scenario_file = st.sidebar.file_uploader("変更案設定Excelを選択 (案1〜4)", type=["xlsx"], key="scenario_excel_uploader")
if imported_scenario_file is not None:
    try:
        xls_imp = pd.ExcelFile(imported_scenario_file)
        if '新規営業所一覧' in xls_imp.sheet_names:
            df_imp_cust = pd.read_excel(xls_imp, sheet_name='新規営業所一覧')
            cols_cust = list(df_imp_cust.columns)
            for _, c_row in df_imp_cust.iterrows():
                p_val = c_row.iloc[0] if len(cols_cust) > 0 else ''
                c_addr = str(c_row.iloc[1]).strip() if len(cols_cust) > 1 and pd.notna(c_row.iloc[1]) else ''
                lat_raw = c_row.get('緯度') if '緯度' in df_imp_cust.columns else (c_row.iloc[2] if len(cols_cust) > 2 else None)
                lng_raw = c_row.get('経度') if '経度' in df_imp_cust.columns else (c_row.iloc[3] if len(cols_cust) > 3 else None)
                lat_val, lng_val = None, None
                try:
                    if pd.notna(lat_raw) and pd.notna(lng_raw) and str(lat_raw).strip() != '' and str(lng_raw).strip() != '':
                        lat_val, lng_val = round(float(lat_raw), 6), round(float(lng_raw), 6)
                except (ValueError, TypeError):
                    pass
                p_nums = parse_pattern_num(p_val) or [1, 2, 3, 4]
                coords = (lat_val, lng_val) if (lat_val is not None and lng_val is not None) else (geocode_address_precise(c_addr) if (c_addr and c_addr != 'nan') else None)
                if coords is not None:
                    disp_addr = c_addr if (c_addr and c_addr != 'nan') else f"緯度:{coords[0]}, 経度:{coords[1]}"
                    for p_num in p_nums:
                        j_n, t_n = f"J社案{p_num}", f"T社案{p_num}"
                        st.session_state[f"custom_offices_p{p_num}"] = [x for x in st.session_state[f"custom_offices_p{p_num}"] if x['name'] not in [j_n, t_n]]
                        st.session_state[f"custom_offices_p{p_num}"].extend([
                            {'company': 'J社', 'name': j_n, 'address': disp_addr, 'coords': coords},
                            {'company': 'T社', 'name': t_n, 'address': disp_addr, 'coords': coords}
                        ])
        for p_i in [1, 2, 3, 4]:
            if f'案{p_i}' in xls_imp.sheet_names:
                df_imp_p = pd.read_excel(xls_imp, sheet_name=f'案{p_i}')
                curr_p_df = st.session_state[f"table_data_p{p_i}"]
                p_off_info = dict(EXISTING_OFFICES_INFO)
                for cust in st.session_state[f"custom_offices_p{p_i}"]:
                    p_off_info[(cust['company'], cust['name'])] = {'address': cust['address'], 'coords': cust['coords']}
                for _, r_imp in df_imp_p.iterrows():
                    c_name = str(r_imp.get('市町村名', '')).strip()
                    match_idx = curr_p_df[curr_p_df['市町村名'] == c_name].index
                    if len(match_idx) > 0:
                        i_t = match_idx[0]
                        b_comp = str(r_imp.get('市町村一括担当', curr_p_df.loc[i_t, '市町村一括担当'])).strip()
                        b_off = normalize_office_name(r_imp.get('市町村一括担当営業所', '-'))
                        j_ind = normalize_office_name(r_imp.get('J社個別', curr_p_df.loc[i_t, 'J社個別']))
                        t_ind = normalize_office_name(r_imp.get('T社個別', curr_p_df.loc[i_t, 'T社個別']))
                        if b_comp in ['nan', 'None', '', 'なし', '-']: b_comp, b_off = 'なし', '-'
                        if b_off in ['nan', 'None', '']: b_off = '-'
                        if j_ind in ['nan', 'None', '']: j_ind = '-'
                        if t_ind in ['nan', 'None', '']: t_ind = '-'
                        j_flg, j_nrm = J_SUB_CITY_MAP.get(c_name, (False, j_ind))
                        if j_flg and j_ind == j_nrm.replace('(委託)', ''): j_ind = j_nrm
                        t_flg, t_nrm = T_SUB_CITY_MAP.get(c_name, (False, t_ind))
                        if t_flg and t_ind == t_nrm.replace('(委託)', ''): t_ind = t_nrm
                        dj, tkj, dt, tkt = compute_distance_and_tonkm(c_name, b_comp, b_off, j_ind, t_ind, curr_p_df.loc[i_t, 'J社 配達重量(kg)'], curr_p_df.loc[i_t, 'T社 配達重量(kg)'], p_off_info, MUNICIPAL_HALL_COORDS)
                        curr_p_df.at[i_t, '市町村一括担当'] = b_comp
                        curr_p_df.at[i_t, '市町村一括担当営業所'] = b_off
                        curr_p_df.at[i_t, 'J社個別'] = j_ind
                        curr_p_df.at[i_t, 'T社個別'] = t_ind
                        curr_p_df.at[i_t, 'J社 距離(km)'] = dj
                        curr_p_df.at[i_t, 'J社 トンキロ(t・km)'] = tkj
                        curr_p_df.at[i_t, 'T社 距離(km)'] = dt
                        curr_p_df.at[i_t, 'T社 トンキロ(t・km)'] = tkt
                st.session_state[f"table_data_p{p_i}"] = curr_p_df
        st.sidebar.success("変更案設定Excel（C列:緯度・D列:経度に基づく実道路距離）を取り込みました！")
    except Exception as e_imp:
        st.sidebar.error(f"Excel取り込みエラー: {e_imp}")

def render_osaka_map_and_collect_used_legend(df_map_source, j_cmap, t_cmap, bulk_only=False):
    map_img_path = next((p for p in ["画像4_2.png", "画像4_2.jpg", "画像4.png", "画像3.jpg"] if os.path.exists(p)), None)
    used_legend = {'J': {}, 'T': {}, 'MIX': {}, 'GRAY': False}
    if not map_img_path:
        return None, used_legend
    src_img = cv2.resize(cv2.imread(map_img_path), (1024, 1400), interpolation=cv2.INTER_AREA)
    h, w, _ = src_img.shape
    line_bin_dilated = cv2.dilate((cv2.cvtColor(src_img, cv2.COLOR_BGR2GRAY) > 40).astype(np.uint8) * 255, np.ones((3, 3), np.uint8), iterations=1)
    canvas_rgb = np.full((h, w, 3), 255, dtype=np.uint8)
    canvas_rgb[line_bin_dilated == 255] = (0, 0, 0)
    bg_protection_mask = np.zeros((h + 2, w + 2), np.uint8)
    cv2.floodFill(canvas_rgb.copy(), bg_protection_mask, (0, 0), (255, 255, 255), (15, 15, 15), (15, 15, 15), cv2.FLOODFILL_FIXED_RANGE)

    city_row_map = {str(r_m['市町村名']).strip(): r_m for _, r_m in df_map_source.iterrows()}
    assigned_mix_colors = {}

    for c_name, (sx, sy) in CITY_SEEDS.items():
        r_data = city_row_map.get(c_name)
        if r_data is not None:
            if bulk_only:
                fill_rgb, usage_tuple = get_bulk_only_fill_color(r_data.get('市町村一括担当', 'なし'), r_data.get('市町村一括担当営業所', '-'), j_cmap, t_cmap)
                if usage_tuple:
                    used_legend[usage_tuple[0]][usage_tuple[1]] = usage_tuple[2]
            else:
                fill_rgb, usage_tuple = get_city_fill_color_and_usage(r_data.get('市町村一括担当', 'なし'), r_data.get('市町村一括担当営業所', '-'), r_data.get('J社個別', '-'), r_data.get('T社個別', '-'), j_cmap, t_cmap, assigned_mix_colors)
                if usage_tuple[0] == 'GRAY':
                    used_legend['GRAY'] = True
                else:
                    used_legend[usage_tuple[0]][usage_tuple[1]] = usage_tuple[2]
        else:
            fill_rgb = (255, 255, 255) if bulk_only else (200, 200, 200)
            if not bulk_only: used_legend['GRAY'] = True

        target_coords = [(sx, sy)] + EXTRA_SEEDS.get(c_name, [])
        for cs_x, cs_y in target_coords:
            cs_x, cs_y = int(cs_x), int(cs_y)
            if 0 <= cs_x < w and 0 <= cs_y < h:
                if line_bin_dilated[cs_y, cs_x] == 255:
                    found = False
                    for r in range(1, 15):
                        for dy in range(-r, r + 1):
                            for dx in range(-r, r + 1):
                                nx, ny = cs_x + dx, cs_y + dy
                                if 0 <= nx < w and 0 <= ny < h and line_bin_dilated[ny, nx] == 0:
                                    cs_x, cs_y, found = nx, ny, True
                                    break
                            if found: break
                        if found: break
                if 0 <= cs_x < w and 0 <= cs_y < h and line_bin_dilated[cs_y, cs_x] == 0:
                    cv2.floodFill(canvas_rgb, bg_protection_mask.copy(), (cs_x, cs_y), fill_rgb, (15, 15, 15), (15, 15, 15), cv2.FLOODFILL_FIXED_RANGE)

    canvas_rgb[line_bin_dilated == 255] = (0, 0, 0)
    non_bg = np.where(cv2.cvtColor(canvas_rgb, cv2.COLOR_RGB2GRAY) < 250)
    if len(non_bg[0]) > 0:
        pad = 12
        cropped_img = canvas_rgb[max(0, np.min(non_bg[0]) - pad):min(h, np.max(non_bg[0]) + pad), max(0, np.min(non_bg[1]) - pad):min(w, np.max(non_bg[1]) + pad)]
    else:
        cropped_img = canvas_rgb
    return cropped_img, used_legend

# 4. タブUI構成
tab_names = [
    "📊 全体サマリー＆現状比較", "🏢 営業所別 集計比較",
    "📝 案1：受持選択（編集）", "📝 案2：受持選択（編集）", "📝 案3：受持選択（編集）", "📝 案4：受持選択（編集）",
    "⭐ 最適解：受持選択", "⭐ 最適解２：受持選択", "⭐ 最適解３：受持選択", "⭐ 最適解４：受持選択", "⭐ 最適解５：受持選択"
]
tabs = st.tabs(tab_names)

pattern_map_images = {1: None, 2: None, 3: None, 4: None}
pattern_bulk_map_images = {1: None, 2: None, 3: None, 4: None}
pattern_legend_info = {1: {}, 2: {}, 3: {}, 4: {}}
display_cols = [
    '市町村コード', '市町村名', '市町村一括担当', '市町村一括担当営業所',
    'J社個別', 'T社個別', 'J社 距離(km)', 'J社 配達重量(kg)', 'J社 トンキロ(t・km)',
    'T社 距離(km)', 'T社 配達重量(kg)', 'T社 トンキロ(t・km)'
]

def calc_company_stats_excluding_subcontract(df_in, label_name, cur_j_tk_ref=None, cur_t_tk_ref=None):
    j_tk_s, t_tk_s, j_wt_s, t_wt_s, j_c, t_c = 0.0, 0.0, 0.0, 0.0, 0, 0
    for _, r in df_in.iterrows():
        c_name = str(r['市町村名']).strip()
        bulk = str(r['市町村一括担当']).strip()
        bulk_off = normalize_office_name(r['市町村一括担当営業所'])
        j_ind, t_ind = normalize_office_name(r['J社個別']), normalize_office_name(r['T社個別'])
        j_tk, t_tk = float(r['J社 トンキロ(t・km)']), float(r['T社 トンキロ(t・km)'])
        j_wt, t_wt = float(r['J社 配達重量(kg)']) / 1000.0, float(r['T社 配達重量(kg)']) / 1000.0
        j_flg, j_orig = J_SUB_CITY_MAP.get(c_name, (False, ''))
        t_flg, t_orig = T_SUB_CITY_MAP.get(c_name, (False, ''))

        if bulk == 'J社':
            j_wt_s += (j_wt + t_wt); j_c += 1
            if not is_outsourced_office(bulk_off): j_tk_s += (j_tk + t_tk)
        elif bulk == 'T社':
            t_wt_s += (j_wt + t_wt); t_c += 1
            if not is_outsourced_office(bulk_off): t_tk_s += (j_tk + t_tk)
        else:
            if j_ind != '-':
                j_wt_s += j_wt; j_c += 1
                if not (is_outsourced_office(j_ind) or (j_flg and j_ind == j_orig.replace('(委託)', ''))): j_tk_s += j_tk
            if t_ind != '-':
                t_wt_s += t_wt; t_c += 1
                if not (is_outsourced_office(t_ind) or (t_flg and t_ind == t_orig.replace('(委託)', ''))): t_tk_s += t_tk

    j_d = (cur_j_tk_ref - j_tk_s) if cur_j_tk_ref is not None else 0.0
    j_p = round((j_d / cur_j_tk_ref * 100), 1) if (cur_j_tk_ref and cur_j_tk_ref > 0) else 0.0
    t_d = (cur_t_tk_ref - t_tk_s) if cur_t_tk_ref is not None else 0.0
    t_p = round((t_d / cur_t_tk_ref * 100), 1) if (cur_t_tk_ref and cur_t_tk_ref > 0) else 0.0
    return [
        {'パターン': label_name, '会社': 'J社', '担当自治体数': j_c, '配達重量_t': round(j_wt_s, 2), 'トンキロ': round(j_tk_s, 2), 'トンキロ削減量': round(j_d, 2), '削減率(%)': j_p},
        {'パターン': label_name, '会社': 'T社', '担当自治体数': t_c, '配達重量_t': round(t_wt_s, 2), 'トンキロ': round(t_tk_s, 2), 'トンキロ削減量': round(t_d, 2), '削減率(%)': t_p}
    ]

base_0_df_global = build_initial_scenario_df(EXISTING_OFFICES_INFO)
cur_base_stats_global = calc_company_stats_excluding_subcontract(base_0_df_global, '現状（基本）')
CUR_J_TK_OWN, CUR_T_TK_OWN = cur_base_stats_global[0]['トンキロ'], cur_base_stats_global[1]['トンキロ']
CUR_COMB_TK_OWN = CUR_J_TK_OWN + CUR_T_TK_OWN

# 共通の営業所別比較テーブル生成関数（UI・Excel共用）
base_j_offices_common = sorted(list(set(J_SUB_CITY_MAP[c][1] for c in J_SUB_CITY_MAP)))
base_t_offices_common = sorted(list(set(T_SUB_CITY_MAP[c][1] for c in T_SUB_CITY_MAP)))

def get_office_metrics_dict(p_df_in):
    w_dict, tk_dict = {}, {}
    for _, r_item in p_df_in.iterrows():
        c_name = str(r_item['市町村名']).strip()
        bulk = str(r_item['市町村一括担当']).strip()
        bulk_off = normalize_office_name(r_item['市町村一括担当営業所'])
        j_ind, t_ind = normalize_office_name(r_item['J社個別']), normalize_office_name(r_item['T社個別'])
        j_flg, j_orig = J_SUB_CITY_MAP.get(c_name, (False, ''))
        t_flg, t_orig = T_SUB_CITY_MAP.get(c_name, (False, ''))
        if j_flg and j_ind == j_orig.replace('(委託)', ''): j_ind = j_orig
        if t_flg and t_ind == t_orig.replace('(委託)', ''): t_ind = t_orig
        wt_j, wt_t = float(r_item['J社 配達重量(kg)']) / 1000.0, float(r_item['T社 配達重量(kg)']) / 1000.0
        tk_j, tk_t = float(r_item['J社 トンキロ(t・km)']), float(r_item['T社 トンキロ(t・km)'])
        if bulk in ['J社', 'T社']:
            key = (bulk, bulk_off)
            w_dict[key] = w_dict.get(key, 0.0) + (wt_j + wt_t)
            tk_dict[key] = tk_dict.get(key, 0.0) + (tk_j + tk_t)
        else:
            if j_ind != '-':
                w_dict[('J社', j_ind)] = w_dict.get(('J社', j_ind), 0.0) + wt_j
                tk_dict[('J社', j_ind)] = tk_dict.get(('J社', j_ind), 0.0) + tk_j
            if t_ind != '-':
                w_dict[('T社', t_ind)] = w_dict.get(('T社', t_ind), 0.0) + wt_t
                tk_dict[('T社', t_ind)] = tk_dict.get(('T社', t_ind), 0.0) + tk_t
    return w_dict, tk_dict

def build_company_compare_df(comp_name, base_offs, maps_list, is_weight=True):
    col_labels = ['現状', '案1', '案2', '案3', '案4', '最適解', '最適解２', '最適解３', '最適解４', '最適解５']
    new_keys = [None, f"{comp_name}案1", f"{comp_name}案2", f"{comp_name}案3", f"{comp_name}案4", f"{comp_name}最適", f"{comp_name}最適2", f"{comp_name}最適3", f"{comp_name}最適4", f"{comp_name}最適5"]
    suffix = "_配達重量_t" if is_weight else "_トンキロ"
    rows = []
    for off in base_offs:
        row = {'営業所名': off}
        for lbl, m in zip(col_labels, maps_list):
            row[f'{lbl}{suffix}'] = round(m.get((comp_name, off), 0.0), 2)
        rows.append(row)
    for is_sub_new in [False, True]:
        row_n = {'営業所名': f"{comp_name}新規営業所{'(委託)' if is_sub_new else ''}"}
        for lbl, m, nk in zip(col_labels, maps_list, new_keys):
            target_k = f"{nk}(委託)" if (nk and is_sub_new) else nk
            row_n[f'{lbl}{suffix}'] = round(m.get((comp_name, target_k), 0.0), 2) if target_k else 0.0
        rows.append(row_n)
    df_sub = pd.DataFrame(rows)
    df_for_tot = df_sub if is_weight else df_sub[~df_sub['営業所名'].apply(is_outsourced_office)]
    tot_row = {'営業所名': '合計'}
    for c in df_sub.columns:
        if c != '営業所名':
            tot_row[c] = round(df_for_tot[c].sum(), 2)
    return pd.concat([df_sub, pd.DataFrame([tot_row])], ignore_index=True)

# タブ3〜6: 案1〜案4 個別編集画面処理
for p_idx in [1, 2, 3, 4]:
    with tabs[p_idx + 1]:
        st.subheader(f"📝 案{p_idx}：市町村別・受持選択テーブル（実道路ルート距離算出）")
        st.caption(f"※ 案{p_idx} の設定を行います。緯度・経度を入力して登録すると、J社（J社案{p_idx}）とT社（T社案{p_idx}）の新規営業所が一括登録されます。")
        p_custom_offices = st.session_state[f"custom_offices_p{p_idx}"]
        j_color_map_p, t_color_map_p, j_offices_p, t_offices_p = generate_office_colors(df_j, df_t, p_custom_offices, p_idx=p_idx)
        all_offices_p = sorted(list(set(j_offices_p + t_offices_p)))
        p_office_info = dict(EXISTING_OFFICES_INFO)
        for cust in p_custom_offices:
            p_office_info[(cust['company'], cust['name'])] = {'address': cust['address'], 'coords': cust['coords']}

        st.markdown(f"##### ➕ 案{p_idx} 専用 新規営業所の登録（J社案{p_idx} / T社案{p_idx} 緯度・経度指定）")
        c1, c2, c3, c4 = st.columns([1.2, 1.2, 2.2, 1.4])
        with c1: new_lat_val = st.number_input("緯度 (Latitude)", value=34.816325, format="%.6f", step=0.0001, key=f"shared_off_lat_p{p_idx}")
        with c2: new_lng_val = st.number_input("経度 (Longitude)", value=135.568514, format="%.6f", step=0.0001, key=f"shared_off_lng_p{p_idx}")
        with c3: new_shared_memo = st.text_input("所在地・拠点メモ（任意）", key=f"shared_off_addr_p{p_idx}", placeholder="例: 大阪府茨木市駅前1-1-1")
        with c4:
            st.write(""); st.write("")
            if st.button(f"J社案{p_idx} / T社案{p_idx} を追加", key=f"btn_add_shared_p{p_idx}"):
                coords = (round(float(new_lat_val), 6), round(float(new_lng_val), 6))
                disp_memo = new_shared_memo.strip() or f"緯度:{coords[0]}, 経度:{coords[1]}"
                j_n, t_n = f"J社案{p_idx}", f"T社案{p_idx}"
                st.session_state[f"custom_offices_p{p_idx}"] = [x for x in st.session_state[f"custom_offices_p{p_idx}"] if x['name'] not in [j_n, t_n]]
                st.session_state[f"custom_offices_p{p_idx}"].extend([
                    {'company': 'J社', 'name': j_n, 'address': disp_memo, 'coords': coords},
                    {'company': 'T社', 'name': t_n, 'address': disp_memo, 'coords': coords}
                ])
                st.success(f"案{p_idx} に 「{j_n}」「{t_n}」（緯度: {coords[0]}, 経度: {coords[1]}）を登録しました！")
                st.rerun()
        st.markdown("---")

        curr_p_df = st.session_state[f"table_data_p{p_idx}"]
        recalc_clicked = st.button(f"🔄 案{p_idx} の配達支店変更を反映（実道路ルート再計算）", type="primary", key=f"btn_recalc_p{p_idx}", use_container_width=True)
        edited_p_df = st.data_editor(
            curr_p_df[display_cols],
            column_config={
                "市町村一括担当": st.column_config.SelectboxColumn("市町村一括担当", options=["なし", "J社", "T社"], required=True),
                "市町村一括担当営業所": st.column_config.SelectboxColumn("市町村一括担当営業所", options=all_offices_p + ["-"], required=True),
                "J社個別": st.column_config.SelectboxColumn("J社個別", options=j_offices_p + ["-"], required=True),
                "T社個別": st.column_config.SelectboxColumn("T社個別", options=t_offices_p + ["-"], required=True),
                "J社 距離(km)": st.column_config.NumberColumn("J社 距離 (km)", format="%.1f"),
                "J社 配達重量(kg)": st.column_config.NumberColumn("J社 配達重量 (kg)", format="%d"),
                "J社 トンキロ(t・km)": st.column_config.NumberColumn("J社 トンキロ (t・km)", format="%.2f"),
                "T社 距離(km)": st.column_config.NumberColumn("T社 距離 (km)", format="%.1f"),
                "T社 配達重量(kg)": st.column_config.NumberColumn("T社 配達重量 (kg)", format="%d"),
                "T社 トンキロ(t・km)": st.column_config.NumberColumn("T社 トンキロ (t・km)", format="%.2f"),
            },
            disabled=['市町村コード', '市町村名', 'J社 距離(km)', 'J社 配達重量(kg)', 'J社 トンキロ(t・km)', 'T社 距離(km)', 'T社 配達重量(kg)', 'T社 トンキロ(t・km)'],
            use_container_width=True, hide_index=True, key=f"main_editor_p{p_idx}"
        )

        for idx, r in edited_p_df.iterrows():
            orig = curr_p_df.loc[idx]
            city_name = orig['市町村名']
            b_comp = r['市町村一括担当']
            b_off = normalize_office_name(r['市町村一括担当営業所'])
            j_ind = normalize_office_name(r['J社個別'])
            t_ind = normalize_office_name(r['T社個別'])
            dj, tkj, dt, tkt = compute_distance_and_tonkm(city_name, b_comp, b_off, j_ind, t_ind, orig['J社 配達重量(kg)'], orig['T社 配達重量(kg)'], p_office_info, MUNICIPAL_HALL_COORDS)
            curr_p_df.at[idx, '市町村一括担当'] = b_comp
            curr_p_df.at[idx, '市町村一括担当営業所'] = b_off
            curr_p_df.at[idx, 'J社個別'] = j_ind
            curr_p_df.at[idx, 'T社個別'] = t_ind
            curr_p_df.at[idx, 'J社 距離(km)'] = dj
            curr_p_df.at[idx, 'J社 トンキロ(t・km)'] = tkj
            curr_p_df.at[idx, 'T社 距離(km)'] = dt
            curr_p_df.at[idx, 'T社 トンキロ(t・km)'] = tkt

        st.session_state[f"table_data_p{p_idx}"] = curr_p_df
        if recalc_clicked:
            st.success(f"案{p_idx} の実道路ルート距離およびトンキロを再計算しました！")
            st.rerun()

        cropped_img, used_legend_p = render_osaka_map_and_collect_used_legend(curr_p_df, j_color_map_p, t_color_map_p, bulk_only=False)
        pattern_map_images[p_idx] = cropped_img
        pattern_legend_info[p_idx] = used_legend_p
        cropped_bulk_img, used_bulk_legend_p = render_osaka_map_and_collect_used_legend(curr_p_df, j_color_map_p, t_color_map_p, bulk_only=True)
        pattern_bulk_map_images[p_idx] = cropped_bulk_img

        st.markdown("---")
        st.subheader(f"🗺️ 案{p_idx} 白地図エリアマップ（全体受持）")
        leg_cols = st.columns(3)
        with leg_cols[0]:
            st.write("**🔴 J社 営業所**")
            for off, c in sorted(used_legend_p['J'].items()):
                st.markdown(f'<span style="color:#{c[0]:02x}{c[1]:02x}{c[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:16px; font-weight:bold; vertical-align:middle;">{off}</span>', unsafe_allow_html=True)
        with leg_cols[1]:
            st.write("**🔵 T社 営業所**")
            for off, c in sorted(used_legend_p['T'].items()):
                st.markdown(f'<span style="color:#{c[0]:02x}{c[1]:02x}{c[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:16px; font-weight:bold; vertical-align:middle;">{off}</span>', unsafe_allow_html=True)
        with leg_cols[2]:
            st.write("**🎨 組み合わせ（J社個別 × T社個別）**")
            for mix_lbl, m_rgb in used_legend_p['MIX'].items():
                st.markdown(f'<span style="color:#{m_rgb[0]:02x}{m_rgb[1]:02x}{m_rgb[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:15px; font-weight:bold; vertical-align:middle;">{mix_lbl}</span>', unsafe_allow_html=True)
            if used_legend_p['GRAY']:
                st.markdown('<span style="color:#C8C8C8; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:15px; font-weight:bold; vertical-align:middle;">未割り当て（灰色）</span>', unsafe_allow_html=True)
        if cropped_img is not None:
            _, mc2, _ = st.columns([1, 4, 1])
            with mc2: st.image(cropped_img, width=600)

        st.markdown("---")
        st.subheader(f"🗺️ 案{p_idx} 一括担当エリア限定 白地図マップ（J社・T社一括担当のみ着色）")
        b_cols = st.columns(2)
        with b_cols[0]:
            st.write("**🔴 J社 一括担当営業所**")
            for off, c in sorted(used_bulk_legend_p['J'].items()):
                st.markdown(f'<span style="color:#{c[0]:02x}{c[1]:02x}{c[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:16px; font-weight:bold; vertical-align:middle;">{off}</span>', unsafe_allow_html=True)
        with b_cols[1]:
            st.write("**🔵 T社 一括担当営業所**")
            for off, c in sorted(used_bulk_legend_p['T'].items()):
                st.markdown(f'<span style="color:#{c[0]:02x}{c[1]:02x}{c[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:16px; font-weight:bold; vertical-align:middle;">{off}</span>', unsafe_allow_html=True)
        if cropped_bulk_img is not None:
            _, bmc2, _ = st.columns([1, 4, 1])
            with bmc2: st.image(cropped_bulk_img, width=600)

# 最適解1〜5共通レンダリング関数
def render_optimal_tab_content(opt_res, title_label, subtitle_note, j_new_label, t_new_label):
    st.subheader(title_label)
    st.caption(subtitle_note)
    c1, c2, c3 = st.columns(3)
    with c1:
        c_lat, c_lng = opt_res['cand_coords']
        st.info(f"📍 **新規営業所 設置地 (J社/T社共同):**\n\n**{opt_res['cand_city']}**（{opt_res['cand_address']} / 緯度: {c_lat}, 経度: {c_lng}）")
    with c2:
        st.warning(f"廃止対象営業所:\n- 🔴 **J社 廃止拠点:** {opt_res['j_close']}\n- 🔵 **T社 廃止拠点:** {opt_res['t_close']}")
    with c3:
        opt_tk_tot = opt_res['total_tk']
        diff_opt = CUR_COMB_TK_OWN - opt_tk_tot
        pct_opt = round((diff_opt / CUR_COMB_TK_OWN * 100), 1) if CUR_COMB_TK_OWN > 0 else 0.0
        st.success(f"🏆 **最適化合計トンキロ（委託分除く・実道路ルート）:**\n\n**{opt_tk_tot:,.2f} ton-km**\n\n(現状比 削減: {diff_opt:,.1f} ton-km / {pct_opt:+.1f}%)")

    st.markdown("---")
    st.dataframe(opt_res['df'][display_cols], use_container_width=True, hide_index=True)

    opt_custom = [
        {'company': 'J社', 'name': j_new_label, 'address': opt_res['cand_address'], 'coords': opt_res['cand_coords']},
        {'company': 'T社', 'name': t_new_label, 'address': opt_res['cand_address'], 'coords': opt_res['cand_coords']}
    ]
    j_cmap_o, t_cmap_o, _, _ = generate_office_colors(df_j, df_t, opt_custom)
    opt_map_img, opt_leg_info = render_osaka_map_and_collect_used_legend(opt_res['df'], j_cmap_o, t_cmap_o, bulk_only=False)
    opt_bulk_img, opt_bulk_leg_info = render_osaka_map_and_collect_used_legend(opt_res['df'], j_cmap_o, t_cmap_o, bulk_only=True)

    st.subheader("🗺️ 白地図エリアマップ（全体受持）")
    l_cols = st.columns(3)
    with l_cols[0]:
        st.write("**🔴 J社 営業所**")
        for off, c in sorted(opt_leg_info['J'].items()):
            st.markdown(f'<span style="color:#{c[0]:02x}{c[1]:02x}{c[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:16px; font-weight:bold; vertical-align:middle;">{off}</span>', unsafe_allow_html=True)
    with l_cols[1]:
        st.write("**🔵 T社 営業所**")
        for off, c in sorted(opt_leg_info['T'].items()):
            st.markdown(f'<span style="color:#{c[0]:02x}{c[1]:02x}{c[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:16px; font-weight:bold; vertical-align:middle;">{off}</span>', unsafe_allow_html=True)
    with l_cols[2]:
        st.write("**🎨 組み合わせ（J社個別 × T社個別）**")
        for mix_lbl, m_rgb in opt_leg_info['MIX'].items():
            st.markdown(f'<span style="color:#{m_rgb[0]:02x}{m_rgb[1]:02x}{m_rgb[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:15px; font-weight:bold; vertical-align:middle;">{mix_lbl}</span>', unsafe_allow_html=True)
        if opt_leg_info['GRAY']:
            st.markdown('<span style="color:#C8C8C8; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:15px; font-weight:bold; vertical-align:middle;">未割り当て（灰色）</span>', unsafe_allow_html=True)
    if opt_map_img is not None:
        _, mc2, _ = st.columns([1, 4, 1])
        with mc2: st.image(opt_map_img, width=600)

    st.subheader("🗺️ 一括担当エリア限定 白地図マップ（J社・T社一括担当のみ着色）")
    bl_cols = st.columns(2)
    with bl_cols[0]:
        st.write("**🔴 J社 一括担当営業所**")
        for off, c in sorted(opt_bulk_leg_info['J'].items()):
            st.markdown(f'<span style="color:#{c[0]:02x}{c[1]:02x}{c[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:16px; font-weight:bold; vertical-align:middle;">{off}</span>', unsafe_allow_html=True)
    with bl_cols[1]:
        st.write("**🔵 T社 一括担当営業所**")
        for off, c in sorted(opt_bulk_leg_info['T'].items()):
            st.markdown(f'<span style="color:#{c[0]:02x}{c[1]:02x}{c[2]:02x}; font-size:42px; vertical-align:middle; line-height:1;">■</span> <span style="font-size:16px; font-weight:bold; vertical-align:middle;">{off}</span>', unsafe_allow_html=True)
    if opt_bulk_img is not None:
        _, bmc2, _ = st.columns([1, 4, 1])
        with bmc2: st.image(opt_bulk_img, width=600)
    return opt_map_img, opt_bulk_img, opt_leg_info

with tabs[6]:
    opt_map_image, opt_bulk_map_image, opt_legend_info = render_optimal_tab_content(best_opt_res, "⭐ トンキロ最小化：全体最適解（J社廃止＝京都除外 / T社廃止＝東大阪）", "J社廃止拠点から「京都」を除外し、T社廃止拠点を「東大阪」に固定（委託エリアは変更なし）した最適配置です。", "J社最適", "T社最適")
with tabs[7]:
    opt2_map_image, opt2_bulk_map_image, opt2_legend_info = render_optimal_tab_content(best_opt2_res, "⭐ トンキロ最小化：全体最適解２（新規設置地から「東大阪市」を除外）", "最適解の条件に加え、新規共同拠点の設置候補地から「東大阪市」を除外した最適配置です。", "J社最適2", "T社最適2")
with tabs[8]:
    opt3_map_image, opt3_bulk_map_image, opt3_legend_info = render_optimal_tab_content(best_opt3_res, "⭐ トンキロ最小化：全体最適解３（T社「東大阪」＆ J社「松原」廃止）", "T社廃止拠点を「東大阪」、J社廃止拠点を「松原」に固定した最適配置です。", "J社最適3", "T社最適3")
with tabs[9]:
    opt4_map_image, opt4_bulk_map_image, opt4_legend_info = render_optimal_tab_content(best_opt4_res, "⭐ トンキロ最小化：全体最適解４（T社「東大阪」＆ J社「東大阪」廃止 / 東大阪市除外）", "T社廃止拠点を「東大阪」、J社廃止拠点を「東大阪」に固定し、さらに新規共同拠点の設置候補地から「東大阪市」を除外した最適配置です。", "J社最適4", "T社最適4")
with tabs[10]:
    opt5_map_image, opt5_bulk_map_image, opt5_legend_info = render_optimal_tab_content(best_opt5_res, "⭐ トンキロ最小化：全体最適解５（T社「泉佐野」＆ J社「貝塚」廃止）", "T社廃止拠点を「泉佐野」、J社廃止拠点を「貝塚」に固定した最適配置です。", "J社最適5", "T社最適5")

# 営業所別メトリクス辞書の一括算出
all_scenario_dfs = [
    base_0_df_global,
    st.session_state["table_data_p1"], st.session_state["table_data_p2"],
    st.session_state["table_data_p3"], st.session_state["table_data_p4"],
    best_opt_res['df'], best_opt2_res['df'], best_opt3_res['df'], best_opt4_res['df'], best_opt5_res['df']
]
all_metrics_pairs = [get_office_metrics_dict(d) for d in all_scenario_dfs]
w_maps_all = [pair[0] for pair in all_metrics_pairs]
tk_maps_all = [pair[1] for pair in all_metrics_pairs]

# タブ1: 全体サマリー ＆ 現状 vs 4つの変更案 ＋ 最適解1〜5 比較
with tabs[0]:
    st.subheader("📈 会社毎の「現状」vs「4つの変更案（案1〜案4）」vs「最適解1〜5」一括比較サマリー")
    st.caption("※ 実道路ルート距離に基づき算出しています。トンキロの合計は外部委託（委託）分を除外した自社営業所のみの合計値です。")

    summary_rows = list(cur_base_stats_global)
    for p_idx in [1, 2, 3, 4]:
        summary_rows.extend(calc_company_stats_excluding_subcontract(st.session_state[f"table_data_p{p_idx}"], f'案{p_idx}', CUR_J_TK_OWN, CUR_T_TK_OWN))
    for lbl, res_o in [('最適解', best_opt_res), ('最適解２', best_opt2_res), ('最適解３', best_opt3_res), ('最適解４', best_opt4_res), ('最適解５', best_opt5_res)]:
        summary_rows.extend(calc_company_stats_excluding_subcontract(res_o['df'], lbl, CUR_J_TK_OWN, CUR_T_TK_OWN))
    summary_df = pd.DataFrame(summary_rows)

    comb_summary_rows = [{'パターン': '現状（基本）', 'J社_トンキロ': round(CUR_J_TK_OWN, 2), 'T社_トンキロ': round(CUR_T_TK_OWN, 2), '合計_トンキロ': round(CUR_COMB_TK_OWN, 2), '合計_削減量': 0.0, '合計_削減率(%)': 0.0}]
    for pat_label in ['案1', '案2', '案3', '案4', '最適解', '最適解２', '最適解３', '最適解４', '最適解５']:
        j_tk_p = summary_df[(summary_df['パターン'] == pat_label) & (summary_df['会社'] == 'J社')].iloc[0]['トンキロ']
        t_tk_p = summary_df[(summary_df['パターン'] == pat_label) & (summary_df['会社'] == 'T社')].iloc[0]['トンキロ']
        comb_tk_p = j_tk_p + t_tk_p
        comb_diff = CUR_COMB_TK_OWN - comb_tk_p
        comb_pct = round((comb_diff / CUR_COMB_TK_OWN * 100), 1) if CUR_COMB_TK_OWN > 0 else 0.0
        comb_summary_rows.append({'パターン': pat_label, 'J社_トンキロ': j_tk_p, 'T社_トンキロ': t_tk_p, '合計_トンキロ': round(comb_tk_p, 2), '合計_削減量': round(comb_diff, 2), '合計_削減率(%)': comb_pct})
    comb_summary_df = pd.DataFrame(comb_summary_rows)

    # Excelファイル生成（①M列合計トンキロ、②N列現状との差異、③変更セル黄色・赤文字、④⑤営業所別集計の総合計＆差異）
    excel_full_bytes = io.BytesIO()
    with pd.ExcelWriter(excel_full_bytes, engine='openpyxl') as writer:
        all_cust_rows = []
        for p_i in [1, 2, 3, 4]:
            for c_item in st.session_state[f"custom_offices_p{p_i}"]:
                all_cust_rows.append({'対象パターン': f'案{p_i}', '担当会社': c_item['company'], '新規営業所名': c_item['name'], '緯度': c_item['coords'][0], '経度': c_item['coords'][1], '所在地住所': c_item['address']})
        for pat_n, j_n, t_n, res_obj in [('最適解', 'J社最適', 'T社最適', best_opt_res), ('最適解２', 'J社最適2', 'T社最適2', best_opt2_res), ('最適解３', 'J社最適3', 'T社最適3', best_opt3_res), ('最適解４', 'J社最適4', 'T社最適4', best_opt4_res), ('最適解５', 'J社最適5', 'T社最適5', best_opt5_res)]:
            o_lat, o_lng = res_obj['cand_coords']
            all_cust_rows.append({'対象パターン': pat_n, '担当会社': 'J社', '新規営業所名': j_n, '緯度': o_lat, '経度': o_lng, '所在地住所': res_obj['cand_address']})
            all_cust_rows.append({'対象パターン': pat_n, '担当会社': 'T社', '新規営業所名': t_n, '緯度': o_lat, '経度': o_lng, '所在地住所': res_obj['cand_address']})
        pd.DataFrame(all_cust_rows).to_excel(writer, sheet_name='新規営業所一覧', index=False)

        base_0_df_global[display_cols].to_excel(writer, sheet_name='現状', index=False)
        for p_i in [1, 2, 3, 4]:
            st.session_state[f"table_data_p{p_i}"][display_cols].to_excel(writer, sheet_name=f'案{p_i}', index=False)
        for s_name, res_o in [('最適解', best_opt_res), ('最適解２', best_opt2_res), ('最適解３', best_opt3_res), ('最適解４', best_opt4_res), ('最適解５', best_opt5_res)]:
            res_o['df'][display_cols].to_excel(writer, sheet_name=s_name, index=False)

        wb = writer.book
        hdr_font = Font(name='BIZ UDPゴシック', size=11, bold=False, color='FFFFFF')
        hdr_fill = PatternFill(start_color='C00000', end_color='C00000', fill_type='solid')
        data_font = Font(name='BIZ UDPゴシック', size=11, bold=False)
        bold_data_font = Font(name='BIZ UDPゴシック', size=11, bold=True)
        yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
        red_font = Font(name='BIZ UDPゴシック', size=11, bold=True, color='FF0000')
        tot_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
        diff_fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
        border_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

        baseline_assign = {
            str(r['市町村名']).strip(): {
                3: str(r['市町村一括担当']).strip(),
                4: normalize_office_name(r['市町村一括担当営業所']),
                5: normalize_office_name(r['J社個別']),
                6: normalize_office_name(r['T社個別']),
            }
            for _, r in base_0_df_global.iterrows()
        }

        for s_name in ['新規営業所一覧', '現状', '案1', '案2', '案3', '案4', '最適解', '最適解２', '最適解３', '最適解４', '最適解５']:
            ws = wb[s_name]
            ws.views.sheetView[0].showGridLines = True
            for cell in ws[1]:
                cell.font, cell.fill, cell.alignment, cell.border = hdr_font, hdr_fill, Alignment(horizontal='center', vertical='center'), border_thin
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.font, cell.border = data_font, border_thin

        # ① M列「合計トンキロ(t・km)」＆ ② N列「現状との差異(t・km)」
        for s_m in ['現状', '案1', '案2', '案3', '案4']:
            ws_m = wb[s_m]
            c_m1 = ws_m.cell(row=1, column=13, value="合計トンキロ(t・km)")
            c_m1.font, c_m1.fill, c_m1.alignment, c_m1.border = hdr_font, hdr_fill, Alignment(horizontal='center', vertical='center'), border_thin
            ws_m.column_dimensions['M'].width = 21.0
            for r_i in range(2, ws_m.max_row + 1):
                cm = ws_m.cell(row=r_i, column=13, value=f"=I{r_i}+L{r_i}")
                cm.font, cm.border, cm.number_format = data_font, border_thin, '#,##0.00'
            if s_m != '現状':
                c_n1 = ws_m.cell(row=1, column=14, value="現状との差異(t・km)")
                c_n1.font, c_n1.fill, c_n1.alignment, c_n1.border = hdr_font, hdr_fill, Alignment(horizontal='center', vertical='center'), border_thin
                ws_m.column_dimensions['N'].width = 21.5
                for r_i in range(2, ws_m.max_row + 1):
                    cn = ws_m.cell(row=r_i, column=14, value=f"=M{r_i}-