# app.py
# 基督教聖約教會堅樂小學 - 陸運會行政自動化、成績計算、唯讀看板與全雲端同步系統 (旗艦完整版)
import streamlit as st
import pandas as pd
import numpy as np
import json
import os
import unicodedata
import requests
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

st.set_page_config(page_title="堅樂小學陸運會平台", layout="wide")

DEFAULT_GAS_API_URL = "https://script.google.com/macros/s/AKfycbwC5pWHuI4cw9_hDIMu2f1hhiXQ0sudZwYE210zYP_08bSq5ySWyLffcjUiM5Phd0JvLw/exec"

CONFIG_PATH = "quota_config.json"
QUOTA_MATRIX_PATH = "quota_matrix.json"
STUDENTS_FILE = "saved_students.xlsx"
RESULTS_FILE = "tournament_results.json"
EVENTS_CONFIG_PATH = "custom_events.json"
EVENTS_SCHEMA_VERSION = "v2_78events_no_rope_200m_with_p1p3_relay"
REG_DATA_DIR = "registrations_data"
SCHEDULES_DIR = "schedules_data"

os.makedirs(REG_DATA_DIR, exist_ok=True)
os.makedirs(SCHEDULES_DIR, exist_ok=True)

ZH_TO_NUM = {"一": "1", "二": "2", "三": "3", "四": "4", "五": "5", "六": "6"}
NUM_TO_ZH = {1: "一", 2: "二", 3: "三", 4: "四", 5: "五", 6: "六"}

def get_grade_digit(text):
    if not text: return "1"
    first = str(text).strip()[0]
    return ZH_TO_NUM.get(first, first if first.isdigit() else "1")

def normalize_gender(val):
    if pd.isna(val):
        return ""
    s = str(val).strip().upper()
    if s in ["男", "M", "MALE", "B", "BOY", "BOYS", "男性", "男子"]:
        return "男"
    if s in ["女", "F", "FEMALE", "G", "GIRL", "GIRLS", "女性", "女子"]:
        return "女"
    if "男" in s:
        return "男"
    if "女" in s:
        return "女"
    return s

def normalize_students_df(df):
    if df is None or df.empty:
        return df
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    for col in ["班別", "姓名", "性別"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str).str.strip()
    if "班別" in df.columns and "姓名" in df.columns:
        df = df[(df["班別"] != "") & (df["姓名"] != "")].copy()
    if "班別" in df.columns:
        df["班別"] = df["班別"].str.upper()
    if "學號" in df.columns:
        s_id = df["學號"].fillna("").astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
        if len(s_id) > 0 and s_id.str.fullmatch(r"\d+").all() and not s_id.str.startswith("0").any():
            df["學號"] = s_id.astype(int)
        else:
            df["學號"] = s_id
    if "性別" in df.columns:
        df["性別"] = df["性別"].apply(normalize_gender)
    return df.reset_index(drop=True)

FINAL_SEED_LANES = [3, 4, 5, 6, 7, 2, 1, 8]
POINT_SYSTEM = {1: 9, 2: 7, 3: 6, 4: 5, 5: 4, 6: 3, 7: 2, 8: 1}

# =====================================================================
# 項目動態自訂資料庫與自動配號核心 (78場次修訂版)
# =====================================================================
DEFAULT_EVENTS = [
    # 一年級 (4項個人 + 4x25M接力)
    {"id": "ev_101", "grade": 1, "name": "40米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 101, "final_id": 361},
    {"id": "ev_102", "grade": 1, "name": "40米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 102, "final_id": 362},
    {"id": "ev_107", "grade": 1, "name": "60米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 107, "final_id": 367},
    {"id": "ev_108", "grade": 1, "name": "60米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 108, "final_id": 368},
    {"id": "ev_229", "grade": 1, "name": "擲木球", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 229},
    {"id": "ev_230", "grade": 1, "name": "擲木球", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 230},
    {"id": "ev_241", "grade": 1, "name": "立定跳遠", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 241},
    {"id": "ev_242", "grade": 1, "name": "立定跳遠", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 242},
    {"id": "ev_482", "grade": 1, "name": "4×25米接力跑", "category": "接力賽", "gender": "混合", "format": "直接決賽", "heat_id": None, "final_id": 482},

    # 二年級 (4項個人 + 4x25M接力)
    {"id": "ev_103", "grade": 2, "name": "40米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 103, "final_id": 363},
    {"id": "ev_104", "grade": 2, "name": "40米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 104, "final_id": 364},
    {"id": "ev_109", "grade": 2, "name": "60米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 109, "final_id": 369},
    {"id": "ev_110", "grade": 2, "name": "60米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 110, "final_id": 370},
    {"id": "ev_231", "grade": 2, "name": "擲木球", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 231},
    {"id": "ev_232", "grade": 2, "name": "擲木球", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 232},
    {"id": "ev_243", "grade": 2, "name": "立定跳遠", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 243},
    {"id": "ev_244", "grade": 2, "name": "立定跳遠", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 244},
    {"id": "ev_483", "grade": 2, "name": "4×25米接力跑", "category": "接力賽", "gender": "混合", "format": "直接決賽", "heat_id": None, "final_id": 483},

    # 三年級 (4項個人 + 4x25M接力)
    {"id": "ev_105", "grade": 3, "name": "40米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 105, "final_id": 365},
    {"id": "ev_106", "grade": 3, "name": "40米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 106, "final_id": 366},
    {"id": "ev_111", "grade": 3, "name": "60米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 111, "final_id": 371},
    {"id": "ev_112", "grade": 3, "name": "60米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 112, "final_id": 372},
    {"id": "ev_233", "grade": 3, "name": "擲木球", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 233},
    {"id": "ev_234", "grade": 3, "name": "擲木球", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 234},
    {"id": "ev_245", "grade": 3, "name": "立定跳遠", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 245},
    {"id": "ev_246", "grade": 3, "name": "立定跳遠", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 246},
    {"id": "ev_484", "grade": 3, "name": "4×25米接力跑", "category": "接力賽", "gender": "混合", "format": "直接決賽", "heat_id": None, "final_id": 484},

    # 四年級 (4項個人 + 4x100M接力)
    {"id": "ev_113", "grade": 4, "name": "60米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 113, "final_id": 373},
    {"id": "ev_114", "grade": 4, "name": "60米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 114, "final_id": 374},
    {"id": "ev_119", "grade": 4, "name": "100米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 119, "final_id": 379},
    {"id": "ev_120", "grade": 4, "name": "100米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 120, "final_id": 380},
    {"id": "ev_235", "grade": 4, "name": "擲壘球", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 235},
    {"id": "ev_236", "grade": 4, "name": "擲壘球", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 236},
    {"id": "ev_247", "grade": 4, "name": "助跑跳遠", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 247},
    {"id": "ev_248", "grade": 4, "name": "助跑跳遠", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 248},
    {"id": "ev_485", "grade": 4, "name": "4×100米接力跑", "category": "接力賽", "gender": "混合", "format": "直接決賽", "heat_id": None, "final_id": 485},

    # 五年級 (4項個人 + 4x100M接力)
    {"id": "ev_115", "grade": 5, "name": "60米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 115, "final_id": 375},
    {"id": "ev_116", "grade": 5, "name": "60米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 116, "final_id": 376},
    {"id": "ev_121", "grade": 5, "name": "100米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 121, "final_id": 381},
    {"id": "ev_122", "grade": 5, "name": "100米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 122, "final_id": 382},
    {"id": "ev_237", "grade": 5, "name": "擲壘球", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 237},
    {"id": "ev_238", "grade": 5, "name": "擲壘球", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 238},
    {"id": "ev_249", "grade": 5, "name": "助跑跳遠", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 249},
    {"id": "ev_250", "grade": 5, "name": "助跑跳遠", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 250},
    {"id": "ev_486", "grade": 5, "name": "4×100米接力跑", "category": "接力賽", "gender": "混合", "format": "直接決賽", "heat_id": None, "final_id": 486},

    # 六年級 (4項個人 + 4x100M接力)
    {"id": "ev_117", "grade": 6, "name": "60米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 117, "final_id": 377},
    {"id": "ev_118", "grade": 6, "name": "60米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 118, "final_id": 378},
    {"id": "ev_123", "grade": 6, "name": "100米跑", "category": "徑賽", "gender": "男", "format": "初賽->決賽", "heat_id": 123, "final_id": 383},
    {"id": "ev_124", "grade": 6, "name": "100米跑", "category": "徑賽", "gender": "女", "format": "初賽->決賽", "heat_id": 124, "final_id": 384},
    {"id": "ev_239", "grade": 6, "name": "擲壘球", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 239},
    {"id": "ev_240", "grade": 6, "name": "擲壘球", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 240},
    {"id": "ev_251", "grade": 6, "name": "助跑跳遠", "category": "田賽", "gender": "男", "format": "直接決賽", "heat_id": None, "final_id": 251},
    {"id": "ev_252", "grade": 6, "name": "助跑跳遠", "category": "田賽", "gender": "女", "format": "直接決賽", "heat_id": None, "final_id": 252},
    {"id": "ev_487", "grade": 6, "name": "4×100米接力跑", "category": "接力賽", "gender": "混合", "format": "直接決賽", "heat_id": None, "final_id": 487},
]

# =====================================================================
# 全量雲端雙向同步引擎 (確保配額、名冊、報名、排線與成績永不因重啟遺失)
# =====================================================================
def get_config():
    cfg = {
        "school_name": "基督教聖約教會堅樂小學",
        "session_title": "第二十四屆",
        "relay_min_boys": 1,
        "relay_min_girls": 1,
        "gas_api_url": DEFAULT_GAS_API_URL
    }
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                cfg.update(loaded)
        except Exception:
            pass
    if not str(cfg.get("gas_api_url", "")).strip():
        cfg["gas_api_url"] = DEFAULT_GAS_API_URL
    return cfg

def save_config(cfg):
    if not str(cfg.get("gas_api_url", "")).strip():
        cfg["gas_api_url"] = DEFAULT_GAS_API_URL
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

def _read_local_json(path, default_val):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f: return json.load(f)
        except Exception: pass
    return default_val

def push_full_state_to_cloud(show_error=True):
    cfg = get_config()
    gas_url = cfg.get("gas_api_url", "").strip()
    if not gas_url:
        return False

    t_res = _read_local_json(RESULTS_FILE, {"results": [], "absences": [], "qualifiers": {}})
    quotas = _read_local_json(QUOTA_MATRIX_PATH, {})
    ev_raw = _read_local_json(EVENTS_CONFIG_PATH, {"version": EVENTS_SCHEMA_VERSION, "events": list(DEFAULT_EVENTS)})

    regs_map = {}
    relays_map = {}
    if os.path.exists(REG_DATA_DIR):
        for fn in os.listdir(REG_DATA_DIR):
            fp = os.path.join(REG_DATA_DIR, fn)
            if fn.startswith("reg_") and fn.endswith(".json"):
                c_nm = fn[4:-5]
                regs_map[c_nm] = _read_local_json(fp, [])
            elif fn.startswith("relay_") and fn.endswith(".json"):
                c_nm = fn[6:-5]
                relays_map[c_nm] = _read_local_json(fp, {})

    sch_map = {}
    if os.path.exists(SCHEDULES_DIR):
        for fn in os.listdir(SCHEDULES_DIR):
            if fn.startswith("sch_") and fn.endswith(".json"):
                eid_str = fn[4:-5]
                sch_map[eid_str] = _read_local_json(os.path.join(SCHEDULES_DIR, fn), [])

    students_records = []
    if "df_students" in st.session_state and st.session_state["df_students"] is not None:
        students_records = normalize_students_df(st.session_state["df_students"]).fillna("").to_dict(orient="records")
    elif os.path.exists(STUDENTS_FILE):
        try:
            students_records = normalize_students_df(pd.read_excel(STUDENTS_FILE)).fillna("").to_dict(orient="records")
        except Exception:
            pass

    full_payload = {
        "app_config": {
            "school_name": cfg.get("school_name", "基督教聖約教會堅樂小學"),
            "session_title": cfg.get("session_title", "第二十四屆"),
            "relay_min_boys": cfg.get("relay_min_boys", 1),
            "relay_min_girls": cfg.get("relay_min_girls", 1)
        },
        "results": t_res.get("results", []),
        "absences": t_res.get("absences", []),
        "qualifiers": t_res.get("qualifiers", {}),
        "quota_matrix": quotas,
        "custom_events_payload": ev_raw,
        "registrations_map": regs_map,
        "relays_map": relays_map,
        "schedules_map": sch_map,
        "students_records": students_records
    }

    try:
        resp = requests.post(gas_url, json=full_payload, timeout=15)
        if resp.status_code == 200:
            body = resp.text.strip()
            if body.startswith("{") or body.startswith("["):
                try:
                    parsed = json.loads(body)
                    if isinstance(parsed, dict) and parsed.get("status") == "error":
                        if show_error:
                            st.error(f"⚠️ Google Apps Script 寫入錯誤：{parsed.get('message', '未知錯誤')}")
                        return False
                except Exception:
                    pass
                return True
            if show_error:
                st.error("⚠️ Google Apps Script 未回傳 JSON（請檢查 GAS 部署權限是否設為「所有人」，或腳本是否執行錯誤）。")
            return False
        if show_error:
            st.warning(f"⚠️ 雲端同步回應狀態異常 ({resp.status_code})，資料已先存於本機。")
    except Exception as e:
        if show_error:
            st.warning(f"⚠️ 雲端即時同步暫未成功（本機已保存）: {e}")
    return False

def pull_full_state_from_cloud(force=False):
    cfg = get_config()
    gas_url = cfg.get("gas_api_url", "").strip()
    if not gas_url:
        return False
    if not force and st.session_state.get("cloud_boot_pulled", False):
        return True

    try:
        res = requests.get(gas_url, timeout=12)
        if res.status_code == 200:
            body = res.text.strip()
            if not (body.startswith("{") or body.startswith("[")):
                st.session_state["cloud_boot_pulled"] = True
                return False

            data = json.loads(body)
            if isinstance(data, dict) and data.get("status") != "error":
                # 0. 基本抬頭設定
                app_cfg = data.get("app_config")
                if isinstance(app_cfg, dict):
                    merged_cfg = get_config()
                    for k in ["school_name", "session_title", "relay_min_boys", "relay_min_girls"]:
                        if k in app_cfg:
                            merged_cfg[k] = app_cfg[k]
                    save_config(merged_cfg)

                # 1. 比賽成績與晉級名單
                if "results" in data:
                    t_obj = {
                        "results": data.get("results", []),
                        "absences": data.get("absences", []),
                        "qualifiers": data.get("qualifiers", {})
                    }
                    with open(RESULTS_FILE, "w", encoding="utf-8") as f:
                        json.dump(t_obj, f, ensure_ascii=False, indent=2)

                # 2. 各班項目配額 (防止重啟後變回2人)
                if isinstance(data.get("quota_matrix"), dict) and data["quota_matrix"]:
                    with open(QUOTA_MATRIX_PATH, "w", encoding="utf-8") as f:
                        json.dump(data["quota_matrix"], f, ensure_ascii=False, indent=2)

                # 3. 自訂項目列表
                ev_p = data.get("custom_events_payload")
                if isinstance(ev_p, dict) and ev_p.get("version") == EVENTS_SCHEMA_VERSION:
                    with open(EVENTS_CONFIG_PATH, "w", encoding="utf-8") as f:
                        json.dump(ev_p, f, ensure_ascii=False, indent=2)

                # 4. 學生名冊
                stu_recs = data.get("students_records")
                if isinstance(stu_recs, list) and len(stu_recs) > 0:
                    df_cloud_stu = normalize_students_df(pd.DataFrame(stu_recs))
                    df_cloud_stu.to_excel(STUDENTS_FILE, index=False)
                    st.session_state["df_students"] = df_cloud_stu

                # 5. 各班個人報名
                regs_m = data.get("registrations_map")
                if isinstance(regs_m, dict):
                    for c_nm, recs in regs_m.items():
                        with open(os.path.join(REG_DATA_DIR, f"reg_{c_nm}.json"), "w", encoding="utf-8") as f:
                            json.dump(recs, f, ensure_ascii=False, indent=2)

                # 6. 各班接力報名
                relays_m = data.get("relays_map")
                if isinstance(relays_m, dict):
                    for c_nm, r_dict in relays_m.items():
                        with open(os.path.join(REG_DATA_DIR, f"relay_{c_nm}.json"), "w", encoding="utf-8") as f:
                            json.dump(r_dict, f, ensure_ascii=False, indent=2)

                # 7. 排線、出場次序與田賽原始試跳紀錄
                sch_m = data.get("schedules_map")
                if isinstance(sch_m, dict):
                    for eid_str, s_recs in sch_m.items():
                        with open(os.path.join(SCHEDULES_DIR, f"sch_{eid_str}.json"), "w", encoding="utf-8") as f:
                            json.dump(s_recs, f, ensure_ascii=False, indent=2)

                st.session_state["cloud_boot_pulled"] = True
                return True
    except Exception:
        pass
    st.session_state["cloud_boot_pulled"] = True
    return False

def load_events_config():
    if os.path.exists(EVENTS_CONFIG_PATH):
        try:
            with open(EVENTS_CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and data.get("version") == EVENTS_SCHEMA_VERSION:
                return data.get("events", list(DEFAULT_EVENTS))
        except Exception:
            pass
    payload = {"version": EVENTS_SCHEMA_VERSION, "events": list(DEFAULT_EVENTS)}
    with open(EVENTS_CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    return list(DEFAULT_EVENTS)

def save_events_config(events_list):
    payload = {
        "version": EVENTS_SCHEMA_VERSION,
        "events": events_list
    }
    with open(EVENTS_CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    return push_full_state_to_cloud()

def allocate_event_ids(category, format_choice, current_events, exclude_ev_id=None):
    used_ids = set()
    for ev in current_events:
        if ev.get("id") == exclude_ev_id: continue
        if ev.get("heat_id"): used_ids.add(int(ev["heat_id"]))
        if ev.get("final_id"): used_ids.add(int(ev["final_id"]))

    if category == "接力賽":
        cand = 482
        while cand in used_ids: cand += 1
        return None, cand

    elif category == "田賽":
        cand = 229
        while cand in used_ids: cand += 1
        return None, cand

    else: # 徑賽
        if format_choice == "直接決賽":
            cand = 201
            while cand in used_ids: cand += 1
            return None, cand
        else: # 初賽->決賽
            h_cand = 101
            while h_cand in used_ids: h_cand += 1
            f_cand = h_cand + 260
            if f_cand in used_ids:
                f_cand = 361
                while f_cand in used_ids: f_cand += 1
            return h_cand, f_cand

def build_runtime_registry():
    events_list = load_events_config()
    grade_events_map = {g: [] for g in range(1, 7)}
    master_events_dict = {}
    event_meta_dict = {}

    for ev in events_list:
        g = int(ev["grade"])
        name = ev["name"]
        gender = ev["gender"]
        cat = ev["category"]
        fmt = ev["format"]
        g_zh = NUM_TO_ZH.get(g, str(g))

        if cat != "接力賽":
            if name not in grade_events_map[g]:
                grade_events_map[g].append(name)

        if cat == "接力賽":
            fid = int(ev["final_id"])
            title = f"{g_zh}年級{name}" if not name.startswith(f"{g_zh}年級") else name
            master_events_dict[fid] = title
            event_meta_dict[fid] = {"type": "relay", "stage": "final", "grade": g, "gender": gender, "item_name": name, "ev_id": ev["id"]}
        elif cat == "田賽":
            fid = int(ev["final_id"])
            title = f"{g_zh}年級{gender}子{name}"
            master_events_dict[fid] = title
            event_meta_dict[fid] = {"type": "field", "stage": "final", "grade": g, "gender": gender, "item_name": name, "ev_id": ev["id"]}
        elif cat == "徑賽":
            if fmt == "初賽->決賽":
                hid = int(ev["heat_id"]) if ev.get("heat_id") else None
                fid = int(ev["final_id"]) if ev.get("final_id") else None
                if hid:
                    h_title = f"{g_zh}年級{gender}子{name}"
                    master_events_dict[hid] = h_title
                    event_meta_dict[hid] = {"type": "track", "stage": "heat", "final_target_id": fid, "grade": g, "gender": gender, "item_name": name, "ev_id": ev["id"]}
                if fid:
                    f_title = f"{g_zh}年級{gender}子{name}(決賽)"
                    master_events_dict[fid] = f_title
                    event_meta_dict[fid] = {"type": "track", "stage": "final", "heat_source_id": hid, "grade": g, "gender": gender, "item_name": name, "ev_id": ev["id"]}
            else:
                fid = int(ev["final_id"])
                title = f"{g_zh}年級{gender}子{name}"
                master_events_dict[fid] = title
                event_meta_dict[fid] = {"type": "track", "stage": "final", "grade": g, "gender": gender, "item_name": name, "ev_id": ev["id"]}

    return grade_events_map, master_events_dict, event_meta_dict

# 啟動時先從 Google Drive 同步還原所有狀態
pull_full_state_from_cloud(force=False)
GRADE_EVENTS_MAP, MASTER_EVENTS, EVENT_META = build_runtime_registry()

def get_ordered_grade_events(grade):
    g_map, _, _ = build_runtime_registry()
    default_fallback = ["40米跑", "60米跑", "擲木球", "立定跳遠"] if grade in [1, 2, 3] else ["60米跑", "100米跑", "擲壘球", "助跑跳遠"]
    return g_map.get(grade, default_fallback)

def get_grade_relay_info(grade):
    _, _, meta_dict = build_runtime_registry()
    for eid, meta in sorted(meta_dict.items()):
        if meta.get("type") == "relay" and int(meta.get("grade", 0)) == int(grade):
            return eid, meta.get("item_name", "4×25米接力跑" if grade in [1, 2, 3] else "4×100米接力跑")
    return 481 + int(grade), ("4×25米接力跑" if grade in [1, 2, 3] else "4×100米接力跑")

def get_short_event_name(ev_name):
    return ev_name.replace("米跑", "M").replace("米", "M")

# =====================================================================
# 內建 Word 排版輔助引擎
# =====================================================================
def set_cell_background(cell, hex_color):
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shd)

def set_cell_padding(cell, top=40, bottom=40, left=45, right=45):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
        node = OxmlElement(m)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def add_clean_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        f'  <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        f'  <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="A6ACAF"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="A6ACAF"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def make_table_cant_split(table):
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

# ---------------------------------------------------------------------
# 1. 班級選拔紙本報名表格 (嚴格單頁 A4 緊湊壓縮版 - 全校 P1-P6 皆含接力區)
# ---------------------------------------------------------------------
def build_class_blank_registration_doc(classes_to_export, school_name, session_title, output_filename):
    doc = Document()
    for section in doc.sections:
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        section.top_margin = Inches(0.3)
        section.bottom_margin = Inches(0.3)
        section.left_margin = Inches(0.35)
        section.right_margin = Inches(0.35)

    sess = session_title if ("屆" in session_title or "年度" in session_title) else f"第{session_title}屆"
    df_stu = st.session_state.get("df_students", None)
    if df_stu is None: return

    quotas = get_quota_matrix()
    total_classes = len(classes_to_export)

    for c_idx, c_name in enumerate(classes_to_export):
        c_students = df_stu[df_stu["班別"] == c_name].sort_values(by="學號")
        grade = int(c_name[0]) if c_name[0].isdigit() else 1
        ev_list = get_ordered_grade_events(grade)
        n_ev = len(ev_list)
        relay_eid, relay_item_name = get_grade_relay_info(grade)

        saved_reg = load_class_reg(c_name)
        reg_map = {str(r["學號"]): r["項目"] for r in saved_reg}

        p_t = doc.add_paragraph()
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t.paragraph_format.space_before = Pt(0)
        p_t.paragraph_format.space_after = Pt(1)
        p_t.paragraph_format.line_spacing = 1.0

        r1 = p_t.add_run(f"{school_name}  {sess}陸運會 【{c_name}】學生選拔報名登記表")
        r1.font.bold = True
        r1.font.size = Pt(13.5)
        r1.font.color.rgb = RGBColor(0, 51, 102)

        p_qbox = doc.add_paragraph()
        p_qbox.paragraph_format.space_before = Pt(0)
        p_qbox.paragraph_format.space_after = Pt(2)
        p_qbox.paragraph_format.line_spacing = 1.0
        p_qbox.paragraph_format.keep_with_next = True

        b_quota_items = [f"{get_short_event_name(ev)}:{quotas.get(f'{c_name}_男_{ev}', 2)}" for ev in ev_list]
        g_quota_items = [f"{get_short_event_name(ev)}:{quotas.get(f'{c_name}_女_{ev}', 2)}" for ev in ev_list]

        r_qh = p_qbox.add_run("📢 【本班項目限額】（每生限報 1 項個人賽，請依額選拔）：\n")
        r_qh.bold = True
        r_qh.font.size = Pt(8)
        r_qh.font.color.rgb = RGBColor(180, 40, 40)

        r_bg = p_qbox.add_run(f"👦 男子限額：{' ｜ '.join(b_quota_items)}    👧 女子限額：{' ｜ '.join(g_quota_items)}")
        r_bg.font.size = Pt(7.5)
        r_bg.bold = True

        col_count = 3 + n_ev * 2
        total_rows = len(c_students) + 2
        table = doc.add_table(rows=total_rows, cols=col_count)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        add_clean_borders(table)
        make_table_cant_split(table)

        remain_w = max(3.0, 7.57 - 1.77)
        ev_w = round(remain_w / max(1, n_ev * 2), 2)
        col_widths = [0.42, 0.95, 0.4] + [ev_w] * (n_ev * 2)

        for row in table.rows:
            for j, w in enumerate(col_widths):
                if j < len(row.cells): row.cells[j].width = Inches(w)

        c_sid = table.cell(0, 0)
        c_sid.merge(table.cell(1, 0))
        c_sid.text = "學號"
        p = c_sid.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.runs[0].font.bold = True
        p.runs[0].font.size = Pt(8)
        c_sid.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_padding(c_sid, top=12, bottom=12, left=5, right=5)

        c_name_cell = table.cell(0, 1)
        c_name_cell.merge(table.cell(1, 1))
        c_name_cell.text = "中文姓名"
        p = c_name_cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.runs[0].font.bold = True
        p.runs[0].font.size = Pt(8)
        c_name_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_padding(c_name_cell, top=12, bottom=12, left=5, right=5)

        c_gen = table.cell(0, 2)
        c_gen.merge(table.cell(1, 2))
        c_gen.text = "性別"
        p = c_gen.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.runs[0].font.bold = True
        p.runs[0].font.size = Pt(8)
        c_gen.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_padding(c_gen, top=12, bottom=12, left=5, right=5)

        c_b_head = table.cell(0, 3).merge(table.cell(0, 3 + n_ev - 1))
        c_b_head.text = "男   子   組"
        p = c_b_head.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.runs[0].font.bold = True
        p.runs[0].font.size = Pt(8.5)
        c_b_head.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_padding(c_b_head, top=12, bottom=12, left=5, right=5)

        c_g_head = table.cell(0, 3 + n_ev).merge(table.cell(0, col_count - 1))
        c_g_head.text = "女   子   組"
        p = c_g_head.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.runs[0].font.bold = True
        p.runs[0].font.size = Pt(8.5)
        c_g_head.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_padding(c_g_head, top=12, bottom=12, left=5, right=5)

        for k, ev in enumerate(ev_list):
            s_ev = get_short_event_name(ev)
            b_quota = quotas.get(f"{c_name}_男_{ev}", 2)
            g_quota = quotas.get(f"{c_name}_女_{ev}", 2)

            c_bk = table.cell(1, 3 + k)
            c_bk.text = f"{s_ev}\n(限{b_quota})"
            p = c_bk.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            p.runs[0].font.bold = True
            p.runs[0].font.size = Pt(7)
            c_bk.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_padding(c_bk, top=10, bottom=10, left=3, right=3)

            c_gk = table.cell(1, 3 + n_ev + k)
            c_gk.text = f"{s_ev}\n(限{g_quota})"
            p = c_gk.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            p.runs[0].font.bold = True
            p.runs[0].font.size = Pt(7)
            c_gk.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_padding(c_gk, top=10, bottom=10, left=3, right=3)

        for i, (_, s) in enumerate(c_students.iterrows()):
            r_idx = i + 2
            sid = str(s["學號"])
            sname = str(s["姓名"])
            sgender = normalize_gender(s["性別"])

            is_boy = (sgender == "男")
            gender_code = "M" if is_boy else "F"
            chosen_item = reg_map.get(sid, "")

            c_s = table.cell(r_idx, 0)
            c_s.text = sid
            c_s.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            c_s.paragraphs[0].runs[0].font.size = Pt(7.5)
            set_cell_padding(c_s, top=8, bottom=8, left=5, right=5)

            c_n = table.cell(r_idx, 1)
            c_n.text = sname
            c_n.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            c_n.paragraphs[0].runs[0].font.size = Pt(7.5)
            set_cell_padding(c_n, top=8, bottom=8, left=5, right=5)

            c_g = table.cell(r_idx, 2)
            c_g.text = gender_code
            c_g.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            c_g.paragraphs[0].runs[0].font.size = Pt(7.5)
            set_cell_padding(c_g, top=8, bottom=8, left=5, right=5)

            for k, ev in enumerate(ev_list):
                col_b_idx = 3 + k
                col_g_idx = 3 + n_ev + k

                c_target_b = table.cell(r_idx, col_b_idx)
                c_target_g = table.cell(r_idx, col_g_idx)
                set_cell_padding(c_target_b, top=8, bottom=8, left=3, right=3)
                set_cell_padding(c_target_g, top=8, bottom=8, left=3, right=3)

                if is_boy:
                    c_target_b.text = "✔" if (chosen_item == ev) else ""
                    p = c_target_b.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if p.runs:
                        p.runs[0].font.bold = True
                        p.runs[0].font.size = Pt(8)
                    set_cell_background(c_target_g, "BFBFBF")
                    c_target_g.text = ""
                else:
                    set_cell_background(c_target_b, "BFBFBF")
                    c_target_b.text = ""

                    c_target_g.text = "✔" if (chosen_item == ev) else ""
                    p = c_target_g.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if p.runs:
                        p.runs[0].font.bold = True
                        p.runs[0].font.size = Pt(8)

        p_rh = doc.add_paragraph()
        p_rh.paragraph_format.space_before = Pt(2)
        p_rh.paragraph_format.space_after = Pt(1)
        p_rh.paragraph_format.line_spacing = 1.0
        p_rh.paragraph_format.keep_with_next = True

        min_b = quotas.get(f"relay_g{grade}_min_b", 1)
        min_g = quotas.get(f"relay_g{grade}_min_g", 1)
        p_rh.add_run(f"🎽 班際 {relay_item_name} 提名（【場次 {relay_eid}】正選至少 {min_b}男 {min_g}女；棒次自選）：").bold = True
        p_rh.runs[0].font.size = Pt(7.5)

        t_relay = doc.add_table(rows=2, cols=6)
        t_relay.alignment = WD_TABLE_ALIGNMENT.CENTER
        add_clean_borders(t_relay)
        make_table_cant_split(t_relay)

        r_titles = ["第 1 棒", "第 2 棒", "第 3 棒", "第 4 棒", "男子後備", "女子後備"]
        for j, rt in enumerate(r_titles):
            c = t_relay.cell(0, j)
            c.text = rt
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            p.runs[0].font.bold = True
            p.runs[0].font.size = Pt(7)
            set_cell_background(c, "D4E6F1")
            set_cell_padding(c, top=8, bottom=8, left=5, right=5)

        relay_info = load_class_relay(c_name) or {}
        legs = relay_info.get("legs", ["", "", "", ""])
        while len(legs) < 4: legs.append("")
        r_vals = legs + [relay_info.get("sub_b", ""), relay_info.get("sub_g", "")]

        for j, val in enumerate(r_vals):
            c = t_relay.cell(1, j)
            c.text = str(val) if val else "（填寫）"
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            if p.runs:
                p.runs[0].font.size = Pt(7)
                if not val: p.runs[0].font.color.rgb = RGBColor(150, 150, 150)
            set_cell_padding(c, top=10, bottom=10, left=5, right=5)

        p_sign = doc.add_paragraph()
        p_sign.paragraph_format.space_before = Pt(4)
        p_sign.paragraph_format.space_after = Pt(0)
        p_sign.paragraph_format.line_spacing = 1.0
        p_sign.paragraph_format.keep_with_next = True
        r_sig = p_sign.add_run("體育老師／班主任簽署：____________________        體育科主任核簽：____________________        繳交日期：2026年___月___日")
        r_sig.font.size = Pt(7.5)

        if c_idx < total_classes - 1:
            doc.add_page_break()

    doc.save(output_filename)

def build_word_document(events_data, school_name, session_title, output_filename):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.4)
        section.bottom_margin = Inches(0.4)
        section.left_margin = Inches(0.45)
        section.right_margin = Inches(0.45)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(2)

    r1 = title_p.add_run(f"{school_name}\n")
    r1.font.size = Pt(17)
    r1.font.bold = True

    sess = session_title if ("屆" in session_title or "年度" in session_title) else f"第{session_title}屆"
    r2 = title_p.add_run(f"{sess}陸運會 比賽程序秩序冊（含檢錄次序表）\n")
    r2.font.size = Pt(13)
    r2.font.bold = True
    r2.font.color.rgb = RGBColor(70, 70, 70)

    for ev in events_data:
        eid = ev.get("id", "")
        ename = ev.get("name", "比賽項目")
        etype = ev.get("type", "track")

        p_head = doc.add_paragraph()
        p_head.paragraph_format.space_before = Pt(8)
        p_head.paragraph_format.space_after = Pt(2)
        p_head.paragraph_format.keep_with_next = True

        id_str = f"【場次編號：{eid}】  " if eid else "【示範賽事】  "
        r_id = p_head.add_run(id_str)
        r_id.font.bold = True
        r_id.font.size = Pt(10)
        r_id.font.color.rgb = RGBColor(0, 51, 102)

        r_nm = p_head.add_run(f"項目名稱：{ename}")
        r_nm.font.bold = True
        r_nm.font.size = Pt(10)

        if etype == "relay":
            matrix = ev.get("matrix", [])
            if matrix:
                table = doc.add_table(rows=len(matrix), cols=len(matrix[0]))
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                table.autofit = False
                add_clean_borders(table)
                make_table_cant_split(table)

                for col in table.columns: col.width = Inches(1.4)
                for i, row in enumerate(matrix):
                    for j, val in enumerate(row):
                        cell = table.cell(i, j)
                        cell.text = str(val) if pd.notna(val) else ""
                        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                        set_cell_padding(cell, 45, 45, 60, 60)
                        p = cell.paragraphs[0]
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        if p.runs:
                            if i == 0:
                                p.runs[0].font.size = Pt(9.5)
                                p.runs[0].font.bold = True
                                set_cell_background(cell, "EAEDED")
                            elif i == 1:
                                p.runs[0].font.size = Pt(9)
                                p.runs[0].font.bold = True
                                set_cell_background(cell, "F2F4F4")
                            else:
                                p.runs[0].font.size = Pt(8.5)

        elif etype == "field":
            athletes = ev.get("athletes", [])
            chunk_size = 10
            chunks = [athletes[i:i + chunk_size] for i in range(0, max(1, len(athletes)), chunk_size)]
            total_rows = max(1, len(chunks)) * 2

            table = doc.add_table(rows=total_rows, cols=10)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = False
            add_clean_borders(table)
            make_table_cant_split(table)

            for c_idx, chunk in enumerate(chunks):
                h_r = c_idx * 2
                d_r = h_r + 1
                start_n = c_idx * chunk_size + 1

                for j in range(10):
                    h_cell = table.cell(h_r, j)
                    d_cell = table.cell(d_r, j)
                    set_cell_padding(h_cell, 35, 35, 40, 40)
                    set_cell_padding(d_cell, 35, 35, 40, 40)

                    if j < len(chunk):
                        h_cell.text = f"次序{start_n + j}"
                        d_cell.text = str(chunk[j])
                        set_cell_background(h_cell, "F2F4F4")
                    else:
                        h_cell.text = ""
                        d_cell.text = ""

                    hp = h_cell.paragraphs[0]
                    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if hp.runs:
                        hp.runs[0].font.size = Pt(7.5)
                        hp.runs[0].font.bold = True

                    dp = d_cell.paragraphs[0]
                    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if dp.runs: dp.runs[0].font.size = Pt(8)

        else:
            grid = ev.get("grid", [])
            if grid:
                num_cols = min(9, max(len(row) for row in grid))
                table = doc.add_table(rows=len(grid), cols=num_cols)
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                table.autofit = False
                add_clean_borders(table)
                make_table_cant_split(table)

                for i, row in enumerate(grid):
                    for j in range(num_cols):
                        cell = table.cell(i, j)
                        val = row[j] if j < len(row) else ""
                        val = "" if str(val) == "nan" else val
                        cell.text = str(val)
                        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                        set_cell_padding(cell, 40, 40, 50, 50)

                        p = cell.paragraphs[0]
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        if p.runs:
                            p.runs[0].font.size = Pt(8)
                            if i == 0 or (j == 0 and "組別" in str(val)):
                                p.runs[0].font.bold = True

                        if i == 0: set_cell_background(cell, "F2F4F4")
                        elif j == 0 and "組別" in str(val): set_cell_background(cell, "FAFAFA")

        doc.add_paragraph().paragraph_format.space_after = Pt(3)

    doc.save(output_filename)

def build_score_sheets_doc(events_data, school_name, session_title, output_filename):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)

    sess = session_title if ("屆" in session_title or "年度" in session_title) else f"第{session_title}屆"
    total_events = len(events_data)

    for ev_idx, ev in enumerate(events_data):
        eid = ev.get("id", "")
        ename = ev.get("name", "比賽項目")
        etype = ev.get("type", "track")

        if etype in ["track", "track_final"]:
            grid = ev.get("grid", [])
            data_rows = grid[1:] if len(grid) > 1 else []

            for r_idx, row in enumerate(data_rows):
                heat_name = row[0] if row else f"組別{r_idx+1}"

                p_top = doc.add_paragraph()
                p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r_t1 = p_top.add_run(f"{school_name}\n{sess}陸運會 - 徑賽裁判執法記錄表\n")
                r_t1.font.bold = True
                r_t1.font.size = Pt(14)

                p_info = doc.add_paragraph()
                p_info.paragraph_format.space_after = Pt(4)
                p_info.add_run(f"【場次編號：{eid}】  項目：{ename}  ｜  組別：{heat_name}  ｜  地點：跑道\n").bold = True
                p_info.add_run("比賽時間：_______:_______    天氣：□ 晴  □ 陰  □ 雨    風速：_______ m/s").font.size = Pt(9)

                table = doc.add_table(rows=9, cols=8)
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                add_clean_borders(table)
                make_table_cant_split(table)

                col_titles = ["線道", "班別", "學號", "選手姓名", "終點時間 (秒)", "複查時間", "名次", "備註 (DNS/DQ)"]
                col_widths = [0.8, 0.9, 0.9, 1.6, 1.4, 1.4, 0.8, 1.4]

                for c_i, (t_txt, w_val) in enumerate(zip(col_titles, col_widths)):
                    cell = table.cell(0, c_i)
                    cell.width = Inches(w_val)
                    cell.text = t_txt
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell.paragraphs[0].runs[0].font.size = Pt(8.5)
                    cell.paragraphs[0].runs[0].font.bold = True
                    set_cell_background(cell, "EAEDED")
                    set_cell_padding(cell, 50, 50, 40, 40)

                for lane in range(1, 9):
                    cell_r = table.cell(lane, 0)
                    cell_r.text = f"第 {lane} 線"
                    cell_r.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell_r.paragraphs[0].runs[0].font.size = Pt(8.5)
                    cell_r.paragraphs[0].runs[0].font.bold = True
                    set_cell_background(cell_r, "F8F9F9")

                    runner_val = row[lane] if lane < len(row) else ""
                    c_class, c_name = "", ""
                    if runner_val and str(runner_val) != "nan":
                        c_class = runner_val[:2] if len(runner_val) >= 2 else ""
                        c_name = runner_val[2:] if len(runner_val) >= 2 else runner_val

                    table.cell(lane, 1).text = c_class
                    table.cell(lane, 2).text = ""
                    table.cell(lane, 3).text = c_name

                    for col_j in range(1, 8):
                        c = table.cell(lane, col_j)
                        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                        if c.paragraphs[0].runs: c.paragraphs[0].runs[0].font.size = Pt(8.5)
                        set_cell_padding(c, 50, 50, 40, 40)

                p_sign = doc.add_paragraph()
                p_sign.paragraph_format.space_before = Pt(14)
                p_sign.paragraph_format.keep_with_next = True
                p_sign.add_run("發令員簽署：____________________    終點裁判長簽署：____________________    計時主任簽署：____________________").font.size = Pt(9)
                doc.add_page_break()

        elif etype == "field":
            athletes = ev.get("athletes", [])
            p_top = doc.add_paragraph()
            p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_t1 = p_top.add_run(f"{school_name}\n{sess}陸運會 - 田賽裁判執法記錄表\n")
            r_t1.font.bold = True
            r_t1.font.size = Pt(14)

            p_info = doc.add_paragraph()
            p_info.paragraph_format.space_after = Pt(4)
            p_info.add_run(f"【場次編號：{eid}】  項目：{ename}  ｜  地點：田賽場區\n").bold = True
            p_info.add_run("比賽規則：每人試跳／試擲 2 次，取最佳成績；平手比次佳成績。犯規記 X，缺席記 -。").font.size = Pt(8.5)

            total_athletes = max(10, len(athletes))
            table = doc.add_table(rows=total_athletes + 1, cols=9)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            add_clean_borders(table)
            make_table_cant_split(table)

            f_titles = ["次序", "班別", "姓名", "第 1 次試跳/擲", "第 2 次試跳/擲", "最佳成績", "次佳成績", "名次", "備註"]
            f_widths = [0.8, 1.0, 1.6, 1.4, 1.4, 1.2, 1.2, 0.8, 1.2]

            for c_i, (t_txt, w_val) in enumerate(zip(f_titles, f_widths)):
                cell = table.cell(0, c_i)
                cell.width = Inches(w_val)
                cell.text = t_txt
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cell.paragraphs[0].runs[0].font.size = Pt(8.5)
                cell.paragraphs[0].runs[0].font.bold = True
                set_cell_background(cell, "EAEDED")
                set_cell_padding(cell, 45, 45, 35, 35)

            for a_idx in range(total_athletes):
                row_idx = a_idx + 1
                table.cell(row_idx, 0).text = str(a_idx + 1)
                ath_val = athletes[a_idx] if a_idx < len(athletes) else ""
                c_class = ath_val[:2] if len(ath_val) >= 2 else ""
                c_name = ath_val[2:] if len(ath_val) >= 2 else ath_val

                table.cell(row_idx, 1).text = c_class
                table.cell(row_idx, 2).text = c_name

                for c_j in range(9):
                    c = table.cell(row_idx, c_j)
                    c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if c.paragraphs[0].runs: c.paragraphs[0].runs[0].font.size = Pt(8.5)
                    set_cell_padding(c, 45, 45, 35, 35)

            p_sign = doc.add_paragraph()
            p_sign.paragraph_format.space_before = Pt(14)
            p_sign.paragraph_format.keep_with_next = True
            p_sign.add_run("田賽裁判長簽署：____________________        記錄員簽署：____________________        賽事覆核員簽署：____________________").font.size = Pt(9)
            if ev_idx < total_events - 1: doc.add_page_break()

        elif etype == "relay":
            matrix = ev.get("matrix", [])
            p_top = doc.add_paragraph()
            p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_t1 = p_top.add_run(f"{school_name}\n{sess}陸運會 - 班際接力裁判執法記錄表\n")
            r_t1.font.bold = True
            r_t1.font.size = Pt(14)

            p_info = doc.add_paragraph()
            p_info.paragraph_format.space_after = Pt(4)
            p_info.add_run(f"【場次編號：{eid}】  項目：{ename}  ｜  地點：跑道\n").bold = True
            p_info.add_run("規則：A班3線、B班4線、C班5線、D班6線、E班7線。第1至8名分別得 9, 7, 6, 5, 4, 3, 2, 1 分。").font.size = Pt(8.5)

            table = doc.add_table(rows=6, cols=8)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            add_clean_borders(table)
            make_table_cant_split(table)

            r_titles = ["線道", "班別", "第 1 棒", "第 2 棒", "第 3 棒", "第 4 棒", "大會成績 (秒)", "名次"]
            r_widths = [0.9, 0.9, 1.4, 1.4, 1.4, 1.4, 1.6, 0.8]

            for c_i, (t_txt, w_val) in enumerate(zip(r_titles, r_widths)):
                cell = table.cell(0, c_i)
                cell.width = Inches(w_val)
                cell.text = t_txt
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cell.paragraphs[0].runs[0].font.size = Pt(8.5)
                cell.paragraphs[0].runs[0].font.bold = True
                set_cell_background(cell, "EAEDED")
                set_cell_padding(cell, 50, 50, 40, 40)

            classes = matrix[0] if len(matrix) > 0 else ["1A", "1B", "1C", "1D", "1E"]
            l1 = matrix[2] if len(matrix) > 2 else ["", "", "", "", ""]
            l2 = matrix[3] if len(matrix) > 3 else ["", "", "", "", ""]
            l3 = matrix[4] if len(matrix) > 4 else ["", "", "", "", ""]
            l4 = matrix[5] if len(matrix) > 5 else ["", "", "", "", ""]

            for idx, ln in enumerate([3, 4, 5, 6, 7]):
                r_num = idx + 1
                table.cell(r_num, 0).text = f"第 {ln} 線"
                table.cell(r_num, 1).text = classes[idx] if idx < len(classes) else ""
                table.cell(r_num, 2).text = l1[idx] if idx < len(l1) else ""
                table.cell(r_num, 3).text = l2[idx] if idx < len(l2) else ""
                table.cell(r_num, 4).text = l3[idx] if idx < len(l3) else ""
                table.cell(r_num, 5).text = l4[idx] if idx < len(l4) else ""

                for c_k in range(8):
                    c = table.cell(r_num, c_k)
                    c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if c.paragraphs[0].runs: c.paragraphs[0].runs[0].font.size = Pt(8.5)
                    set_cell_padding(c, 50, 50, 40, 40)

            p_sign = doc.add_paragraph()
            p_sign.paragraph_format.space_before = Pt(14)
            p_sign.paragraph_format.keep_with_next = True
            p_sign.add_run("接力檢查長簽署：____________________        終點裁判長簽署：____________________        計時主任簽署：____________________").font.size = Pt(9)
            if ev_idx < total_events - 1: doc.add_page_break()

    doc.save(output_filename)

def build_awards_doc(standing_df, school_name, session_title, output_filename):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.45)
        section.bottom_margin = Inches(0.45)
        section.left_margin = Inches(0.45)
        section.right_margin = Inches(0.45)

    sess = session_title if ("屆" in session_title or "年度" in session_title) else f"第{session_title}屆"

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = Pt(2)

    r_t1 = p_title.add_run(f"{school_name}\n")
    r_t1.font.bold = True
    r_t1.font.size = Pt(16)

    r_t2 = p_title.add_run(f"{sess}陸運會 團體獎頒獎名冊（級際及初／高級組錦標）\n")
    r_t2.font.bold = True
    r_t2.font.size = Pt(13)
    r_t2.font.color.rgb = RGBColor(0, 51, 102)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(8)
    p_sub.add_run("（得獎依據：平均分數 = (比賽得分 - 棄權扣分) ÷ 實際參賽人數）").font.size = Pt(8.5)

    p_h1 = doc.add_paragraph()
    p_h1.paragraph_format.space_before = Pt(4)
    p_h1.paragraph_format.space_after = Pt(3)
    p_h1.paragraph_format.keep_with_next = True
    r_h1 = p_h1.add_run("🏆 分組團體錦標（初級組 P1–3、高級組 P4–6）")
    r_h1.font.bold = True
    r_h1.font.size = Pt(11)
    r_h1.font.color.rgb = RGBColor(180, 40, 40)

    groups_info = [
        ("初級組團體錦標 (P1–3)", "初級組 (P1-3)"),
        ("高級組團體錦標 (P4–6)", "高級組 (P4-6)")
    ]

    table_div = doc.add_table(rows=3, cols=4)
    table_div.alignment = WD_TABLE_ALIGNMENT.CENTER
    add_clean_borders(table_div)
    make_table_cant_split(table_div)

    d_headers = ["組別名銜", "團體冠軍 🥇", "團體亞軍 🥈", "團體季軍 🥉"]
    d_widths = [2.2, 1.8, 1.8, 1.8]
    for c_i, (t_txt, w_val) in enumerate(zip(d_headers, d_widths)):
        c = table_div.cell(0, c_i)
        c.width = Inches(w_val)
        c.text = t_txt
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraphs[0].runs[0].font.bold = True
        c.paragraphs[0].runs[0].font.size = Pt(9)
        set_cell_background(c, "FADBD8")
        set_cell_padding(c, 40, 40, 30, 30)

    for g_idx, (g_display, g_key) in enumerate(groups_info):
        r_i = g_idx + 1
        table_div.cell(r_i, 0).text = g_display
        table_div.cell(r_i, 0).paragraphs[0].runs[0].font.bold = True
        set_cell_background(table_div.cell(r_i, 0), "FDEDEC")

        sub_df = standing_df[standing_df["組別"] == g_key].sort_values(by="組排名").reset_index(drop=True)
        for place in range(3):
            col_target = place + 1
            cell = table_div.cell(r_i, col_target)
            if place < len(sub_df):
                c_data = sub_df.iloc[place]
                cell.text = f"{c_data['班別']} ({c_data['平均分數']:.3f}分)"
                cell.paragraphs[0].runs[0].font.bold = True
            else:
                cell.text = "—"
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_cell_padding(cell, 35, 35, 30, 30)

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    p_h2 = doc.add_paragraph()
    p_h2.paragraph_format.space_before = Pt(6)
    p_h2.paragraph_format.space_after = Pt(3)
    p_h2.paragraph_format.keep_with_next = True
    r_h2 = p_h2.add_run("🏅 級際團體獎（各年級 P1–P6 優勝班別）")
    r_h2.font.bold = True
    r_h2.font.size = Pt(11)
    r_h2.font.color.rgb = RGBColor(0, 102, 153)

    table_grade = doc.add_table(rows=7, cols=4)
    table_grade.alignment = WD_TABLE_ALIGNMENT.CENTER
    add_clean_borders(table_grade)
    make_table_cant_split(table_grade)

    g_titles = ["年級", "級際冠軍 🥇", "級際亞軍 🥈", "級際季軍 🥉"]
    g_widths = [1.6, 2.0, 2.0, 2.0]
    for c_i, (t_txt, w_val) in enumerate(zip(g_titles, g_widths)):
        c = table_grade.cell(0, c_i)
        c.width = Inches(w_val)
        c.text = t_txt
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraphs[0].runs[0].font.bold = True
        c.paragraphs[0].runs[0].font.size = Pt(9)
        set_cell_background(c, "D4E6F1")
        set_cell_padding(c, 35, 35, 25, 25)

    for g_i in range(1, 7):
        r_i = g_i
        table_grade.cell(r_i, 0).text = f"{g_i}年級 (P{g_i})"
        table_grade.cell(r_i, 0).paragraphs[0].runs[0].font.bold = True
        set_cell_background(table_grade.cell(r_i, 0), "EBF5FB")

        g_df = standing_df[standing_df["年級"] == f"{g_i}年級"].sort_values(by="級排名").reset_index(drop=True)
        for place in range(3):
            col_target = place + 1
            cell = table_grade.cell(r_i, col_target)
            if place < len(g_df):
                c_data = g_df.iloc[place]
                cell.text = f"{c_data['班別']} ({c_data['平均分數']:.3f}分)"
                cell.paragraphs[0].runs[0].font.bold = True
            else:
                cell.text = "—"
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_cell_padding(cell, 35, 35, 25, 25)

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    p_h3 = doc.add_paragraph()
    p_h3.paragraph_format.space_before = Pt(6)
    p_h3.paragraph_format.space_after = Pt(3)
    p_h3.paragraph_format.keep_with_next = True
    r_h3 = p_h3.add_run("📊 各班團體總成績詳細審核總表（按年級排序）")
    r_h3.font.bold = True
    r_h3.font.size = Pt(11)

    table_all = doc.add_table(rows=len(standing_df) + 1, cols=10)
    table_all.alignment = WD_TABLE_ALIGNMENT.CENTER
    add_clean_borders(table_all)
    make_table_cant_split(table_all)

    col_titles = ["年級", "班別", "所屬組別", "級排名", "組排名", "比賽得分", "棄權扣減", "實得分", "參賽人數", "平均分"]
    col_widths = [0.8, 0.7, 1.3, 0.7, 0.7, 0.7, 0.7, 0.7, 0.7, 1.0]

    for c_i, (t_txt, w_val) in enumerate(zip(col_titles, col_widths)):
        c = table_all.cell(0, c_i)
        c.width = Inches(w_val)
        c.text = t_txt
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraphs[0].runs[0].font.bold = True
        c.paragraphs[0].runs[0].font.size = Pt(8)
        set_cell_background(c, "EAEDED")
        set_cell_padding(c, 35, 35, 20, 20)

    df_display = standing_df.sort_values(by=["年級", "級排名"]).reset_index(drop=True)
    for r_i, r in df_display.iterrows():
        row_idx = r_i + 1
        vals = [
            str(r["年級"]),
            str(r["班別"]),
            str(r["組別"]),
            f"第 {r['級排名']} 名",
            f"第 {r['組排名']} 名",
            str(r["得分"]),
            str(r["棄權扣減"]),
            str(r["實得總分"]),
            str(r["實際參賽人數"]),
            f"{r['平均分數']:.3f}"
        ]
        for c_j, val in enumerate(vals):
            cell = table_all.cell(row_idx, c_j)
            cell.text = val
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell.paragraphs[0].runs[0].font.size = Pt(7.5)
            set_cell_padding(cell, 30, 30, 15, 15)

            if r["級排名"] == 1:
                set_cell_background(cell, "EBF5FB" if c_j in [1, 3, 9] else "FAFAFA")
                if c_j in [1, 3, 9]: cell.paragraphs[0].runs[0].font.bold = True

    p_sign = doc.add_paragraph()
    p_sign.paragraph_format.space_before = Pt(18)
    p_sign.paragraph_format.keep_with_next = True
    r_s = p_sign.add_run("體育科主任簽署：____________________        大會裁判長簽署：____________________        校長簽核：____________________")
    r_s.font.size = Pt(9.5)

    doc.save(output_filename)

def compile_single_class_entries(class_name):
    if "df_students" not in st.session_state: return [], None
    df_stu = st.session_state["df_students"]
    c_students = df_stu[df_stu["班別"] == class_name].sort_values(by="學號")
    grade = int(class_name[0]) if class_name[0].isdigit() else 1
    valid_grade_events = set(get_ordered_grade_events(grade))

    saved_reg = load_class_reg(class_name)
    reg_map = {str(r["學號"]): r["項目"] for r in saved_reg}
    grade_ev_ids = [eid for eid, enm in MASTER_EVENTS.items() if str(eid).startswith(str(grade)) or get_grade_digit(enm) == str(grade)]

    schedule_cache = {}
    for eid in grade_ev_ids:
        enm = MASTER_EVENTS[eid]
        meta = EVENT_META.get(eid, {})
        if meta.get("type") == "track":
            sch = load_custom_schedule(eid)
            schedule_cache[eid] = sch if sch is not None else generate_auto_track_schedule(eid, enm)
        elif meta.get("type") == "field":
            sch = load_custom_schedule(eid)
            schedule_cache[eid] = sch if sch is not None else generate_auto_field_schedule(eid, enm)

    student_entries = []
    for _, s in c_students.iterrows():
        sid, sname, gender = str(s["學號"]), str(s["姓名"]), normalize_gender(s["性別"])
        raw_chosen = reg_map.get(sid, "-- 不參賽 --")
        chosen_item = raw_chosen if raw_chosen in valid_grade_events else "-- 不參賽 --"
        entry = {"學號": sid, "姓名": sname, "性別": gender, "項目": chosen_item, "場次": "—", "組別": "—", "線道": "—", "排序": "—"}

        if chosen_item != "-- 不參賽 --":
            target_eid = next((eid for eid in grade_ev_ids if (gender in MASTER_EVENTS[eid]) and (chosen_item in MASTER_EVENTS[eid])), None)
            if target_eid and target_eid in schedule_cache:
                sch_df = schedule_cache[target_eid]
                entry["場次"] = f"場次 {target_eid}"
                if "線道" in sch_df.columns:
                    m_row = sch_df[(sch_df["班別"] == class_name) & ((sch_df["學號"].astype(str) == sid) | (sch_df["姓名"] == sname))]
                    if not m_row.empty:
                        entry["組別"] = str(m_row.iloc[0]["組別"])
                        entry["線道"] = f"第 {m_row.iloc[0]['線道']} 線"
                elif "出場次序" in sch_df.columns:
                    m_row = sch_df[(sch_df["班別"] == class_name) & ((sch_df["學號"].astype(str) == sid) | (sch_df["姓名"] == sname))]
                    if not m_row.empty:
                        entry["組別"] = "直接決賽"
                        entry["排序"] = f"第 {m_row.iloc[0]['出場次序']} 位"
        student_entries.append(entry)

    relay_info = load_class_relay(class_name)
    return student_entries, relay_info

def build_class_entry_doc(classes_to_export, school_name, session_title, output_filename):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.45)
        section.bottom_margin = Inches(0.45)
        section.left_margin = Inches(0.45)
        section.right_margin = Inches(0.45)

    sess = session_title if ("屆" in session_title or "年度" in session_title) else f"第{session_title}屆"
    total_classes = len(classes_to_export)

    for c_idx, c_name in enumerate(classes_to_export):
        entries, relay_info = compile_single_class_entries(c_name)
        grade = int(c_name[0]) if c_name[0].isdigit() else 1
        relay_eid, relay_item_name = get_grade_relay_info(grade)

        p_t = doc.add_paragraph()
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t.paragraph_format.space_after = Pt(2)
        r1 = p_t.add_run(f"{school_name}\n")
        r1.font.bold = True
        r1.font.size = Pt(16)

        r2 = p_t.add_run(f"{sess}陸運會 【{c_name}】班際參賽名單暨道次排序表\n")
        r2.font.bold = True
        r2.font.size = Pt(13)
        r2.font.color.rgb = RGBColor(0, 51, 102)

        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.space_after = Pt(8)
        p_sub.add_run("（班主任存檔及學生通知專用：請核對各項出賽場次、組別、線道及出場排序）").font.size = Pt(8.5)

        p_h1 = doc.add_paragraph()
        p_h1.paragraph_format.space_before = Pt(4)
        p_h1.paragraph_format.space_after = Pt(3)
        p_h1.paragraph_format.keep_with_next = True
        p_h1.add_run("📋 個人項目參賽資料清單").bold = True

        table_p = doc.add_table(rows=len(entries) + 1, cols=8)
        table_p.alignment = WD_TABLE_ALIGNMENT.CENTER
        add_clean_borders(table_p)
        make_table_cant_split(table_p)

        headers = ["學號", "姓名", "性別", "參賽項目", "場次編號", "組別", "線道", "出場排序"]
        widths = [0.8, 1.3, 0.7, 1.6, 1.1, 1.0, 1.0, 1.1]

        for j, (h_t, w_v) in enumerate(zip(headers, widths)):
            c = table_p.cell(0, j)
            c.width = Inches(w_v)
            c.text = h_t
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            c.paragraphs[0].runs[0].font.bold = True
            c.paragraphs[0].runs[0].font.size = Pt(8.5)
            set_cell_background(c, "EAEDED")
            set_cell_padding(c, 35, 35, 30, 30)

        for i, en in enumerate(entries):
            row_idx = i + 1
            vals = [en["學號"], en["姓名"], en["性別"], en["項目"], en["場次"], en["組別"], en["線道"], en["排序"]]
            for j, val in enumerate(vals):
                cell = table_p.cell(row_idx, j)
                cell.text = str(val)
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                if cell.paragraphs[0].runs: cell.paragraphs[0].runs[0].font.size = Pt(8)
                set_cell_padding(cell, 30, 30, 20, 20)

                if en["項目"] != "-- 不參賽 --":
                    if j in [3, 5, 6, 7]: cell.paragraphs[0].runs[0].font.bold = True
                    if j == 3: set_cell_background(cell, "EBF5FB")
                else: set_cell_background(cell, "FAFAFA")

        doc.add_paragraph().paragraph_format.space_after = Pt(4)
        p_h2 = doc.add_paragraph()
        p_h2.paragraph_format.space_before = Pt(4)
        p_h2.paragraph_format.space_after = Pt(3)
        p_h2.paragraph_format.keep_with_next = True

        lane_map = {"A": 3, "B": 4, "C": 5, "D": 6, "E": 7}
        c_lane = lane_map.get(c_name[-1].upper(), 3)
        p_h2.add_run(f"🎽 班際 {relay_item_name}（【場次 {relay_eid}】｜ 線道：第 {c_lane} 線）").bold = True

        table_r = doc.add_table(rows=2, cols=6)
        table_r.alignment = WD_TABLE_ALIGNMENT.CENTER
        add_clean_borders(table_r)
        make_table_cant_split(table_r)

        r_headers = ["🏃 第 1 棒", "🏃 第 2 棒", "🏃 第 3 棒", "🏃 第 4 棒", "後備 (男)", "後備 (女)"]
        for j, rh in enumerate(r_headers):
            c = table_r.cell(0, j)
            c.width = Inches(1.4)
            c.text = rh
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            c.paragraphs[0].runs[0].font.bold = True
            c.paragraphs[0].runs[0].font.size = Pt(8.5)
            set_cell_background(c, "D4E6F1")
            set_cell_padding(c, 35, 35, 30, 30)

        legs = relay_info.get("legs", ["未指定"]*4) if relay_info else ["未報名"]*4
        while len(legs) < 4: legs.append("未指定")
        sub_b = relay_info.get("sub_b", "—") if relay_info else "—"
        sub_g = relay_info.get("sub_g", "—") if relay_info else "—"
        r_vals = [legs[0], legs[1], legs[2], legs[3], sub_b, sub_g]

        for j, val in enumerate(r_vals):
            c = table_r.cell(1, j)
            c.text = str(val)
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            if c.paragraphs[0].runs:
                c.paragraphs[0].runs[0].font.bold = True
                c.paragraphs[0].runs[0].font.size = Pt(8.5)
            set_cell_padding(c, 35, 35, 30, 30)

        p_sign = doc.add_paragraph()
        p_sign.paragraph_format.space_before = Pt(18)
        p_sign.paragraph_format.keep_with_next = True
        p_sign.add_run("班主任簽署：____________________        體育科主任核簽：____________________        製表日期：2026年___月___日").font.size = Pt(9)

        if c_idx < total_classes - 1:
            doc.add_page_break()

    doc.save(output_filename)

# =====================================================================
# 本地讀寫與雲端自動雙向同步封裝
# =====================================================================
def get_quota_matrix():
    if os.path.exists(QUOTA_MATRIX_PATH):
        with open(QUOTA_MATRIX_PATH, "r", encoding="utf-8") as f: return json.load(f)
    return {}

def save_quota_matrix(data):
    with open(QUOTA_MATRIX_PATH, "w", encoding="utf-8") as f: json.dump(data, f, ensure_ascii=False, indent=2)
    return push_full_state_to_cloud()

def load_saved_students():
    if os.path.exists(STUDENTS_FILE):
        try: return normalize_students_df(pd.read_excel(STUDENTS_FILE))
        except Exception: return None
    return None

def save_students_to_disk(df):
    df = normalize_students_df(df)
    df.to_excel(STUDENTS_FILE, index=False)
    st.session_state["df_students"] = df
    return push_full_state_to_cloud()

def save_class_reg(class_name, records):
    path = os.path.join(REG_DATA_DIR, f"reg_{class_name}.json")
    with open(path, "w", encoding="utf-8") as f: json.dump(records, f, ensure_ascii=False, indent=2)
    return push_full_state_to_cloud()

def load_class_reg(class_name):
    path = os.path.join(REG_DATA_DIR, f"reg_{class_name}.json")
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f: return json.load(f)
    return []

def save_class_relay(class_name, relay_dict):
    path = os.path.join(REG_DATA_DIR, f"relay_{class_name}.json")
    with open(path, "w", encoding="utf-8") as f: json.dump(relay_dict, f, ensure_ascii=False, indent=2)
    return push_full_state_to_cloud()

def load_class_relay(class_name):
    path = os.path.join(REG_DATA_DIR, f"relay_{class_name}.json")
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f: return json.load(f)
    return None

def load_all_registrations():
    all_regs = []
    if os.path.exists(REG_DATA_DIR):
        for f in os.listdir(REG_DATA_DIR):
            if f.startswith("reg_") and f.endswith(".json"):
                with open(os.path.join(REG_DATA_DIR, f), "r", encoding="utf-8") as fp:
                    try: all_regs.extend(json.load(fp))
                    except: pass
    if all_regs:
        df_all = pd.DataFrame(all_regs)
        if "性別" in df_all.columns:
            df_all["性別"] = df_all["性別"].apply(normalize_gender)
        return df_all
    return pd.DataFrame(columns=["班別", "學號", "姓名", "性別", "項目"])

def save_custom_schedule(eid, df):
    path = os.path.join(SCHEDULES_DIR, f"sch_{eid}.json")
    df.to_json(path, orient="records", force_ascii=False, indent=2)
    return push_full_state_to_cloud()

def load_custom_schedule(eid):
    path = os.path.join(SCHEDULES_DIR, f"sch_{eid}.json")
    if os.path.exists(path):
        try:
            df = pd.read_json(path)
            if df is None or df.empty:
                return None
            return df
        except Exception:
            return None
    return None

def _clean_attempt_str(v):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return ""
    s = str(v).strip()
    return "" if s.lower() in ["none", "nan"] else s

def save_field_attempts(eid, df_attempts):
    path = os.path.join(SCHEDULES_DIR, f"sch_fieldres_{eid}.json")
    records = []
    for _, r in df_attempts.iterrows():
        records.append({
            "班別": str(r.get("班別", "")).strip().upper(),
            "學號": str(r.get("學號", "")).strip(),
            "姓名": str(r.get("姓名", "")).strip(),
            "第一次": _clean_attempt_str(r.get("第一次", "")),
            "第二次": _clean_attempt_str(r.get("第二次", "")),
        })
    with open(path, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)

def load_field_attempts(eid):
    path = os.path.join(SCHEDULES_DIR, f"sch_fieldres_{eid}.json")
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                return data
        except Exception:
            pass
    return []

def get_tournament_results():
    if os.path.exists(RESULTS_FILE):
        with open(RESULTS_FILE, "r", encoding="utf-8") as f: return json.load(f)
    return {"results": [], "absences": [], "qualifiers": {}}

def save_tournament_results(data):
    with open(RESULTS_FILE, "w", encoding="utf-8") as f: json.dump(data, f, ensure_ascii=False, indent=2)
    return push_full_state_to_cloud()

def parse_track_time(raw_val):
    if raw_val is None: return None, ""
    s = unicodedata.normalize("NFKC", str(raw_val)).strip().upper()
    if not s or s in ["NAN", "NONE"]: return None, ""
    if s in ["DNS", "DQ", "DNF", "X", "-", "棄權", "犯規"]: return None, s
    clean_s = s.replace("秒", "").replace('"', "").replace("'", "").replace("S", "")
    try:
        sec = float(clean_s) if "." in clean_s else int(clean_s) / 100.0
        return sec, f"{sec:.2f}"
    except ValueError:
        return None, s

def parse_field_attempt(val):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return np.nan, False
    s = unicodedata.normalize("NFKC", str(val)).strip().upper()
    if not s or s in ["-", "DNS", "棄權", "NAN", "NONE"]:
        return np.nan, False
    if s in ["X", "DQ", "犯規"]:
        return 0.0, False
    is_cm = any(u in s for u in ["CM", "公分", "厘米"])
    for unit in ["CM", "公分", "厘米", "公尺", "米", "M"]:
        s = s.replace(unit, "")
    s = s.strip()
    try:
        num = float(s)
        if num < 0:
            return np.nan, True
        if is_cm:
            num = round(num / 100.0, 4)
        return num, False
    except ValueError:
        return np.nan, True

def process_field_event_results(athletes_df):
    expected_cols = ["出場次序", "班別", "學號", "姓名", "第一次", "第二次"]
    if athletes_df is None or athletes_df.empty:
        return pd.DataFrame(columns=["名次", "出場次序", "班別", "學號", "姓名", "第一次", "第二次", "最佳成績", "次佳成績", "得分"]), []

    df = athletes_df.copy()
    for col in expected_cols:
        if col not in df.columns:
            df[col] = ""

    p1 = df["第一次"].apply(parse_field_attempt)
    p2 = df["第二次"].apply(parse_field_attempt)
    df["試1_數值"] = p1.apply(lambda x: x[0])
    df["試2_數值"] = p2.apply(lambda x: x[0])

    bad_inputs = []
    for idx, row in df.iterrows():
        if p1.loc[idx][1]:
            bad_inputs.append(f"{row['班別']} {row['姓名']}（第1次：{row['第一次']}）")
        if p2.loc[idx][1]:
            bad_inputs.append(f"{row['班別']} {row['姓名']}（第2次：{row['第二次']}）")

    a1 = df["試1_數值"].fillna(0.0)
    a2 = df["試2_數值"].fillna(0.0)
    df["最佳成績"] = np.maximum(a1, a2)
    df["次佳成績"] = np.minimum(a1, a2)

    valid_mask = df["最佳成績"] > 0
    df_valid = df[valid_mask].copy()
    df_invalid = df[~valid_mask].copy()

    if not df_valid.empty:
        df_valid.sort_values(by=["最佳成績", "次佳成績"], ascending=[False, False], inplace=True)
        df_valid.reset_index(drop=True, inplace=True)
        df_valid["名次"] = (
            df_valid[["最佳成績", "次佳成績"]]
            .apply(tuple, axis=1)
            .rank(method="min", ascending=False)
            .astype(int)
        )
        df_valid["得分"] = df_valid["名次"].map(POINT_SYSTEM).fillna(0).astype(int)
    else:
        df_valid["名次"] = pd.Series(dtype=object)
        df_valid["得分"] = pd.Series(dtype=int)

    df_invalid["最佳成績"] = np.nan
    df_invalid["次佳成績"] = np.nan
    df_invalid["名次"] = "-"
    df_invalid["得分"] = 0

    final_df = pd.concat([df_valid, df_invalid], ignore_index=True)
    return final_df.drop(columns=["試1_數值", "試2_數值"]), bad_inputs

def generate_auto_track_schedule(eid, ename):
    meta = EVENT_META.get(eid, {})
    g = int(meta.get("grade", get_grade_digit(ename)))
    g_num = str(g)
    gender = meta.get("gender", "男" if "男子" in ename else ("女" if "女子" in ename else "混合"))

    clean_item = meta.get("item_name", "")
    if not clean_item:
        clean_item = ename
        for pfx in ["一年級", "二年級", "三年級", "四年級", "五年級", "六年級", "男子", "女子", "(決賽)"]:
            clean_item = clean_item.replace(pfx, "")

    df_reg = load_all_registrations()
    matches = df_reg[
        (df_reg["性別"] == gender) &
        (df_reg["項目"].astype(str).str.strip() == clean_item.strip()) &
        (df_reg["班別"].astype(str).str.strip().str.startswith(g_num, na=False))
    ].copy()

    lane_map = {"A": 1, "B": 2, "C": 3, "D": 4, "E": 5}
    rows = []

    if not matches.empty:
        matches["學號_數值"] = pd.to_numeric(matches["學號"], errors="coerce").fillna(99)
        matches.sort_values(by=["班別", "學號_數值"], inplace=True)
        for c, c_df in matches.groupby("班別"):
            class_letter = c[-1].upper() if len(c) > 1 else "A"
            assigned_lane = lane_map.get(class_letter, 1)
            for heat_idx, (_, r) in enumerate(c_df.iterrows()):
                rows.append({"組別": f"組別{heat_idx + 1}", "線道": assigned_lane, "班別": r["班別"], "學號": str(r["學號"]), "姓名": str(r["姓名"])})

    if not rows:
        for grp_num in [1, 2]:
            for idx, l in enumerate(["A", "B", "C", "D", "E"]):
                rows.append({"組別": f"組別{grp_num}", "線道": idx + 1, "班別": f"{g_num}{l}", "學號": "", "姓名": "（尚無報名）"})

    res_df = pd.DataFrame(rows)
    return res_df.sort_values(by=["組別", "線道"]).reset_index(drop=True)

def generate_auto_field_schedule(eid, ename):
    meta = EVENT_META.get(eid, {})
    g = int(meta.get("grade", get_grade_digit(ename)))
    g_num = str(g)
    gender = meta.get("gender", "男" if "男子" in ename else ("女" if "女子" in ename else "混合"))

    clean_item = meta.get("item_name", "")
    if not clean_item:
        clean_item = ename
        for pfx in ["一年級", "二年級", "三年級", "四年級", "五年級", "六年級", "男子", "女子"]:
            clean_item = clean_item.replace(pfx, "")

    df_reg = load_all_registrations()
    matches = df_reg[
        (df_reg["性別"] == gender) &
        (df_reg["項目"].astype(str).str.strip() == clean_item.strip()) &
        (df_reg["班別"].astype(str).str.strip().str.startswith(g_num, na=False))
    ].copy()

    rows = []
    if not matches.empty:
        matches["學號_數值"] = pd.to_numeric(matches["學號"], errors="coerce").fillna(99)
        matches.sort_values(by=["班別", "學號_數值"], inplace=True)
        for idx, (_, r) in enumerate(matches.iterrows()):
            rows.append({"出場次序": idx + 1, "班別": r["班別"], "學號": str(r["學號"]), "姓名": str(r["姓名"])})

    if not rows:
        for idx in range(5): rows.append({"出場次序": idx + 1, "班別": f"{g_num}A", "學號": f"{idx+1}", "姓名": "（尚無報名）"})

    return pd.DataFrame(rows)

def generate_auto_relay_schedule(eid, ename):
    meta = EVENT_META.get(eid, {})
    g_num = str(meta.get("grade", get_grade_digit(ename)))
    class_list = [f"{g_num}A", f"{g_num}B", f"{g_num}C", f"{g_num}D", f"{g_num}E"]
    lanes = [3, 4, 5, 6, 7]
    rows = []

    for c, l in zip(class_list, lanes):
        relay_data = load_class_relay(c) or {}
        legs = relay_data.get("legs", ["", "", "", ""])
        while len(legs) < 4: legs.append("")
        rows.append({
            "線道": l, "班別": c,
            "第1棒": legs[0] if legs[0] else "未指派",
            "第2棒": legs[1] if legs[1] else "未指派",
            "第3棒": legs[2] if legs[2] else "未指派",
            "第4棒": legs[3] if legs[3] else "未指派",
        })
    return pd.DataFrame(rows)

def auto_compile_events_from_database():
    events_data = []
    t_data = get_tournament_results()

    for eid in sorted(MASTER_EVENTS.keys()):
        ename = MASTER_EVENTS[eid]
        meta = EVENT_META.get(eid, {})
        e_type = meta.get("type", "track")
        e_stage = meta.get("stage", "final")

        if e_type == "relay":
            sch = load_custom_schedule(eid)
            if sch is None: sch = generate_auto_relay_schedule(eid, ename)
            row0 = sch["班別"].tolist()
            row1 = [f"線道{x}" for x in sch["線道"].tolist()]
            matrix = [row0, row1, sch["第1棒"].tolist(), sch["第2棒"].tolist(), sch["第3棒"].tolist(), sch["第4棒"].tolist()]
            events_data.append({"id": str(eid), "name": ename, "type": "relay", "matrix": matrix})

        elif e_type == "field":
            sch = load_custom_schedule(eid)
            if sch is None or "姓名" not in sch.columns: sch = generate_auto_field_schedule(eid, ename)
            athletes = [f"{r['班別']}{r['姓名']}" for _, r in sch.iterrows() if r["姓名"] != "（尚無報名）"]
            events_data.append({"id": str(eid), "name": ename, "type": "field", "athletes": athletes})

        elif e_type == "track" and e_stage == "heat":
            sch = load_custom_schedule(eid)
            if sch is None or "姓名" not in sch.columns: sch = generate_auto_track_schedule(eid, ename)
            header = ["組別", "線道1", "線道2", "線道3", "線道4", "線道5", "線道6", "線道7", "線道8"]
            grid = [header]
            for grp_name, grp_df in sch.groupby("組別"):
                row = [grp_name]
                lane_dict = {int(r["線道"]): f"{r['班別']}{r['姓名']}" for _, r in grp_df.iterrows() if r["姓名"] != "（尚無報名）"}
                for ln in range(1, 9): row.append(lane_dict.get(ln, ""))
                grid.append(row)
            events_data.append({"id": str(eid), "name": ename, "type": "track", "grid": grid})

        else:
            if meta.get("heat_source_id"):
                header = ["組別", "線道1", "線道2", "線道3", "線道4", "線道5", "線道6", "線道7", "線道8"]
                row = ["決賽", "", "", "", "", "", "", "", ""]
                qual_list = t_data.get("qualifiers", {}).get(str(eid), [])
                if qual_list:
                    for q in qual_list:
                        ln = int(q.get("lane", 1))
                        if 1 <= ln <= 8: row[ln] = f"{q['class']}{q['name']}"
                events_data.append({"id": str(eid), "name": ename, "type": "track", "grid": [header, row]})
            else:
                sch = load_custom_schedule(eid)
                if sch is None or "姓名" not in sch.columns: sch = generate_auto_track_schedule(eid, ename)
                header = ["組別", "線道1", "線道2", "線道3", "線道4", "線道5", "線道6", "線道7", "線道8"]
                grid = [header]
                for grp_name, grp_df in sch.groupby("組別"):
                    row = [grp_name]
                    lane_dict = {int(r["線道"]): f"{r['班別']}{r['姓名']}" for _, r in grp_df.iterrows() if r["姓名"] != "（尚無報名）"}
                    for ln in range(1, 9): row.append(lane_dict.get(ln, ""))
                    grid.append(row)
                events_data.append({"id": str(eid), "name": ename, "type": "track", "grid": grid})

    return events_data

# =====================================================================
# 3. 唯讀公眾看板渲染模組 (Spectator Dashboard - 5大即時分頁)
# =====================================================================
def render_spectator_dashboard(cfg):
    st.markdown(
        f"""
        <div style="text-align: center; padding: 10px 0 6px 0;">
            <h1 style="margin: 0; font-size: 1.8rem; color: #003366;">🏃 {cfg['school_name']}</h1>
            <h3 style="margin: 4px 0 10px 0; font-size: 1.15rem; color: #555;">{cfg['session_title']}陸運會 現場即時快訊看板</h3>
        </div>
        """,
        unsafe_allow_html=True
    )

    t_data = get_tournament_results()
    df_stu = st.session_state.get("df_students", None)

    tab_ranks, tab_event_search, tab_results, tab_stu_search, tab_schedule = st.tabs([
        "🏆 班際總分即時榜",
        "🎯 按場次查詢 (道次/賽果)",
        "🥇 最新決賽賽果",
        "🔍 按學生查詢道次",
        "📅 全日賽程進度一覽"
    ])

    with tab_ranks:
        if df_stu is None:
            st.info("💡 賽事計分大榜即將上線，敬請期待！")
        else:
            all_classes = sorted(df_stu["班別"].unique())
            orig_counts = df_stu.groupby("班別").size().to_dict()

            class_scores = {c: 0 for c in all_classes}
            for res in t_data.get("results", []):
                c = res.get("class", "")
                if c in class_scores: class_scores[c] += res.get("points", 0)

            class_penalties = {c: 0 for c in all_classes}
            class_excused = {c: 0 for c in all_classes}
            for ab in t_data.get("absences", []):
                c = ab.get("class", "")
                if c in all_classes:
                    class_penalties[c] += ab.get("penalty", 0)
                    class_excused[c] += ab.get("deduct_headcount", 0)

            def get_group(c_name):
                g = int(str(c_name)[0]) if str(c_name)[0].isdigit() else 1
                return "初級組 (P1-3)" if g in [1, 2, 3] else "高級組 (P4-6)"

            board_rows = []
            for c in all_classes:
                raw_pt = class_scores[c]
                d_pt = class_penalties[c]
                net_pt = raw_pt - d_pt
                orig_n = orig_counts.get(c, 1)
                eff_n = max(1, orig_n - class_excused[c])
                avg_s = round(net_pt / eff_n, 3)
                board_rows.append({
                    "班別": c, "年級": f"{c[0]}年級", "組別": get_group(c),
                    "實得總分": net_pt, "平均分": avg_s
                })

            df_live = pd.DataFrame(board_rows)
            df_live["級排名"] = df_live.groupby("年級")["平均分"].rank(method="min", ascending=False).astype(int)
            df_live["組排名"] = df_live.groupby("組別")["平均分"].rank(method="min", ascending=False).astype(int)

            st.markdown("##### 👑 團體總錦標領先班別")
            col_j, col_s = st.columns(2)
            jun_lead = df_live[df_live["組別"] == "初級組 (P1-3)"].sort_values(by="組排名").iloc[0]
            sen_lead = df_live[df_live["組別"] == "高級組 (P4-6)"].sort_values(by="組排名").iloc[0]

            with col_j:
                st.metric(label="🟢 初級組團體錦標 (P1–3) 領先", value=f"{jun_lead['班別']} 班", delta=f"平均分: {jun_lead['平均分']:.3f}")
            with col_s:
                st.metric(label="🟣 高級組團體錦標 (P4–6) 領先", value=f"{sen_lead['班別']} 班", delta=f"平均分: {sen_lead['平均分']:.3f}")

            st.write("---")
            st.markdown("##### 🏅 各年級級際排名榜")
            g_cols = st.columns(3)
            for g_num in range(1, 7):
                g_str = f"{g_num}年級"
                sub_g = df_live[df_live["年級"] == g_str].sort_values(by="級排名").reset_index(drop=True)
                with g_cols[(g_num - 1) % 3]:
                    with st.container(border=True):
                        st.markdown(f"**P{g_num} 年級**")
                        for idx, r in sub_g.iterrows():
                            medal = ["🥇", "🥈", "🥉", "4.", "5."][idx] if idx < 5 else f"{idx+1}."
                            st.write(f"{medal} **{r['班別']}** — {r['平均分']:.3f} 分")

    with tab_event_search:
        st.markdown("##### 🎯 查詢指定場次出賽名單、道次及完賽結果")
        event_select_options = [f"{eid} ｜ {MASTER_EVENTS[eid]}" for eid in sorted(MASTER_EVENTS.keys())]
        chosen_ev_str = st.selectbox("請選擇或搜尋場次編號", event_select_options, key="public_event_select")
        p_eid = int(chosen_ev_str.split(" ｜ ")[0])
        p_ename = chosen_ev_str.split(" ｜ ")[1]

        ev_results = [r for r in t_data.get("results", []) if r.get("event_id") == p_eid]
        ev_qualifiers = t_data.get("qualifiers", {}).get(str(p_eid), [])

        if ev_results:
            st.success(f"🏁 【場次 {p_eid}】{p_ename} —— **賽事已完賽並公布成績**")
            st.markdown("###### 🏆 本場次前 8 名獲獎名冊：")
            r_df = pd.DataFrame(ev_results).sort_values(by="rank")[["rank", "class", "points"]].rename(
                columns={"rank": "名次", "class": "班別", "points": "獲取積分"}
            )
            medals = {1: "🥇 冠軍", 2: "🥈 亞軍", 3: "🥉 季軍", 4: "第 4 名", 5: "第 5 名", 6: "第 6 名", 7: "第 7 名", 8: "第 8 名"}
            r_df["榮銜"] = r_df["名次"].map(medals).fillna("-")
            st.dataframe(r_df[["名次", "榮銜", "班別", "獲取積分"]], hide_index=True, use_container_width=True)
            st.write("---")
        elif ev_qualifiers:
            st.info(f"🔥 【場次 {p_eid}】{p_ename} —— **初賽晉級名單已產生（決賽種子線道已排定）**")
        else:
            st.caption(f"📋 【場次 {p_eid}】{p_ename} —— **選手出賽序與分組道次名冊如下**：")

        meta = EVENT_META.get(p_eid, {})
        if meta.get("type") == "relay":
            sch_relay = load_custom_schedule(p_eid)
            if sch_relay is None: sch_relay = generate_auto_relay_schedule(p_eid, p_ename)
            st.dataframe(sch_relay[["線道", "班別", "第1棒", "第2棒", "第3棒", "第4棒"]], hide_index=True, use_container_width=True)
        elif meta.get("type") == "field":
            sch_field = load_custom_schedule(p_eid)
            if sch_field is None or "姓名" not in sch_field.columns: sch_field = generate_auto_field_schedule(p_eid, p_ename)
            valid_field = sch_field[sch_field["姓名"] != "（尚無報名）"]
            st.dataframe(valid_field[["出場次序", "班別", "學號", "姓名"]], hide_index=True, use_container_width=True)
        elif meta.get("type") == "track" and meta.get("stage") == "heat":
            sch_track = load_custom_schedule(p_eid)
            if sch_track is None or "姓名" not in sch_track.columns: sch_track = generate_auto_track_schedule(p_eid, p_ename)
            track_heats = sorted(sch_track["組別"].unique())
            heat_tabs = st.tabs([f"🏃 {h}" for h in track_heats])
            for h_i, h_nm in enumerate(track_heats):
                with heat_tabs[h_i]:
                    sub_h = sch_track[sch_track["組別"] == h_nm].sort_values(by="線道")
                    valid_track = sub_h[sub_h["姓名"] != "（尚無報名）"]
                    st.dataframe(valid_track[["線道", "班別", "學號", "姓名"]], hide_index=True, use_container_width=True)
        else:
            if meta.get("heat_source_id"):
                if ev_qualifiers:
                    df_q = pd.DataFrame(ev_qualifiers).sort_values(by="lane")
                    st.dataframe(df_q[["lane", "rank", "class", "name", "heat_time"]].rename(
                        columns={"lane": "決賽線道", "rank": "初賽排名", "class": "班別", "name": "姓名", "heat_time": "初賽秒數"}
                    ), hide_index=True, use_container_width=True)
                else:
                    st.warning("⏳ 此場為徑賽決賽，初賽完賽後將即時自動排入決賽種子道次！")
            else:
                sch_track = load_custom_schedule(p_eid)
                if sch_track is None or "姓名" not in sch_track.columns: sch_track = generate_auto_track_schedule(p_eid, p_ename)
                track_heats = sorted(sch_track["組別"].unique())
                for h_nm in track_heats:
                    sub_h = sch_track[sch_track["組別"] == h_nm].sort_values(by="線道")
                    valid_track = sub_h[sub_h["姓名"] != "（尚無報名）"]
                    st.dataframe(valid_track[["線道", "班別", "學號", "姓名"]], hide_index=True, use_container_width=True)

    with tab_results:
        results_list = t_data.get("results", [])
        if not results_list:
            st.info("🕒 目前尚無決賽成績公布，各項決賽正在激烈進行中！")
        else:
            st.markdown("##### 📣 最新出爐頒獎名冊（依項目編號反序排列）")
            rev_events = sorted(list({r["event_id"] for r in results_list}), reverse=True)
            for eid in rev_events:
                ename = MASTER_EVENTS.get(eid, f"場次 {eid}")
                ev_res = [r for r in results_list if r["event_id"] == eid]
                ev_res.sort(key=lambda x: x.get("rank", 99))

                with st.expander(f"🏁 【場次 {eid}】{ename}（點擊查看前 8 名）", expanded=(eid == rev_events[0])):
                    r_df = pd.DataFrame(ev_res)[["rank", "class", "points"]].rename(columns={"rank": "名次", "class": "班別", "points": "得分"})
                    medals = {1: "🥇 冠軍", 2: "🥈 亞軍", 3: "🥉 季軍", 4: "殿軍 (第4名)", 5: "第 5 名", 6: "第 6 名", 7: "第 7 名", 8: "第 8 名"}
                    r_df["榮銜"] = r_df["名次"].map(medals).fillna("-")
                    st.dataframe(r_df[["名次", "榮銜", "班別", "得分"]], hide_index=True, use_container_width=True)

    with tab_stu_search:
        st.markdown("##### 🔎 輸入學生姓名或學號，秒查孩子參賽項目與道次")
        if df_stu is None:
            st.warning("⚠️ 名冊建置中，請稍後查詢。")
        else:
            c_s1, c_s2 = st.columns([1, 2])
            with c_s1: search_class = st.selectbox("按班別篩選", ["-- 全部班別 --"] + sorted(df_stu["班別"].unique()), key="pub_search_class")
            with c_s2: search_name = st.text_input("輸入學生姓名／學號關鍵字", placeholder="例如：陳大文、03", key="pub_search_name")

            target_classes = sorted(df_stu["班別"].unique()) if search_class == "-- 全部班別 --" else [search_class]

            all_found = []
            for c_nm in target_classes:
                entries, _ = compile_single_class_entries(c_nm)
                for en in entries:
                    if en["項目"] != "-- 不參賽 --":
                        all_found.append({
                            "班別": c_nm, "學號": en["學號"], "姓名": en["姓名"],
                            "性別": en["性別"], "項目": en["項目"], "場次": en["場次"],
                            "組別": en["組別"], "線道": en["線道"], "出場排序": en["排序"]
                        })

            df_query = pd.DataFrame(all_found)
            if search_name.strip() and not df_query.empty:
                df_query = df_query[df_query["姓名"].str.contains(search_name.strip(), na=False) | df_query["學號"].str.contains(search_name.strip(), na=False)]

            if df_query.empty: st.info("查無符合條件的參賽記錄。")
            else:
                st.caption(f"共找到 {len(df_query)} 筆參賽記錄：")
                st.dataframe(df_query, hide_index=True, use_container_width=True)

    with tab_schedule:
        st.markdown("##### 📋 大會全日賽程進度總覽")
        finished_ids = {r["event_id"] for r in t_data.get("results", [])}
        qual_ids = {int(k) for k in t_data.get("qualifiers", {}).keys()}

        sch_rows = []
        for eid, ename in sorted(MASTER_EVENTS.items()):
            if eid in finished_ids: status = "✅ 已完賽 (已計分)"
            elif eid in qual_ids: status = "🔥 決賽名單已產生 (待賽)"
            elif EVENT_META.get(eid, {}).get("stage") == "heat": status = "🏃 徑賽初賽"
            elif EVENT_META.get(eid, {}).get("type") == "field": status = "🎯 田賽決賽"
            elif EVENT_META.get(eid, {}).get("type") == "relay": status = "🎽 班際接力決賽"
            else: status = "⏳ 等待初賽結果"
            sch_rows.append({"場次": eid, "項目名稱": ename, "目前進度": status})

        st.dataframe(pd.DataFrame(sch_rows), hide_index=True, use_container_width=True)

    st.markdown("---")
    st.caption("ℹ️ 本看板資料與大會計分中樞即時連線 ｜ 基督教聖約教會堅樂小學 大會秘書處")

# =====================================================================
# 主程式入口與路由控制
# =====================================================================
cfg = get_config()

if "df_students" not in st.session_state:
    saved_df = load_saved_students()
    if saved_df is not None: st.session_state["df_students"] = saved_df
elif st.session_state["df_students"] is not None:
    st.session_state["df_students"] = normalize_students_df(st.session_state["df_students"])

is_public_mode = st.query_params.get("mode") == "public"

if is_public_mode:
    render_spectator_dashboard(cfg)
else:
    st.sidebar.title("🏃 陸運會行政平台")
    st.sidebar.caption(f"{cfg['school_name']}\n{cfg['session_title']}")

    gas_active = bool(cfg.get("gas_api_url", "").strip())
    if gas_active:
        st.sidebar.success("🟢 Google 雲端全量自動同步中")
        if st.sidebar.button("🔄 立即從雲端重新載入最新資料", use_container_width=True):
            with st.spinner("正在從 Google Drive 同步最新資料..."):
                if pull_full_state_from_cloud(force=True):
                    st.session_state["q_ver"] = st.session_state.get("q_ver", 0) + 1
                    st.toast("✅ 已從雲端同步最新設定與名冊！")
                    st.rerun()
                else:
                    st.sidebar.error("⚠️ 雲端同步失敗，請檢查 GAS 部署權限與網址")
    else:
        st.sidebar.warning("🟠 未設定雲端網址（重啟會清空資料）")

    if "df_students" in st.session_state:
        stu_count = len(st.session_state["df_students"])
        st.sidebar.success(f"🟢 已載入學生名冊 ({stu_count} 人)")
    else:
        st.sidebar.warning("🟠 尚未建立學生名冊")

    menu = st.sidebar.radio(
        "功能模組導航",
        [
            "👀 現場公眾看板 (家長/學生唯讀)",
            "1. 體育科主任：比賽項目管理與配額設定",
            "2. 班主任：學生選拔報名登記",
            "3. 自動排線與主任線上微調",
            "4. 一鍵匯出 Word 秩序冊",
            "5. 現場成績錄入與班名次統計",
            "⚙️ 大會全域設定"
        ]
    )

    if menu == "👀 現場公眾看板 (家長/學生唯讀)":
        render_spectator_dashboard(cfg)

    # ----------------------------------------------------
    # 模組 1：比賽項目管理 (新增/修改/刪除) ＋ 配額設定
    # ----------------------------------------------------
    elif menu == "1. 體育科主任：比賽項目管理與配額設定":
        st.title("⚙️ 體育科主任：比賽項目自訂維護與各班配額")

        if "quota_saved_banner" in st.session_state:
            st.success(st.session_state.pop("quota_saved_banner"))

        has_students = "df_students" in st.session_state
        with st.expander("📂 學生名冊管理（上傳一次永久儲存並同步雲端）", expanded=not has_students):
            up_ver = st.session_state.get("stu_up_ver", 0)
            uploaded_file = st.file_uploader(
                "上傳全校學生名冊 Excel/CSV (含欄位：班別、學號、姓名、性別)",
                type=["xlsx", "csv"],
                key=f"stu_uploader_{up_ver}"
            )
            if uploaded_file:
                raw_df = pd.read_excel(uploaded_file) if uploaded_file.name.endswith(".xlsx") else pd.read_csv(uploaded_file)
                new_df = normalize_students_df(raw_df)
                required_cols = {"班別", "學號", "姓名", "性別"}
                missing_cols = required_cols - set(new_df.columns)
                if missing_cols:
                    st.error(f"❌ 上傳檔案缺少必要欄位：{', '.join(sorted(missing_cols))}（需包含：班別、學號、姓名、性別）")
                else:
                    synced = save_students_to_disk(new_df)
                    st.session_state["stu_up_ver"] = up_ver + 1
                    if synced:
                        st.session_state["quota_saved_banner"] = f"🎉 學生名冊已永久儲存並同步至 Google Drive，共 {len(new_df)} 人！"
                    else:
                        st.session_state["quota_saved_banner"] = f"✅ 學生名冊已儲存於本機（共 {len(new_df)} 人），但雲端同步未成功，請檢查 GAS 設定。"
                    st.rerun()

            if has_students:
                c_info, c_del = st.columns([4, 1])
                with c_info: st.caption(f"目前儲存檔案：`{STUDENTS_FILE}` ｜ 學生人數：{len(st.session_state['df_students'])} 人")
                with c_del:
                    if st.button("🗑️ 清除現存名單"):
                        if os.path.exists(STUDENTS_FILE): os.remove(STUDENTS_FILE)
                        del st.session_state["df_students"]
                        push_full_state_to_cloud()
                        st.rerun()

        target_grade = st.radio("選擇操作年級", [1, 2, 3, 4, 5, 6], horizontal=True, format_func=lambda x: f"{x}年級")
        _, relay_title_name = get_grade_relay_info(target_grade)

        m1_tab_titles = [
            "📋 比賽項目維護 (新增/修改/刪除)",
            "👦 男子組名額設定",
            "👧 女子組名額設定",
            f"🎽 班際 {relay_title_name} 選項設定"
        ]
        m1_tabs = st.tabs(m1_tab_titles)

        # 分頁 0：比賽項目自訂維護
        with m1_tabs[0]:
            st.subheader(f"📋 {target_grade} 年級比賽項目管理中樞")
            events_list = load_events_config()
            curr_grade_events = [ev for ev in events_list if int(ev["grade"]) == target_grade]

            if curr_grade_events:
                overview_rows = []
                for ev in curr_grade_events:
                    overview_rows.append({
                        "項目名稱": ev["name"],
                        "類別": ev["category"],
                        "性別": ev["gender"],
                        "賽制": ev["format"],
                        "初賽編號": str(ev["heat_id"]) if ev.get("heat_id") else "—",
                        "決賽編號": str(ev["final_id"]) if ev.get("final_id") else "—"
                    })
                st.dataframe(pd.DataFrame(overview_rows), hide_index=True, use_container_width=True)

            sub_tabs = st.tabs(["➕ 新增比賽項目", "✏️ 修改現有項目", "🗑️ 刪除項目與系統重置"])

            with sub_tabs[0]:
                st.markdown("##### ➕ 新增項目（類別 ➔ 性別 ➔ 賽制 ➔ 自動生成場次編號）")
                c1, c2, c3, c4 = st.columns(4)
                with c1:
                    add_name = st.text_input("項目名稱", placeholder="例如：50米跑、擲豆袋、立定跳高", key=f"add_nm_{target_grade}")
                with c2:
                    add_cat = st.selectbox("項目類別", ["徑賽", "田賽", "接力賽"], key=f"add_cat_{target_grade}")
                with c3:
                    if add_cat == "接力賽":
                        add_gender = st.selectbox("性別組別", ["混合", "男", "女"], key=f"add_gen_{target_grade}")
                    else:
                        add_gender = st.selectbox("性別組別", ["男", "女"], key=f"add_gen_{target_grade}")
                with c4:
                    if add_cat == "徑賽":
                        add_fmt = st.selectbox("賽制安排", ["初賽->決賽", "直接決賽"], key=f"add_fmt_{target_grade}")
                    else:
                        st.caption("ℹ️ 田賽／接力賽固定為「直接決賽」")
                        add_fmt = "直接決賽"

                auto_h, auto_f = allocate_event_ids(add_cat, add_fmt, events_list)
                if add_fmt == "初賽->決賽":
                    st.success(f"🔢 **系統將自動指派場次編號**：【初賽：場次 {auto_h}】 ➔ 【決賽：場次 {auto_f}】")
                else:
                    st.success(f"🔢 **系統將自動指派場次編號**：【決賽：場次 {auto_f}】")

                if st.button("🚀 確認新增比賽項目", type="primary", key=f"btn_add_{target_grade}"):
                    if not add_name.strip():
                        st.error("❌ 請輸入項目名稱！")
                    else:
                        c_name = add_name.strip()
                        dup = any(ev for ev in curr_grade_events if ev["name"] == c_name and ev["gender"] == add_gender)
                        if dup:
                            st.error(f"❌ {target_grade} 年級已存在【{add_gender}子組 {c_name}】項目！")
                        else:
                            new_entry = {
                                "id": f"ev_{target_grade}_{auto_f}",
                                "grade": target_grade,
                                "name": c_name,
                                "category": add_cat,
                                "gender": add_gender,
                                "format": add_fmt,
                                "heat_id": auto_h,
                                "final_id": auto_f
                            }
                            events_list.append(new_entry)
                            save_events_config(events_list)
                            st.session_state["quota_saved_banner"] = f"🎉 成功新增：{target_grade}年級 {add_gender}子組「{c_name}」並已同步雲端！"
                            st.rerun()

            with sub_tabs[1]:
                st.markdown("##### ✏️ 修改現有比賽項目")
                if not curr_grade_events:
                    st.info("目前尚無項目。")
                else:
                    edit_opts = {ev["id"]: f"【場次 {ev.get('heat_id') or '-'}/{ev.get('final_id') or '-'}】{ev['gender']} {ev['name']} ({ev['category']} ｜ {ev['format']})" for ev in curr_grade_events}
                    sel_edit_id = st.selectbox("請選擇欲修改的項目", list(edit_opts.keys()), format_func=lambda k: edit_opts[k], key=f"sel_ed_{target_grade}")
                    ev_target = next(ev for ev in curr_grade_events if ev["id"] == sel_edit_id)

                    ce1, ce2, ce3, ce4 = st.columns(4)
                    with ce1:
                        ed_nm = st.text_input("項目名稱", value=ev_target["name"], key=f"ed_nm_{sel_edit_id}")
                    with ce2:
                        ed_cat = st.selectbox("項目類別", ["徑賽", "田賽", "接力賽"], index=["徑賽", "田賽", "接力賽"].index(ev_target["category"]), key=f"ed_cat_{sel_edit_id}")
                    with ce3:
                        g_opts = ["混合", "男", "女"] if ed_cat == "接力賽" else ["男", "女"]
                        g_idx = g_opts.index(ev_target["gender"]) if ev_target["gender"] in g_opts else 0
                        ed_gen = st.selectbox("性別組別", g_opts, index=g_idx, key=f"ed_gen_{sel_edit_id}")
                    with ce4:
                        if ed_cat == "徑賽":
                            f_opts = ["初賽->決賽", "直接決賽"]
                            f_idx = f_opts.index(ev_target["format"]) if ev_target["format"] in f_opts else 0
                            ed_fmt = st.selectbox("賽制安排", f_opts, index=f_idx, key=f"ed_fmt_{sel_edit_id}")
                        else:
                            st.caption("ℹ️ 固定為「直接決賽」")
                            ed_fmt = "直接決賽"

                    keep_id = st.checkbox("保留現有場次編號 (若更改了賽制類別，建議取消勾選以自動重配編號)", value=True, key=f"keep_id_{sel_edit_id}")

                    if st.button("💾 儲存修改內容", type="primary", key=f"btn_save_ed_{sel_edit_id}"):
                        if not ed_nm.strip():
                            st.error("項目名稱不得為空！")
                        else:
                            if keep_id and ed_fmt == ev_target["format"] and ed_cat == ev_target["category"]:
                                new_h, new_f = ev_target.get("heat_id"), ev_target.get("final_id")
                            else:
                                new_h, new_f = allocate_event_ids(ed_cat, ed_fmt, events_list, exclude_ev_id=sel_edit_id)

                            for ev in events_list:
                                if ev["id"] == sel_edit_id:
                                    ev["name"] = ed_nm.strip()
                                    ev["category"] = ed_cat
                                    ev["gender"] = ed_gen
                                    ev["format"] = ed_fmt
                                    ev["heat_id"] = new_h
                                    ev["final_id"] = new_f
                                    break
                            save_events_config(events_list)
                            st.session_state["quota_saved_banner"] = f"🎉 項目【{ed_nm}】修改已成功儲存並同步雲端！"
                            st.rerun()

            with sub_tabs[2]:
                st.markdown("##### 🗑️ 刪除項目與系統預設重置")
                if curr_grade_events:
                    del_opts = {ev["id"]: f"【場次 {ev.get('heat_id') or '-'}/{ev.get('final_id') or '-'}】{ev['gender']} {ev['name']}" for ev in curr_grade_events}
                    sel_del_id = st.selectbox("選擇要刪除的項目", list(del_opts.keys()), format_func=lambda k: del_opts[k], key=f"sel_del_{target_grade}")
                    if st.button(f"🗑️ 永久刪除所選項目", key=f"btn_del_{target_grade}"):
                        events_list = [ev for ev in events_list if ev["id"] != sel_del_id]
                        save_events_config(events_list)
                        st.session_state["quota_saved_banner"] = "🗑️ 項目已成功刪除並同步雲端！"
                        st.rerun()

                st.write("---")
                if st.button("🔄 一鍵還原全校預設 78 場次標準項目 (無跳繩/200M，含低年級4x25M接力)", key=f"btn_reset_{target_grade}"):
                    save_events_config(list(DEFAULT_EVENTS))
                    st.session_state["quota_saved_banner"] = "🎉 已完全復原為最新修訂之 78 場次項目架構！"
                    st.rerun()

        # 分頁 1, 2, 3：各班項目配額與接力規則微調
        ev_list = get_ordered_grade_events(target_grade)
        quotas = get_quota_matrix()
        q_ver = st.session_state.get("q_ver", 0)

        if has_students:
            df_stu = st.session_state["df_students"]
            class_stats = df_stu.groupby(["班別", "性別"]).size().unstack(fill_value=0)
            for col in ["男", "女"]:
                if col not in class_stats.columns: class_stats[col] = 0
            classes = sorted([c for c in df_stu["班別"].unique() if str(c).startswith(str(target_grade))])
        else:
            classes = [f"{target_grade}A", f"{target_grade}B", f"{target_grade}C", f"{target_grade}D", f"{target_grade}E"]
            class_stats = pd.DataFrame(index=classes, columns=["男", "女"]).fillna(0)

        with m1_tabs[1]:
            b_rows = []
            for c in classes:
                r = {"班別": c, "男生人數": int(class_stats.loc[c, "男"]) if c in class_stats.index else 0}
                for ev in ev_list: r[ev] = int(quotas.get(f"{c}_男_{ev}", 2))
                b_rows.append(r)
            b_df = pd.DataFrame(b_rows)
            col_cfg_b = {ev: st.column_config.NumberColumn(ev, min_value=0, max_value=20, step=1) for ev in ev_list}
            ed_boys = st.data_editor(b_df, disabled=["班別", "男生人數"], column_config=col_cfg_b, hide_index=True, key=f"b_{target_grade}_{q_ver}", use_container_width=True)

        with m1_tabs[2]:
            g_rows = []
            for c in classes:
                r = {"班別": c, "女生人數": int(class_stats.loc[c, "女"]) if c in class_stats.index else 0}
                for ev in ev_list: r[ev] = int(quotas.get(f"{c}_女_{ev}", 2))
                g_rows.append(r)
            g_df = pd.DataFrame(g_rows)
            col_cfg_g = {ev: st.column_config.NumberColumn(ev, min_value=0, max_value=20, step=1) for ev in ev_list}
            ed_girls = st.data_editor(g_df, disabled=["班別", "女生人數"], column_config=col_cfg_g, hide_index=True, key=f"g_{target_grade}_{q_ver}", use_container_width=True)

        with m1_tabs[3]:
            st.subheader(f"🎽 {target_grade} 年級班際 {relay_title_name} 規則設定")
            c_r1, c_r2 = st.columns(2)
            with c_r1: r_b_min = st.number_input(f"{target_grade}年級 正選男生最低人數", min_value=0, max_value=3, value=int(quotas.get(f"relay_g{target_grade}_min_b", 1)), key=f"rg_b_{target_grade}_{q_ver}")
            with c_r2: r_g_min = st.number_input(f"{target_grade}年級 正選女生最低人數", min_value=0, max_value=3, value=int(quotas.get(f"relay_g{target_grade}_min_g", 1)), key=f"rg_g_{target_grade}_{q_ver}")

            relay_class_status = [{"班別": c, "開放接力報名": bool(quotas.get(f"relay_enabled_{c}", True)), "正選人數": 4, "後備名額 (男女各1)": 2} for c in classes]
            df_rc = pd.DataFrame(relay_class_status)
            ed_relay_class = st.data_editor(df_rc, disabled=["班別", "正選人數", "後備名額 (男女各1)"], hide_index=True, key=f"rc_ed_{target_grade}_{q_ver}", use_container_width=True)

        st.divider()
        c_save_quota, c_export_grade = st.columns([2, 3])

        with c_save_quota:
            if st.button(f"💾 儲存 {target_grade} 年級全部配額設定", type="primary", use_container_width=True):
                for _, r in ed_boys.iterrows():
                    for ev in ev_list: quotas[f"{r['班別']}_男_{ev}"] = int(r[ev])
                for _, r in ed_girls.iterrows():
                    for ev in ev_list: quotas[f"{r['班別']}_女_{ev}"] = int(r[ev])

                quotas[f"relay_g{target_grade}_min_b"] = int(r_b_min)
                quotas[f"relay_g{target_grade}_min_g"] = int(r_g_min)
                for _, r in ed_relay_class.iterrows(): quotas[f"relay_enabled_{r['班別']}"] = bool(r["開放接力報名"])

                synced = save_quota_matrix(quotas)
                st.session_state["q_ver"] = q_ver + 1
                if synced:
                    st.session_state["quota_saved_banner"] = f"🎉 {target_grade} 年級個人賽配額及 {relay_title_name} 規則已成功儲存，並已永久同步至 Google Drive！"
                else:
                    st.session_state["quota_saved_banner"] = f"✅ {target_grade} 年級配額已儲存於本機（雲端同步失敗，請確認 GAS 權限已設為「所有人」並已建立新版本部署）。"
                st.rerun()

        with c_export_grade:
            grade_doc_name = f"{cfg['school_name']}_{cfg['session_title']}_{target_grade}年級各班選拔報名表(標準格式).docx"
            if st.button(f"📄 匯出【{target_grade} 年級】紙本選拔報名表 (.docx - 男女灰底單頁A4)", type="secondary", use_container_width=True):
                with st.spinner(f"正在生成 {target_grade} 年級各班標準報名表..."):
                    build_class_blank_registration_doc(classes, cfg["school_name"], cfg["session_title"], grade_doc_name)
                    with open(grade_doc_name, "rb") as fp:
                        st.session_state[f"grade_reg_bytes_{target_grade}"] = fp.read()
                    st.success(f"🎉 {target_grade} 年級標準報名表生成完成！請點擊下方下載：")

        if f"grade_reg_bytes_{target_grade}" in st.session_state:
            st.download_button(
                label=f"📥 下載【{target_grade} 年級】選拔報名表 (含名額與灰底隔離) (.docx)",
                data=st.session_state[f"grade_reg_bytes_{target_grade}"],
                file_name=grade_doc_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )

        st.write("---")
        st.subheader("🏫 全校 24 班選拔報名表套裝（體育科主任分發專用）")
        all_blank_doc_name = f"{cfg['school_name']}_{cfg['session_title']}_全校24班選拔報名表套裝(標準男女灰底版).docx"
        if st.button("🖨️ 一鍵生成全校 24 班報名表套裝 (.docx - 每班獨立一頁)", type="primary"):
            if not has_students:
                st.warning("⚠️ 請先在上方上傳學生名冊！")
            else:
                with st.spinner("正在為全校 24 班載入學生名冊與核定配額..."):
                    all_cl = sorted(df_stu["班別"].unique())
                    build_class_blank_registration_doc(all_cl, cfg["school_name"], cfg["session_title"], all_blank_doc_name)
                    with open(all_blank_doc_name, "rb") as fp:
                        st.session_state["all_blank_reg_bytes"] = fp.read()
                    st.success("🎉 全校 24 班報名表套裝已排版完成！請點擊下方按鈕下載：")

        if "all_blank_reg_bytes" in st.session_state:
            st.download_button(
                label="📥 下載全校 24 班標準選拔報名表套裝 (.docx)",
                data=st.session_state["all_blank_reg_bytes"],
                file_name=all_blank_doc_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

    # ----------------------------------------------------
    # 模組 2：班主任登記
    # ----------------------------------------------------
    elif menu == "2. 班主任：學生選拔報名登記":
        st.title("👨‍🏫 班主任：學生選拔報名登記")
        if "df_students" not in st.session_state:
            st.warning("⚠️ 系統尚未建立學生名冊，請先在「模組 1」上傳學生名冊！")
        else:
            df_stu = st.session_state["df_students"]
            all_classes = sorted(df_stu["班別"].unique())
            c_pick = st.selectbox("請選擇登記班別", all_classes)
            grade = int(c_pick[0]) if c_pick[0].isdigit() else 1
            class_df = df_stu[df_stu["班別"] == c_pick].sort_values(by="學號")
            quotas = get_quota_matrix()
            relay_eid, relay_item_name = get_grade_relay_info(grade)

            saved_reg = load_class_reg(c_pick)
            saved_reg_map = {str(r["學號"]): r["項目"] for r in saved_reg}

            c_hdr, c_single_dl = st.columns([3, 2])
            with c_hdr: st.caption(f"目前班別：{c_pick} ｜ 學生人數：{len(class_df)} 人")
            with c_single_dl:
                s_b_name = f"{cfg['school_name']}_{cfg['session_title']}_{c_pick}_選拔報名表(單頁A4).docx"
                if st.button(f"🖨️ 下載【{c_pick}】紙本報名表格 (.docx)"):
                    build_class_blank_registration_doc([c_pick], cfg["school_name"], cfg["session_title"], s_b_name)
                    with open(s_b_name, "rb") as fp:
                        st.download_button(
                            label=f"📥 儲存 {c_pick} 報名表 (.docx)",
                            data=fp.read(),
                            file_name=s_b_name,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        )

            tabs = st.tabs(["個人項目報名", f"🎽 班際 {relay_item_name}"])

            with tabs[0]:
                st.subheader(f"📌 {c_pick} 個人項目登記（每人限報最多 1 項）")
                events = get_ordered_grade_events(grade)

                current_selections = {}
                for _, s in class_df.iterrows():
                    sid = str(s["學號"])
                    k = f"reg_{c_pick}_{sid}"
                    raw_val = st.session_state.get(k, saved_reg_map.get(sid, "-- 不參賽 --"))
                    cur_val = raw_val if raw_val in events else "-- 不參賽 --"
                    current_selections[sid] = cur_val

                live_counts = {"男": {ev: 0 for ev in events}, "女": {ev: 0 for ev in events}}
                invalid_gender_rows = []
                for _, s in class_df.iterrows():
                    sid = str(s["學號"])
                    g = normalize_gender(s["性別"])
                    if g not in live_counts:
                        invalid_gender_rows.append(f"{sid}號 {s['姓名']}（性別：{s['性別']}）")
                        continue
                    cur_val = current_selections.get(sid, "-- 不參賽 --")
                    if cur_val in events: live_counts[g][cur_val] += 1

                if invalid_gender_rows:
                    st.warning("⚠️ 以下學生性別格式無法辨識（應為「男」或「女」），請檢查名冊：" + "、".join(invalid_gender_rows))

                st.markdown("##### 📊 本班各項目名額即時動態看板：")
                board_tabs = st.tabs(["👦 男子組名額狀態", "👧 女子組名額狀態"])
                for g_idx, g_name in enumerate(["男", "女"]):
                    with board_tabs[g_idx]:
                        cols = st.columns(len(events))
                        for idx, ev in enumerate(events):
                            c_used = live_counts[g_name][ev]
                            c_max = int(quotas.get(f"{c_pick}_{g_name}_{ev}", 2))
                            c_remain = c_max - c_used
                            with cols[idx]:
                                if c_used >= c_max: st.warning(f"**{ev}**\n\n**{c_used} / {c_max}** (滿額 🔒)")
                                else: st.success(f"**{ev}**\n\n**{c_used} / {c_max}**\n\n*(剩 {c_remain} 席 🟢)*")

                st.write("---")
                records_to_save = []

                for _, s in class_df.iterrows():
                    sid, name, g = str(s["學號"]), str(s["姓名"]), normalize_gender(s["性別"])
                    if g not in live_counts:
                        st.warning(f"⚠️ 【{sid}號】{name} 性別為「{s['性別']}」，略過顯示，請修正學生名冊。")
                        continue
                    cur_chosen = current_selections.get(sid, "-- 不參賽 --")

                    available_events = []
                    for ev in events:
                        max_limit = int(quotas.get(f"{c_pick}_{g}_{ev}", 2))
                        others_taken = live_counts[g][ev] - (1 if cur_chosen == ev else 0)
                        if others_taken < max_limit: available_events.append(ev)

                    opts = ["-- 不參賽 --"] + available_events
                    if cur_chosen in events and cur_chosen not in opts: opts.append(cur_chosen)

                    init_idx = opts.index(cur_chosen) if cur_chosen in opts else 0

                    c_stu, c_status = st.columns([3, 2])
                    with c_stu:
                        chosen_ev = st.selectbox(f"【{sid}號】{name} ({g})", options=opts, index=init_idx, key=f"reg_{c_pick}_{sid}")
                    with c_status:
                        st.write("")
                        st.write("")
                        if chosen_ev != "-- 不參賽 --":
                            u = live_counts[g][chosen_ev]
                            m = int(quotas.get(f"{c_pick}_{g}_{chosen_ev}", 2))
                            if u == m: st.caption(f"🔒 【{g}子{chosen_ev}】滿額 ({u}/{m})")
                            else: st.caption(f"✅ 【{g}子{chosen_ev}】有效 ({u}/{m}，剩 {m-u} 席)")
                            records_to_save.append({"班別": c_pick, "學號": sid, "姓名": name, "性別": g, "項目": chosen_ev})
                        else:
                            st.caption("⚪ 未選報個人賽")

                st.write("---")
                c_save_reg, c_print_class = st.columns(2)
                with c_save_reg:
                    if st.button(f"💾 儲存 {c_pick} 個人賽報名名單", type="primary", use_container_width=True):
                        synced = save_class_reg(c_pick, records_to_save)
                        if synced:
                            st.success(f"🎉 {c_pick} 個人賽報名名冊已成功儲存並同步至雲端！（共登記 {len(records_to_save)} 人次）")
                        else:
                            st.warning(f"✅ {c_pick} 已存於本機（共 {len(records_to_save)} 人次），但雲端同步失敗，請檢查 GAS 權限。")

                with c_print_class:
                    class_doc_name = f"{cfg['school_name']}_{cfg['session_title']}_{c_pick}_參賽道次排序名單.docx"
                    if st.button(f"📄 產生【{c_pick}】參賽名冊與道次排序表 (.docx)", type="secondary", use_container_width=True):
                        with st.spinner(f"正在編排 {c_pick} 學生出賽場次、組別與線道..."):
                            build_class_entry_doc([c_pick], cfg["school_name"], cfg["session_title"], class_doc_name)
                            with open(class_doc_name, "rb") as fp:
                                st.session_state[f"class_entry_bytes_{c_pick}"] = fp.read()
                            st.success(f"🎉 {c_pick} 參賽名冊已排版完成！請點擊下方按鈕下載：")

                if f"class_entry_bytes_{c_pick}" in st.session_state:
                    st.download_button(
                        label=f"📥 下載【{c_pick}】參賽資料與道次排序表 (.docx)",
                        data=st.session_state[f"class_entry_bytes_{c_pick}"],
                        file_name=class_doc_name,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )

            with tabs[1]:
                st.subheader(f"🎽 {c_pick} 班際 {relay_item_name} 名單（【場次 {relay_eid}】棒次自選 + 彈性比例）")
                min_b = int(quotas.get(f"relay_g{grade}_min_b", cfg.get("relay_min_boys", 1)))
                min_g = int(quotas.get(f"relay_g{grade}_min_g", cfg.get("relay_min_girls", 1)))
                st.info(f"📋 **大會規則**：4 位正選中，男生最少 **{min_b}** 人，女生最少 **{min_g}** 人。棒次完全自由自選。")

                saved_relay = load_class_relay(c_pick) or {}
                saved_legs = saved_relay.get("legs", ["", "", "", ""])

                names_opts = ["-- 請選擇 --"] + [f"{r['學號']}號 {r['姓名']} ({r['性別']})" for _, r in class_df.iterrows()]

                def get_leg_default_idx(leg_idx):
                    if leg_idx < len(saved_legs):
                        target = saved_legs[leg_idx]
                        for idx, opt in enumerate(names_opts):
                            if target and target in opt: return idx
                    return 0

                col1, col2, col3, col4 = st.columns(4)
                with col1: l1 = st.selectbox("🏃 第 1 棒", names_opts, index=get_leg_default_idx(0), key=f"leg1_{c_pick}")
                with col2: l2 = st.selectbox("🏃 第 2 棒", names_opts, index=get_leg_default_idx(1), key=f"leg2_{c_pick}")
                with col3: l3 = st.selectbox("🏃 第 3 棒", names_opts, index=get_leg_default_idx(2), key=f"leg3_{c_pick}")
                with col4: l4 = st.selectbox("🏃 第 4 棒", names_opts, index=get_leg_default_idx(3), key=f"leg4_{c_pick}")

                st.write("---")
                c_sb, c_sg = st.columns(2)
                b_pool = ["-- 無 --"] + [f"{r['學號']}號 {r['姓名']}" for _, r in class_df[class_df["性別"] == "男"].iterrows()]
                g_pool = ["-- 無 --"] + [f"{r['學號']}號 {r['姓名']}" for _, r in class_df[class_df["性別"] == "女"].iterrows()]

                sb_def_idx = b_pool.index(saved_relay.get("sub_b")) if saved_relay.get("sub_b") in b_pool else 0
                sg_def_idx = g_pool.index(saved_relay.get("sub_g")) if saved_relay.get("sub_g") in g_pool else 0

                with c_sb: sub_b = st.selectbox("男子後備 (1名)", b_pool, index=sb_def_idx, key=f"sub_b_{c_pick}")
                with c_sg: sub_g = st.selectbox("女子後備 (1名)", g_pool, index=sg_def_idx, key=f"sub_g_{c_pick}")

                chosen_legs = [x for x in [l1, l2, l3, l4] if x != "-- 請選擇 --"]
                if len(chosen_legs) == 4:
                    if len(set(chosen_legs)) < 4:
                        st.error("❌ 錯誤：同一位學生不可重複兼任多個棒次！")
                    else:
                        b_cnt = sum(1 for x in chosen_legs if "(男)" in x)
                        g_cnt = sum(1 for x in chosen_legs if "(女)" in x)
                        if b_cnt >= min_b and g_cnt >= min_g:
                            st.success(f"✅ 名單合規！陣容：{b_cnt} 男 {g_cnt} 女。")
                            if st.button("💾 儲存接力名單", key=f"save_relay_{c_pick}"):
                                synced = save_class_relay(c_pick, {
                                    "legs": [x.split(" ")[1].replace("(", "").replace(")", "").replace("男", "").replace("女", "") for x in chosen_legs],
                                    "sub_b": sub_b,
                                    "sub_g": sub_g
                                })
                                if synced:
                                    st.success(f"🎉 {c_pick} {relay_item_name} 隊伍名單已成功儲存並同步至雲端！")
                                else:
                                    st.warning(f"✅ {c_pick} 接力名單已存於本機，但雲端同步失敗，請檢查 GAS 設定。")
                        else:
                            st.error(f"❌ 性別比例不符合規定！目前選擇：{b_cnt} 男、{g_cnt} 女。（規定：男生至少 {min_b} 人，女生至少 {min_g} 人）")
                else:
                    st.warning("⚠️ 請完整指定第 1 至第 4 棒選手。")

    # ----------------------------------------------------
    # 模組 3：自動排線與主任線上微調
    # ----------------------------------------------------
    elif menu == "3. 自動排線與主任線上微調":
        st.title("⚙️ 體育科主任：自動排線與線上微調")
        event_options = [f"{eid} ｜ {mname}" for eid, mname in sorted(MASTER_EVENTS.items())]
        selected_event_str = st.selectbox("🎯 請選擇要檢視或微調的場次", event_options)

        sel_eid = int(selected_event_str.split(" ｜ ")[0])
        sel_ename = selected_event_str.split(" ｜ ")[1]
        meta = EVENT_META.get(sel_eid, {})

        c_m3_title, c_m3_print = st.columns([3, 1])
        with c_m3_title: st.write(f"### 🎯 【場次 {sel_eid}】{sel_ename}")
        with c_m3_print:
            single_doc_name = f"裁判記錄表_場次{sel_eid}_{sel_ename}.docx"
            if st.button(f"🖨️ 產生【場次 {sel_eid}】裁判記錄紙", type="secondary"):
                single_ev_data = [ev for ev in auto_compile_events_from_database() if str(ev["id"]) == str(sel_eid)]
                if single_ev_data:
                    build_score_sheets_doc(single_ev_data, cfg["school_name"], cfg["session_title"], single_doc_name)
                    with open(single_doc_name, "rb") as fp:
                        st.download_button(
                            label=f"📥 下載場次 {sel_eid} 記錄紙 (.docx)",
                            data=fp.read(),
                            file_name=single_doc_name,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        )

        if meta.get("type") == "relay":
            st.info("💡 規則：A班-3線、B班-4線、C班-5線、D班-6線、E班-7線。棒次自動同步各班提交之名單。")
            custom_df = load_custom_schedule(sel_eid)
            if custom_df is None or st.button("🔄 重新從各班報名同步最新接力棒次"):
                custom_df = generate_auto_relay_schedule(sel_eid, sel_ename)

            edited_relay = st.data_editor(custom_df, hide_index=True, use_container_width=True)
            if st.button(f"🚀 確認定稿並儲存【場次 {sel_eid}】接力排線", type="primary"):
                save_custom_schedule(sel_eid, edited_relay)
                st.success(f"🎉 【場次 {sel_eid}】接力名單已正式定稿並同步雲端！")

        elif meta.get("type") == "field":
            st.info("💡 規則：全級選手依「班別＋學號」遞增嚴格排序為出場次序 1 至 N。")
            custom_df = load_custom_schedule(sel_eid)
            if custom_df is None or st.button("🔄 重新從各班報名名冊一鍵自動排序"):
                custom_df = generate_auto_field_schedule(sel_eid, sel_ename)

            edited_field = st.data_editor(
                custom_df,
                column_config={
                    "出場次序": st.column_config.NumberColumn(min_value=1, step=1),
                    "班別": st.column_config.TextColumn(disabled=True),
                    "學號": st.column_config.TextColumn(disabled=True),
                    "姓名": st.column_config.TextColumn(disabled=True),
                },
                hide_index=True,
                use_container_width=True
            )
            if st.button(f"🚀 確認定稿並儲存【場次 {sel_eid}】田賽出場次序", type="primary"):
                save_custom_schedule(sel_eid, edited_field.sort_values(by="出場次序").reset_index(drop=True))
                st.success(f"🎉 【場次 {sel_eid}】田賽次序已定稿並同步雲端！")

        elif meta.get("type") == "track" and (meta.get("stage") == "heat" or not meta.get("heat_source_id")):
            st.info("💡 規則：A班-1線、B班-2線、C班-3線、D班-4線、E班-5線。主任可直接在下表自由修改「組別」與「線道 (1–8)」，系統會即時檢查各組線道是否衝突。")

            if f"sch_saved_msg_{sel_eid}" in st.session_state:
                st.success(st.session_state.pop(f"sch_saved_msg_{sel_eid}"))

            sch_ver = st.session_state.get(f"sch_ver_{sel_eid}", 0)

            if st.button("🔄 重新從各班報名名冊一鍵自動排線", key=f"btn_reset_sch_{sel_eid}"):
                st.session_state[f"sch_draft_{sel_eid}"] = generate_auto_track_schedule(sel_eid, sel_ename)
                st.session_state[f"sch_ver_{sel_eid}"] = sch_ver + 1
                st.rerun()

            if f"sch_draft_{sel_eid}" in st.session_state:
                custom_df = st.session_state[f"sch_draft_{sel_eid}"].copy()
            else:
                custom_df = load_custom_schedule(sel_eid)
                if custom_df is None:
                    custom_df = generate_auto_track_schedule(sel_eid, sel_ename)

            def _heat_sort_key(val):
                s = str(val)
                digits = "".join(ch for ch in s if ch.isdigit())
                return (0, int(digits), s) if digits else (1, 0, s)

            custom_df = custom_df.copy()
            custom_df["_h_sort"] = custom_df["組別"].apply(_heat_sort_key)
            custom_df = custom_df.sort_values(by=["_h_sort", "線道"]).drop(columns=["_h_sort"]).reset_index(drop=True)

            existing_heats = sorted(custom_df["組別"].dropna().astype(str).unique().tolist(), key=_heat_sort_key)
            max_heat_num = max(
                [int("".join(ch for ch in h if ch.isdigit())) for h in existing_heats if any(ch.isdigit() for ch in h)] or [2]
            )
            heat_options = sorted(
                list(dict.fromkeys(existing_heats + [f"組別{i}" for i in range(1, max(max_heat_num + 2, 5))])),
                key=_heat_sort_key
            )

            edited_track = st.data_editor(
                custom_df[["組別", "線道", "班別", "學號", "姓名"]],
                column_config={
                    "組別": st.column_config.SelectboxColumn("組別 (可換組)", options=heat_options, required=True),
                    "線道": st.column_config.NumberColumn("線道 (1-8)", min_value=1, max_value=8, step=1, required=True),
                    "班別": st.column_config.TextColumn(disabled=True),
                    "學號": st.column_config.TextColumn(disabled=True),
                    "姓名": st.column_config.TextColumn(disabled=True),
                },
                hide_index=True,
                use_container_width=True,
                key=f"sch_track_all_{sel_eid}_{sch_ver}"
            )

            has_conflict = False
            valid_runners = edited_track[edited_track["姓名"] != "（尚無報名）"].copy()

            if valid_runners["組別"].isna().any() or (valid_runners["組別"].astype(str).str.strip() == "").any() or valid_runners["線道"].isna().any():
                st.error("❌ 警告：有選手的「組別」或「線道」尚未填寫，請補齊後再儲存。")
                has_conflict = True
            else:
                for h_name in sorted(valid_runners["組別"].astype(str).unique(), key=_heat_sort_key):
                    sub_v = valid_runners[valid_runners["組別"].astype(str) == h_name]
                    dups = sub_v["線道"].astype(int).value_counts()
                    c_lanes = sorted(dups[dups > 1].index.tolist())
                    if c_lanes:
                        st.error(f"❌ 警告：【{h_name}】的第 {c_lanes} 線道有重複選手！請調開線道或更換組別。")
                        has_conflict = True

            preview_heats = sorted(edited_track["組別"].dropna().astype(str).unique(), key=_heat_sort_key)
            if preview_heats:
                st.markdown("##### 👀 各組道次即時預覽")
                prev_tabs = st.tabs([f"📋 {h}（{len(valid_runners[valid_runners['組別'].astype(str) == h])}人）" for h in preview_heats])
                for p_idx, h_name in enumerate(preview_heats):
                    with prev_tabs[p_idx]:
                        sub_p = edited_track[edited_track["組別"].astype(str) == h_name].sort_values(by="線道")
                        st.dataframe(sub_p[["線道", "班別", "學號", "姓名"]], hide_index=True, use_container_width=True)

            if not has_conflict:
                st.success("✅ 所有組別與線道設定良好，無重複衝突。")
                if st.button(f"🚀 確認定稿並儲存【場次 {sel_eid}】排線", type="primary", key=f"save_track_{sel_eid}"):
                    to_save = edited_track.copy()
                    to_save["線道"] = pd.to_numeric(to_save["線道"], errors="coerce").fillna(1).astype(int)
                    to_save["_h_sort"] = to_save["組別"].apply(_heat_sort_key)
                    to_save = to_save.sort_values(by=["_h_sort", "線道"]).drop(columns=["_h_sort"]).reset_index(drop=True)
                    synced = save_custom_schedule(sel_eid, to_save)
                    st.session_state.pop(f"sch_draft_{sel_eid}", None)
                    st.session_state[f"sch_ver_{sel_eid}"] = sch_ver + 1
                    if synced:
                        st.session_state[f"sch_saved_msg_{sel_eid}"] = f"🎉 【場次 {sel_eid}】徑賽分組排線已定稿並同步雲端！"
                    else:
                        st.session_state[f"sch_saved_msg_{sel_eid}"] = f"✅ 【場次 {sel_eid}】排線已存於本機（雲端同步失敗，請檢查 GAS 設定）。"
                    st.rerun()
        else:
            st.subheader(f"🏁 【場次 {sel_eid}】{sel_ename} 決賽道次")
            t_data_temp = get_tournament_results()
            qual_list = t_data_temp.get("qualifiers", {}).get(str(sel_eid), [])
            if qual_list:
                st.success("📋 已成功載入初賽晉級之 8 強選手，道次已按大會種子順序 (3,4,5,6,7,2,1,8) 排定：")
                df_q_preview = pd.DataFrame(qual_list).sort_values(by="lane")
                st.dataframe(df_q_preview[["lane", "rank", "class", "name", "heat_time"]].rename(
                    columns={"lane": "線道", "rank": "初賽名次", "class": "班別", "name": "姓名", "heat_time": "初賽秒數"}
                ), hide_index=True, use_container_width=True)
            else:
                st.info("💡 此場為徑賽決賽，道次將在初賽成績錄入完畢後，由系統自動依種子規則 (3,4,5,6,7,2,1,8) 自動產生！")

    # ----------------------------------------------------
    # 模組 4：一鍵匯出 Word 秩序冊與各類報表
    # ----------------------------------------------------
    elif menu == "4. 一鍵匯出 Word 秩序冊":
        st.title("📄 匯出全校比賽程序秩序冊、裁判執法表與班別名冊")
        st.write(f"當前大會抬頭：**{cfg['school_name']}** ｜ **{cfg['session_title']}**")

        st.subheader("📘 大會程序秩序冊（全校完整賽程編排）")
        out_doc_name = f"{cfg['school_name']}_{cfg['session_title']}_陸運會程序.docx"

        if st.button("🚀 一鍵自動排線並生成 Word 秩序冊", type="primary"):
            with st.spinner("正在自動排線並編排 Word 秩序冊中，請稍候..."):
                auto_events = auto_compile_events_from_database()
                build_word_document(auto_events, cfg["school_name"], cfg["session_title"], out_doc_name)
                with open(out_doc_name, "rb") as fp: st.session_state["generated_docx_bytes"] = fp.read()
                st.success("🎉 Word 秩序冊已成功全自動編排完成！請點擊下方按鈕下載：")

        if "generated_docx_bytes" in st.session_state:
            st.download_button(
                label="📥 點擊下載完整 Word 秩序冊 (.docx)",
                data=st.session_state["generated_docx_bytes"],
                file_name=out_doc_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

        st.write("---")
        st.subheader("📋 裁判執法夾板記錄表（賽前批次匯出：非晉級決賽項目）")
        st.info("💡 **賽前夾板列印專用**：匯出已確定出賽名單之初賽、田賽與全校接力項目。徑賽決賽請於現場初賽完賽後在『模組 5』即時印出。")

        all_sheets_doc_name = f"{cfg['school_name']}_{cfg['session_title']}_賽前裁判執法記錄表套裝.docx"

        if st.button("🖨️ 一鍵生成賽前裁判記錄表套裝 (.docx)", type="primary"):
            with st.spinner("正在篩選並排版賽前裁判記錄表..."):
                all_events = auto_compile_events_from_database()
                filtered_events = [ev for ev in all_events if not (EVENT_META.get(int(ev["id"]), {}).get("stage") == "final" and EVENT_META.get(int(ev["id"]), {}).get("heat_source_id"))]
                build_score_sheets_doc(filtered_events, cfg["school_name"], cfg["session_title"], all_sheets_doc_name)
                with open(all_sheets_doc_name, "rb") as fp: st.session_state["generated_all_sheets_docx"] = fp.read()
                st.success("🎉 賽前裁判記錄表已成功生成！請點擊下方按鈕下載：")

        if "generated_all_sheets_docx" in st.session_state:
            st.download_button(
                label="📥 下載賽前裁判執法記錄表套裝 (.docx)",
                data=st.session_state["generated_all_sheets_docx"],
                file_name=all_sheets_doc_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

        st.write("---")
        st.subheader("🏫 各班參賽通知名冊（全校 24 班打包套裝）")
        all_class_doc_name = f"{cfg['school_name']}_{cfg['session_title']}_全校各班參賽道次名冊套裝.docx"

        if st.button("🖨️ 一鍵生成全校 24 班參賽名單套裝 (.docx - 每班獨立一頁)", type="primary"):
            if "df_students" not in st.session_state:
                st.warning("⚠️ 請先載入學生名冊！")
            else:
                with st.spinner("正在為全校 24 班自動對應項目、組別、線道與出場次序..."):
                    all_cl = sorted(st.session_state["df_students"]["班別"].unique())
                    build_class_entry_doc(all_cl, cfg["school_name"], cfg["session_title"], all_class_doc_name)
                    with open(all_class_doc_name, "rb") as fp:
                        st.session_state["all_class_entry_bytes"] = fp.read()
                    st.success("🎉 全校各班參賽名冊套裝已成功生成！請點擊下方按鈕下載：")

        if "all_class_entry_bytes" in st.session_state:
            st.download_button(
                label="📥 下載全校各班參賽道次名冊套裝 (.docx)",
                data=st.session_state["all_class_entry_bytes"],
                file_name=all_class_doc_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

    # ----------------------------------------------------
    # 模組 5：現場成績錄入
    # ----------------------------------------------------
    elif menu == "5. 現場成績錄入與班名次統計":
        st.title("⏱️ 現場成績錄入、初賽晉級與班名次總榜")
        t_data = get_tournament_results()
        if "absences" not in t_data: t_data["absences"] = []
        if "qualifiers" not in t_data: t_data["qualifiers"] = {}

        tab_track, tab_field, tab_absent, tab_standing = st.tabs([
            "🏃 徑賽與接力成績錄入 (初賽選拔 / 決賽評分)",
            "🎯 田賽成績錄入 (每人2次機會)",
            "📋 學生缺席與棄權登記台",
            "🏆 團體獎總榜 (級際 ＋ 初/高級組錦標)"
        ])

        with tab_track:
            track_ids = [eid for eid in sorted(MASTER_EVENTS.keys()) if EVENT_META.get(eid, {}).get("type") in ["track", "relay"]]
            chosen_track = st.selectbox("🎯 選擇徑賽或接力場次", [f"{eid} ｜ {MASTER_EVENTS[eid]}" for eid in track_ids], key="track_sel")
            t_eid = int(chosen_track.split(" ｜ ")[0])
            t_ename = chosen_track.split(" ｜ ")[1]
            meta = EVENT_META.get(t_eid, {})

            is_heat = (meta.get("stage") == "heat")
            final_target_eid = meta.get("final_target_id")

            if is_heat:
                st.subheader(f"🏃 【場次 {t_eid} 初賽】{t_ename} 成績錄入（依組別排列）")
                st.info(
                    f"💡 **初賽規則**：**不予評分**！請在各組別標籤中鍵入選手秒數（例: `1654` → `16.54秒`）。\n"
                    f"點擊「跨組別綜合排名」後，系統按時間總排行，前 8 名依種子線道 (3,4,5,6,7,2,1,8) 推入【場次 {final_target_eid} 決賽】。"
                )

                sch_track = load_custom_schedule(t_eid)
                if sch_track is None or "姓名" not in sch_track.columns or sch_track[sch_track["姓名"] != "（尚無報名）"].empty:
                    sch_track = generate_auto_track_schedule(t_eid, t_ename)

                sch_track = sch_track[sch_track["姓名"] != "（尚無報名）"].copy()
                if sch_track.empty:
                    st.warning(f"⚠️ 【場次 {t_eid}】{t_ename} 目前尚無學生報名，請先於「模組 2」完成各班報名。")
                else:
                    sch_track = sch_track.sort_values(by=["組別", "線道"]).reset_index(drop=True)
                    heats = sorted(sch_track["組別"].unique())

                    heat_input_tabs = st.tabs([f"🏃 {h}" for h in heats])
                    heat_dfs = []

                    for h_idx, h_name in enumerate(heats):
                        with heat_input_tabs[h_idx]:
                            sub_heat_df = sch_track[sch_track["組別"] == h_name][["組別", "線道", "班別", "學號", "姓名"]].copy()
                            sub_heat_df["成績快打"] = ""

                            ed_heat = st.data_editor(
                                sub_heat_df,
                                column_config={
                                    "組別": st.column_config.TextColumn(disabled=True),
                                    "線道": st.column_config.NumberColumn(disabled=True),
                                    "班別": st.column_config.TextColumn(disabled=True),
                                    "學號": st.column_config.TextColumn(disabled=True),
                                    "姓名": st.column_config.TextColumn(disabled=True),
                                    "成績快打": st.column_config.TextColumn("成績輸入 (例: 1654)", required=False)
                                },
                                hide_index=True,
                                use_container_width=True,
                                key=f"heat_runner_ed_{t_eid}_{h_name}"
                            )
                            heat_dfs.append(ed_heat)

                    st.write("---")
                    if st.button("⚡ 跨組別綜合排名並選拔前 8 名（依 3,4,5,6,7,2,1,8 排入決賽）", type="primary", key=f"heat_btn_{t_eid}"):
                        all_entered_runners = pd.concat(heat_dfs, ignore_index=True)
                        parsed_rows = []
                        for _, r in all_entered_runners.iterrows():
                            sec_v, disp_s = parse_track_time(r["成績快打"])
                            parsed_rows.append({
                                "組別": r["組別"], "線道": r["線道"],
                                "班別": r["班別"], "學號": r["學號"], "姓名": r["姓名"],
                                "秒數": sec_v, "大會成績": disp_s
                            })

                        res_df = pd.DataFrame(parsed_rows)
                        v_runners = res_df[res_df["秒數"].notna()].sort_values(by="秒數").reset_index(drop=True)
                        v_runners["名次"] = v_runners.index + 1

                        def get_heat_status_and_lane(rank):
                            if rank <= 8:
                                assigned_lane = FINAL_SEED_LANES[rank - 1]
                                return f"🟢 晉級決賽 (第{assigned_lane}線)", assigned_lane
                            elif rank <= 10: return f"🟡 候補選手 R{rank-8}", None
                            else: return "⚪ 初賽淘汰", None

                        statuses = []
                        assigned_lanes = []
                        for r in v_runners["名次"]:
                            st_str, ln_val = get_heat_status_and_lane(r)
                            statuses.append(st_str)
                            assigned_lanes.append(ln_val)

                        v_runners["晉級狀態與決賽線道"] = statuses
                        v_runners["決賽線道"] = assigned_lanes
                        v_runners["備註"] = "初賽不評分"

                        iv_runners = res_df[res_df["秒數"].isna()].copy()
                        iv_runners["名次"] = "-"
                        iv_runners["晉級狀態與決賽線道"] = "❌ 缺席/犯規 (無資格)"
                        iv_runners["決賽線道"] = None
                        iv_runners["備註"] = "初賽不評分"

                        final_heat_table = pd.concat([v_runners, iv_runners], ignore_index=True)

                        st.write(f"### 📋 【場次 {t_eid} 初賽】跨組別全場總排名與晉級次賽名冊：")
                        st.dataframe(
                            final_heat_table[["名次", "組別", "線道", "班別", "學號", "姓名", "大會成績", "晉級狀態與決賽線道", "備註"]],
                            hide_index=True,
                            use_container_width=True
                        )

                        top8_qualifiers = []
                        for _, row in v_runners[v_runners["名次"] <= 8].iterrows():
                            top8_qualifiers.append({
                                "rank": int(row["名次"]),
                                "lane": int(row["決賽線道"]),
                                "class": str(row["班別"]),
                                "name": str(row["姓名"]),
                                "heat_time": str(row["大會成績"])
                            })

                        if final_target_eid:
                            t_data["qualifiers"][str(final_target_eid)] = top8_qualifiers
                            save_tournament_results(t_data)
                            st.success(f"🎉 初賽前 8 名已自動完成跨組別排序，並依種子線道 (3,4,5,6,7,2,1,8) 鎖定推入【場次 {final_target_eid} 決賽】！")

            else:
                c_f_head, c_f_print = st.columns([3, 1.2])
                with c_f_head:
                    st.subheader(f"🏁 【場次 {t_eid} 決賽】{t_ename} 成績錄入與給分")
                with c_f_print:
                    final_sheet_name = f"決賽裁判記錄表_場次{t_eid}_{t_ename}.docx"
                    if st.button(f"🖨️ 產生【場次 {t_eid}】決賽裁判記錄紙", key=f"print_f_{t_eid}"):
                        final_ev_data = [ev for ev in auto_compile_events_from_database() if str(ev["id"]) == str(t_eid)]
                        if final_ev_data:
                            build_score_sheets_doc(final_ev_data, cfg["school_name"], cfg["session_title"], final_sheet_name)
                            with open(final_sheet_name, "rb") as fp:
                                st.download_button(
                                    label=f"📥 下載場次 {t_eid} 決賽記錄紙",
                                    data=fp.read(),
                                    file_name=final_sheet_name,
                                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    key=f"dl_btn_{t_eid}"
                                )

                st.info(f"💡 此場為【決賽】，第 1 至 8 名將依大會規程核發 **9, 7, 6, 5, 4, 3, 2, 1 分**，並即時累計至全校班名次總榜。")

                qual_list = t_data.get("qualifiers", {}).get(str(t_eid), [])
                initial_runners = []

                if qual_list:
                    st.success(f"📋 系統已自動載入從初賽脫穎而出的 8 強選手，道次已按種子規則 (3,4,5,6,7,2,1,8) 排定！")
                    sorted_qual = sorted(qual_list, key=lambda x: x.get("lane", 1))
                    for q in sorted_qual:
                        initial_runners.append({
                            "線道": int(q["lane"]), "班別": q["class"], "姓名": q["name"],
                            "種子資訊": f"初賽第{q['rank']}名 ({q['heat_time']}秒)", "成績快打": ""
                        })
                elif meta.get("type") == "relay":
                    sch_relay = load_custom_schedule(t_eid)
                    if sch_relay is None: sch_relay = generate_auto_relay_schedule(t_eid, t_ename)
                    for _, r in sch_relay.iterrows():
                        legs_str = f"{r['第1棒']} / {r['第2棒']} / {r['第3棒']} / {r['第4棒']}"
                        initial_runners.append({
                            "線道": int(r["線道"]), "班別": str(r["班別"]), "姓名": f"{r['班別']}接力隊",
                            "種子資訊": legs_str, "成績快打": ""
                        })
                elif meta.get("heat_source_id"):
                    st.warning(f"⏳ 此場為徑賽決賽，請先於【場次 {meta['heat_source_id']} 初賽】錄入成績並產生前 8 名晉級名單！")
                else:
                    sch_track = load_custom_schedule(t_eid)
                    if sch_track is None or "姓名" not in sch_track.columns or sch_track[sch_track["姓名"] != "（尚無報名）"].empty:
                        sch_track = generate_auto_track_schedule(t_eid, t_ename)
                    valid_sch = sch_track[sch_track["姓名"] != "（尚無報名）"].sort_values(by=["組別", "線道"])
                    for _, r in valid_sch.iterrows():
                        initial_runners.append({
                            "線道": int(r["線道"]), "班別": str(r["班別"]), "姓名": str(r["姓名"]),
                            "種子資訊": str(r.get("組別", "直接決賽")), "成績快打": ""
                        })
                    if not initial_runners:
                        st.warning(f"⚠️ 【場次 {t_eid}】{t_ename} 目前尚無學生報名，請先於「模組 2」完成各班報名。")

                if initial_runners:
                    df_track_in = st.data_editor(
                        pd.DataFrame(initial_runners),
                        column_config={
                            "線道": st.column_config.NumberColumn(disabled=True),
                            "班別": st.column_config.TextColumn(disabled=True),
                            "姓名": st.column_config.TextColumn(disabled=True),
                            "種子資訊": st.column_config.TextColumn(disabled=True),
                            "成績快打": st.column_config.TextColumn("成績輸入 (例: 1654 即 16.54秒)", required=False)
                        },
                        hide_index=True,
                        use_container_width=True,
                        key=f"final_te_editor_{t_eid}"
                    )

                    if st.button("⚡ 解析決賽成績並核算名次積分 (9-1分)", type="primary", key=f"final_btn_{t_eid}"):
                        parsed_rows = []
                        for _, r in df_track_in.iterrows():
                            sec_v, disp_s = parse_track_time(r["成績快打"])
                            parsed_rows.append({"線道": r["線道"], "班別": r["班別"], "姓名": r["姓名"], "秒數": sec_v, "大會成績": disp_s})
                        res_df = pd.DataFrame(parsed_rows)
                        v_runners = res_df[res_df["秒數"].notna()].sort_values(by="秒數").reset_index(drop=True)
                        v_runners["名次"] = v_runners.index + 1
                        v_runners["得分"] = v_runners["名次"].map(POINT_SYSTEM).fillna(0).astype(int)

                        iv_runners = res_df[res_df["秒數"].isna()].copy()
                        iv_runners["名次"] = "-"
                        iv_runners["得分"] = 0
                        final_track_res = pd.concat([v_runners, iv_runners], ignore_index=True)

                        st.write(f"### 🏆 【場次 {t_eid} 決賽】最終成績與團體積分榜：")
                        st.dataframe(final_track_res[["名次", "線道", "班別", "姓名", "大會成績", "得分"]], hide_index=True, use_container_width=True)

                        t_data["results"] = [r for r in t_data["results"] if str(r.get("event_id")) != str(t_eid)]
                        for _, row in final_track_res[final_track_res["得分"] > 0].iterrows():
                            t_data["results"].append({
                                "event_id": t_eid, "event_name": t_ename,
                                "rank": int(row["名次"]), "class": str(row["班別"]).strip().upper(),
                                "points": int(row["得分"])
                            })
                        save_tournament_results(t_data)
                        st.success(f"🎉 【場次 {t_eid} 決賽】成績已確認，團體分數已即時累計入全校班名次榜！")

        with tab_field:
            st.subheader("🎯 田賽決賽成績錄入 (每人2次試投/跳機會)")
            st.info("📋 **規則指引**：田賽直接為決賽，每人 2 次試跳／試擲機會（可輸入如 `2.45`、`2.45m`、`2.45米`、`X` 犯規、`-` 缺席）。系統取最佳成績判定名次，平手比次佳成績，前 8 名給予 9 至 1 分。")
            field_ids = [eid for eid in sorted(MASTER_EVENTS.keys()) if EVENT_META.get(eid, {}).get("type") == "field"]
            chosen_field = st.selectbox("🎯 選擇田賽場次", [f"{eid} ｜ {MASTER_EVENTS[eid]}" for eid in field_ids], key="field_sel")
            f_eid = int(chosen_field.split(" ｜ ")[0])
            f_ename = chosen_field.split(" ｜ ")[1]

            c_f_info, c_f_sync = st.columns([3, 1.5])
            with c_f_sync:
                if st.button("🔄 重新同步此場次最新報名名單", key=f"f_sync_btn_{f_eid}", use_container_width=True):
                    st.session_state[f"fe_force_auto_{f_eid}"] = True
                    st.session_state[f"fe_ver_{f_eid}"] = st.session_state.get(f"fe_ver_{f_eid}", 0) + 1
                    st.rerun()

            if st.session_state.get(f"fe_force_auto_{f_eid}", False):
                sch_field = generate_auto_field_schedule(f_eid, f_ename)
            else:
                sch_field = load_custom_schedule(f_eid)
                if (
                    sch_field is None
                    or "姓名" not in sch_field.columns
                    or "出場次序" not in sch_field.columns
                    or sch_field[sch_field["姓名"] != "（尚無報名）"].empty
                ):
                    sch_field = generate_auto_field_schedule(f_eid, f_ename)

            valid_sch_field = sch_field[sch_field["姓名"] != "（尚無報名）"].copy()

            # 載入已儲存的田賽全體試跳/試擲紀錄（含所有名次與犯規/缺席）
            saved_attempt_map = {}
            for r in load_field_attempts(f_eid):
                k_pair = (str(r.get("班別", "")).strip().upper(), str(r.get("姓名", "")).strip())
                saved_attempt_map[k_pair] = (_clean_attempt_str(r.get("第一次", "")), _clean_attempt_str(r.get("第二次", "")))

            existing_f_res = [r for r in t_data.get("results", []) if str(r.get("event_id")) == str(f_eid)]
            for r in existing_f_res:
                k_pair = (str(r.get("class", "")).strip().upper(), str(r.get("name", "")).strip())
                if k_pair not in saved_attempt_map and ("attempt1" in r or "attempt2" in r):
                    saved_attempt_map[k_pair] = (_clean_attempt_str(r.get("attempt1", "")), _clean_attempt_str(r.get("attempt2", "")))

            with c_f_info:
                if existing_f_res:
                    st.success(f"✅ 本場次已有已存計分紀錄（共 {len(existing_f_res)} 名獲分選手已計入總榜），下表已自動回顯原紀錄。")
                else:
                    st.caption(f"📋 【場次 {f_eid}】{f_ename} ｜ 目前真實報名人數：{len(valid_sch_field)} 人")

            if valid_sch_field.empty:
                st.warning(f"⚠️ 【場次 {f_eid}】{f_ename} 目前尚無學生報名，請先於「模組 2」完成各班報名後再錄入成績。")
            else:
                valid_sch_field["_ord_num"] = pd.to_numeric(valid_sch_field["出場次序"], errors="coerce").fillna(999)
                valid_sch_field = valid_sch_field.sort_values(by="_ord_num").reset_index(drop=True)

                field_roster = []
                for row_i, r in valid_sch_field.iterrows():
                    ord_val = int(r["_ord_num"]) if r["_ord_num"] < 999 else (row_i + 1)
                    c_cls = str(r.get("班別", "")).strip().upper()
                    c_nm = str(r.get("姓名", "")).strip()
                    a1_def, a2_def = saved_attempt_map.get((c_cls, c_nm), ("", ""))
                    field_roster.append({
                        "出場次序": ord_val,
                        "班別": c_cls,
                        "學號": str(r.get("學號", "")).strip(),
                        "姓名": c_nm,
                        "第一次": a1_def,
                        "第二次": a2_def
                    })

                f_ver = st.session_state.get("q_ver", 0) + st.session_state.get(f"fe_ver_{f_eid}", 0)
                df_field_in = st.data_editor(
                    pd.DataFrame(field_roster),
                    column_config={
                        "出場次序": st.column_config.NumberColumn(disabled=True),
                        "班別": st.column_config.TextColumn(disabled=True),
                        "學號": st.column_config.TextColumn(disabled=True),
                        "姓名": st.column_config.TextColumn(disabled=True),
                        "第一次": st.column_config.TextColumn("第 1 次試投/跳", required=False),
                        "第二次": st.column_config.TextColumn("第 2 次試投/跳", required=False),
                    },
                    hide_index=True,
                    use_container_width=True,
                    key=f"fe_{f_eid}_{f_ver}"
                )

                if st.button("⚡ 計算田賽最佳成績並計入班名次", type="primary", key=f"fbtn_{f_eid}"):
                    res_field, bad_inputs = process_field_event_results(df_field_in)
                    if bad_inputs:
                        st.warning("⚠️ 以下輸入格式無法辨識（暫視為無效，請檢查是否多打字元）：" + "、".join(bad_inputs))

                    st.dataframe(
                        res_field[["名次", "出場次序", "班別", "學號", "姓名", "第一次", "第二次", "最佳成績", "次佳成績", "得分"]],
                        hide_index=True,
                        use_container_width=True
                    )

                    save_field_attempts(f_eid, df_field_in)
                    t_data["results"] = [r for r in t_data["results"] if str(r.get("event_id")) != str(f_eid)]
                    for _, row in res_field[res_field["得分"] > 0].iterrows():
                        t_data["results"].append({
                            "event_id": f_eid,
                            "event_name": f_ename,
                            "rank": int(row["名次"]),
                            "class": str(row["班別"]).strip().upper(),
                            "name": str(row["姓名"]).strip(),
                            "attempt1": _clean_attempt_str(row["第一次"]),
                            "attempt2": _clean_attempt_str(row["第二次"]),
                            "points": int(row["得分"])
                        })
                    synced = save_tournament_results(t_data)
                    if synced:
                        st.success(f"🎉 【場次 {f_eid}】{f_ename} 田賽成績與全體試跳紀錄已成功累計入班名次榜並同步雲端！")
                    else:
                        st.warning(f"✅ 【場次 {f_eid}】{f_ename} 田賽成績已儲存於本機（雲端同步失敗，請檢查 GAS 設定）。")

        with tab_absent:
            st.subheader("📋 學生缺席與無理棄權登記台")
            st.markdown(
                """
                * 🟢 **普通缺席（病假／事假）**：**不扣減分數**，但**減少該班參與人數（分母減 1）**，避免拉低班級平均分。
                * 🔴 **無理棄權（有到校但無故缺賽）**：依規程 4.3 **扣減團體總分 1 分**，參與人數（分母）不減少。
                """
            )
            c_a1, c_a2 = st.columns(2)
            with c_a1:
                absent_type = st.radio("選擇缺席性質", ["普通缺席 (不扣分，參與人數減 1)", "無理棄權 (扣減 1 分，參與人數不變)"], horizontal=True)
                f_class = st.text_input("學生班別 (例: 1A)", key="fc")
                f_sid = st.text_input("學號 / 姓名", key="fs")
            with c_a2:
                all_opts = ["-- 全日請假 --"] + [f"{eid} ｜ {m}" for eid, m in sorted(MASTER_EVENTS.items())]
                f_event_str = st.selectbox("相關項目 / 假別", all_opts, key="fe_box")
                f_reason = st.text_input("備註 / 原因 (例: 醫生證明發燒、無故未點名檢錄)", key="fr")

            if st.button("📝 確認登記缺席／棄權記錄", type="primary"):
                if f_class.strip():
                    is_unexcused = ("無理棄權" in absent_type)
                    t_data["absences"].append({
                        "class": f_class.strip().upper(),
                        "sid_name": f_sid.strip(),
                        "event": f_event_str,
                        "type": "無理棄權" if is_unexcused else "普通缺席",
                        "penalty": 1 if is_unexcused else 0,
                        "deduct_headcount": 0 if is_unexcused else 1,
                        "reason": f_reason.strip()
                    })
                    save_tournament_results(t_data)
                    if is_unexcused: st.warning(f"已記錄 {f_class.upper()} 學生【{f_sid}】無理棄權，該班扣減 1 分！")
                    else: st.success(f"已記錄 {f_class.upper()} 學生【{f_sid}】普通缺席，不扣分，該班參與人數扣減 1 人！")
                else:
                    st.error("請填寫學生班別！")

            if t_data["absences"]:
                st.write("#### 📋 目前已登記之缺席／棄權名冊：")
                df_ab_display = pd.DataFrame(t_data["absences"])
                st.dataframe(df_ab_display[["class", "sid_name", "event", "type", "penalty", "deduct_headcount", "reason"]], use_container_width=True)
                if st.button("🗑️ 清空所有缺席／棄權記錄"):
                    t_data["absences"] = []
                    save_tournament_results(t_data)
                    st.rerun()

        with tab_standing:
            st.subheader("🏆 團體獎總榜（級際 ＋ 初級組 P1–3 / 高級組 P4–6 錦標）")
            if "df_students" not in st.session_state:
                st.warning("⚠️ 請先在「模組 1」上傳學生名冊以獲取各班實際人數！")
            else:
                df_stu = st.session_state["df_students"]
                all_classes = sorted(df_stu["班別"].unique())
                orig_counts = df_stu.groupby("班別").size().to_dict()

                class_scores = {c: 0 for c in all_classes}
                for res in t_data["results"]:
                    c = res["class"]
                    if c in class_scores: class_scores[c] += res["points"]

                class_penalties = {c: 0 for c in all_classes}
                class_excused_deduct = {c: 0 for c in all_classes}

                for ab in t_data["absences"]:
                    c = ab["class"]
                    if c in all_classes:
                        class_penalties[c] += ab.get("penalty", 0)
                        class_excused_deduct[c] += ab.get("deduct_headcount", 0)

                def get_division_group(class_name):
                    g = int(str(class_name)[0]) if str(class_name)[0].isdigit() else 1
                    return "初級組 (P1-3)" if g in [1, 2, 3] else "高級組 (P4-6)"

                summary_list = []
                for c in all_classes:
                    raw_pt = class_scores[c]
                    deduct_pt = class_penalties[c]
                    net_pt = raw_pt - deduct_pt

                    orig_head = orig_counts.get(c, 1)
                    excused_cnt = class_excused_deduct[c]
                    final_head = max(1, orig_head - excused_cnt)
                    avg_score = round(net_pt / final_head, 3)

                    summary_list.append({
                        "班別": c, "年級": f"{c[0]}年級", "組別": get_division_group(c),
                        "得分": raw_pt, "棄權扣減": deduct_pt, "實得總分": net_pt,
                        "全班原有人數": orig_head, "普通缺席人數": excused_cnt,
                        "實際參賽人數": final_head, "平均分數": avg_score
                    })

                df_standing = pd.DataFrame(summary_list)
                df_standing["級排名"] = df_standing.groupby("年級")["平均分數"].rank(method="min", ascending=False).astype(int)
                df_standing["組排名"] = df_standing.groupby("組別")["平均分數"].rank(method="min", ascending=False).astype(int)

                st_tab_grade, st_tab_junior, st_tab_senior, st_tab_all = st.tabs([
                    "🏅 級際團體榜 (P1–P6)", "🟢 初級組錦標 (P1–3)", "🟣 高級組錦標 (P4–6)", "📊 全校 24 班審核總表"
                ])

                show_cols = [
                    "班別", "年級", "組別", "得分", "棄權扣減", "實得總分",
                    "全班原有人數", "普通缺席人數", "實際參賽人數",
                    "平均分數", "級排名", "組排名"
                ]

                with st_tab_grade:
                    st.markdown("##### 🏅 級際團體名次（各年級冠、亞、季軍）")
                    for g_num in range(1, 7):
                        g_label = f"{g_num}年級"
                        sub_g = df_standing[df_standing["年級"] == g_label].sort_values(by="級排名")
                        with st.expander(f"📌 {g_label} 級際排行（第 1 名：{sub_g.iloc[0]['班別']}，平均分：{sub_g.iloc[0]['平均分數']}）", expanded=(g_num==1)):
                            st.dataframe(sub_g[show_cols], hide_index=True, use_container_width=True)

                with st_tab_junior:
                    st.markdown("##### 🟢 初級組團體錦標 (P1–3)（前三名：冠軍、亞軍、季軍）")
                    df_jun_view = df_standing[df_standing["組別"] == "初級組 (P1-3)"].sort_values(by="組排名")
                    st.dataframe(df_jun_view[show_cols], hide_index=True, use_container_width=True)

                with st_tab_senior:
                    st.markdown("##### 🟣 高級組團體錦標 (P4–6)（前三名：冠軍、亞軍、季軍）")
                    df_sen_view = df_standing[df_standing["組別"] == "高級組 (P4-6)"].sort_values(by="組排名")
                    st.dataframe(df_sen_view[show_cols], hide_index=True, use_container_width=True)

                with st_tab_all:
                    st.markdown("##### 📊 全校 24 班詳細審核總表（按年級排序）")
                    df_all_view = df_standing.sort_values(by=["年級", "級排名"])
                    st.dataframe(df_all_view[show_cols], hide_index=True, use_container_width=True)

                st.write("---")
                c_csv, c_word_awards = st.columns(2)
                with c_csv:
                    csv_data = df_standing.to_csv(index=False).encode('utf-8-sig')
                    st.download_button(
                        label="📥 匯出級際及分組團體獎統計報表 (CSV/Excel)",
                        data=csv_data,
                        file_name=f"{cfg['school_name']}_陸運會團體成績總表.csv",
                        mime="text/csv",
                        use_container_width=True
                    )

                with c_word_awards:
                    awards_doc_name = f"{cfg['school_name']}_{cfg['session_title']}_團體獎頒獎名冊(級際及初高級錦標).docx"
                    if st.button("🖨️ 產生正式「團體獎頒獎名冊（級際及初高級錦標）」(.docx)", type="primary", use_container_width=True):
                        with st.spinner("正在排版司儀榮譽榜與級際錦標表..."):
                            build_awards_doc(df_standing, cfg["school_name"], cfg["session_title"], awards_doc_name)
                            with open(awards_doc_name, "rb") as fp:
                                st.session_state["generated_awards_docx"] = fp.read()
                            st.success("🎉 團體獎頒獎名冊已成功生成！請點擊下方按鈕下載：")

                if "generated_awards_docx" in st.session_state:
                    st.download_button(
                        label="📥 下載團體獎頒獎名冊 (.docx)",
                        data=st.session_state["generated_awards_docx"],
                        file_name=f"{cfg['school_name']}_{cfg['session_title']}_團體獎頒獎名冊.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )

    # ----------------------------------------------------
    # 模組 6：大會全域設定 ＋ 雙保險同步管理中樞
    # ----------------------------------------------------
    elif menu == "⚙️ 大會全域設定":
        st.title("⚙️ 體育科主任：大會全域設定與同步中樞")

        st.subheader("🏫 大會基本規程設定")
        c_g1, c_g2 = st.columns(2)
        with c_g1:
            s_name = st.text_input("學校全銜", value=cfg["school_name"])
            min_b = st.number_input("接力正選男生預設最低人數", min_value=0, max_value=3, value=int(cfg.get("relay_min_boys", 1)))
        with c_g2:
            s_sess = st.text_input("運動會屆別／年度", value=cfg["session_title"])
            min_g = st.number_input("接力正選女生預設最低人數", min_value=0, max_value=3, value=int(cfg.get("relay_min_girls", 1)))

        st.write("---")
        st.subheader("🌐 【方案一】Google Workspace 雲端即時雙向同步設定")
        st.info("💡 系統已內建學校專屬 GAS API 網址，配額、名冊、報名及成績都會自動雙向同步至 Google Drive。")

        gas_url_input = st.text_input(
            "Google Apps Script 網頁應用程式網址 (Web App URL)",
            value=cfg.get("gas_api_url", DEFAULT_GAS_API_URL),
            placeholder="https://script.google.com/macros/s/AKfycb.../exec"
        )

        c_gas_save, c_gas_test = st.columns([2, 3])
        with c_gas_save:
            if st.button("💾 儲存並同步全部設定至雲端", type="primary"):
                cfg["school_name"] = s_name
                cfg["session_title"] = s_sess
                cfg["relay_min_boys"] = int(min_b)
                cfg["relay_min_girls"] = int(min_g)
                cfg["gas_api_url"] = gas_url_input.strip() or DEFAULT_GAS_API_URL
                save_config(cfg)
                if push_full_state_to_cloud():
                    st.success("🎉 設定已更新並已將全校最新資料同步至 Google Drive！")
                else:
                    st.warning("⚠️ 本機設定已儲存，但雲端同步失敗，請點擊右側測試連線檢查權限。")

        with c_gas_test:
            if gas_url_input.strip():
                if st.button("🔍 測試雲端 API 連線與 JSON 格式"):
                    try:
                        with st.spinner("正在測試與學校 Google Drive 連線..."):
                            t_res = requests.get(gas_url_input.strip(), timeout=10)
                            body = t_res.text.strip()
                            if t_res.status_code == 200 and (body.startswith("{") or body.startswith("[")):
                                parsed = json.loads(body)
                                q_cnt = len(parsed.get("quota_matrix", {})) if isinstance(parsed, dict) else 0
                                s_cnt = len(parsed.get("students_records", [])) if isinstance(parsed, dict) else 0
                                st.success(f"🟢 連線及格式完全正常！雲端現存配額紀錄：{q_cnt} 筆 ｜ 學生名冊：{s_cnt} 人。")
                            elif t_res.status_code == 200:
                                st.error("🔴 連線有回應但並非 JSON（通常是 GAS 存取權限未設為「所有人」，被導向 Google 登入頁）。")
                            else:
                                st.error(f"🔴 伺服器回應異常碼: {t_res.status_code}")
                    except Exception as err:
                        st.error(f"🔴 連線失敗，請檢查網址與存取權限: {err}")

        st.write("---")
        st.subheader("📦 【方案二】手動全量數據包 (匯出備份 ＋ 上傳還原)")
        col_sync_dl, col_sync_ul = st.columns(2)

        with col_sync_dl:
            all_backup_data = {
                "config": get_config(),
                "custom_events": load_events_config(),
                "quota_matrix": get_quota_matrix(),
                "tournament_results": get_tournament_results(),
                "registrations": load_all_registrations().to_dict(orient="records")
            }
            json_backup_bytes = json.dumps(all_backup_data, ensure_ascii=False, indent=2).encode('utf-8')

            st.download_button(
                label="📥 匯出大會全量備份包 (.json)",
                data=json_backup_bytes,
                file_name=f"{cfg['school_name']}_大會全量備份包.json",
                mime="application/json",
                use_container_width=True
            )

        with col_sync_ul:
            uploaded_backup = st.file_uploader("📤 上傳備份包以同步還原此設備", type=["json"], key="backup_restore_uploader")
            if uploaded_backup is not None:
                if st.button("🚀 確認覆蓋並套用備份資料", type="secondary", use_container_width=True):
                    try:
                        loaded_data = json.load(uploaded_backup)
                        if "config" in loaded_data: save_config(loaded_data["config"])
                        if "custom_events" in loaded_data: save_events_config(loaded_data["custom_events"])
                        if "quota_matrix" in loaded_data: save_quota_matrix(loaded_data["quota_matrix"])
                        if "tournament_results" in loaded_data: save_tournament_results(loaded_data["tournament_results"])
                        if isinstance(loaded_data.get("registrations"), list):
                            by_cls = {}
                            for rec in loaded_data["registrations"]:
                                c_k = str(rec.get("班別", "")).strip()
                                if c_k: by_cls.setdefault(c_k, []).append(rec)
                            for c_k, recs in by_cls.items():
                                with open(os.path.join(REG_DATA_DIR, f"reg_{c_k}.json"), "w", encoding="utf-8") as fp:
                                    json.dump(recs, fp, ensure_ascii=False, indent=2)
                            push_full_state_to_cloud()
                        st.session_state["q_ver"] = st.session_state.get("q_ver", 0) + 1
                        st.success("🎉 備份資料已成功載入並同步至雲端！")
                        st.rerun()
                    except Exception as err:
                        st.error(f"❌ 解析備份檔失敗: {err}")
