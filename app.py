import re
import urllib.request
import xml.etree.ElementTree as ET
import base64
import io
import json
import os
import tempfile
import time
from datetime import datetime
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from typing import List
from pydantic import BaseModel, Field
from google import genai
from google.genai import types
from google.oauth2.service_account import Credentials
import gspread
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.text import PP_ALIGN

# 페이지 기본 설정
st.set_page_config(page_title="IT/OT 보안 아키텍트 AI (하이브리드 + 시트 연동)", layout="wide")

# ==========================================
# 1. 팀원 전용 비밀번호 인증 기능
# ==========================================
def check_password() -> bool:
    if st.session_state.get("authenticated", False):
        return True

    st.title("🔒 IT/OT 보안 아키텍트 AI - 접근 제한")
    st.info("사내 담당자 전용 웹 에이전트입니다. 지정된 비밀번호를 입력해 주세요.")
    
    with st.form("login_form"):
        pwd_input = st.text_input("비밀번호", type="password", placeholder="비밀번호 입력")
        submitted = st.form_submit_button("접속하기", type="primary")
        
        if submitted:
            correct_pwd = os.environ.get("APP_PASSWORD") or st.secrets.get("APP_PASSWORD", "")
            if not correct_pwd:
                st.error("서버에 APP_PASSWORD가 설정되지 않았습니다. Streamlit Secrets 설정을 확인하세요.")
            elif pwd_input == correct_pwd:
                st.session_state["authenticated"] = True
                st.rerun()
            else:
                st.error("비밀번호가 일치하지 않습니다.")
    return False

if not check_password():
    st.stop()

# ==========================================
# 2. Google Sheets 히스토리 DB 연동 함수
# ==========================================
def get_gsheet_worksheet():
    if "gcp_service_account" not in st.secrets or "GSHEET_ID" not in st.secrets:
        return None
    try:
        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ]
        creds_dict = dict(st.secrets["gcp_service_account"])
        creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")
        creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
        gc = gspread.authorize(creds)
        sh = gc.open_by_key(st.secrets["GSHEET_ID"])
        ws = sh.sheet1
        if not ws.row_values(1):
            ws.append_row(["Timestamp", "Project_Title", "User_Prompt", "Chat_History_JSON", "Latest_Design_JSON"])
        return ws
    except Exception as e:
        st.error(f"Google Sheets 연결 오류: {e}")
        return None

def save_history_to_sheet(project_title: str, prompt_text: str, chat_history: list, latest_design_json: str):
    ws = get_gsheet_worksheet()
    if ws is None:
        st.warning("⚠️ Google Sheets 연결 설정(Secrets 또는 시트 공유 권한)을 확인해 주세요.")
        return False
    try:
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        trimmed_history = json.dumps(chat_history[-6:], ensure_ascii=False)[:45000]
        trimmed_design = latest_design_json[:48000] if latest_design_json else ""
        ws.append_row([now_str, project_title, prompt_text[:500], trimmed_history, trimmed_design])
        load_history_records.clear()  # 저장 직후 사이드바 목록 캐시 즉시 갱신
        return True
    except Exception as e:
        st.error(f"Google Sheets 저장 실패 원인: {e}")
        return False

@st.cache_data(ttl=60)
def load_history_records() -> list:
    if "gcp_service_account" not in st.secrets or "GSHEET_ID" not in st.secrets:
        return []
    try:
        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ]
        creds_dict = dict(st.secrets["gcp_service_account"])
        creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")
        creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
        gc = gspread.authorize(creds)
        sh = gc.open_by_key(st.secrets["GSHEET_ID"])
        ws = sh.sheet1
        records = ws.get_all_records()
        return list(reversed(records))
    except Exception as e:
        st.sidebar.error(f"시트 조회 오류: {e}")
        return []

# ==========================================
# 3. 데이터 규격 및 시스템 프롬프트 정의
# ==========================================
class ComplianceItem(BaseModel):
    requirement_id: str = Field(description="RFP 요구사항 번호, 표준 조항 또는 세그멘테이션 구간")
    category: str = Field(description="보안 영역 (예: 마이크로 세그멘테이션, 네트워크 분리, 자산 가시성, 원격접속 통제)")
    as_is_gap: str = Field(description="기존 As-Is 구성 또는 식별 자산의 취약점/혼재 현황")
    to_be_control: str = Field(description="To-Be 구성도에 반영된 보안 통제 방안, 솔루션 및 허용 프로토콜")
    justification: str = Field(description="해당 설계가 요건을 충족하는 기술적 근거")

class DiagramNode(BaseModel):
    node_id: str = Field(description="영문 고유 ID (예: FW_OT, CLAROTY_CTD)")
    label: str = Field(description="도형 안에 표시될 짧은 장비/자산군 이름")
    node_type: str = Field(description="장비 유형: 'security'(보안솔루션), 'network'(방화벽/스위치/망연계), 'asset'(식별된 IP대역 자산군/서버/설비) 중 택1")
    icon_type: str = Field(default="server", description="아이콘 유형: 'firewall'(방화벽/스위치), 'diode'(일방향망연계), 'sensor'(Claroty CTD/xDome/Medigate/Edge), 'remote'(SRA/ZTNA/점프호스트), 'endpoint'(백신/매체제어/PAM), 'plc'(PLC/RTU/의료기기), 'server'(SCADA/HMI/업무서버/클라우드) 중 택1")

class DiagramZone(BaseModel):
    zone_name: str = Field(description="계층/세그먼트 구역 이름")
    nodes: List[DiagramNode] = Field(description="해당 구역 안에 배치될 장비/솔루션/식별자산군 목록 (구역당 최대 5개 권장)")

class DiagramEdge(BaseModel):
    source_id: str = Field(description="출발 노드 node_id")
    target_id: str = Field(description="도착 노드 node_id")
    label: str = Field(description="연결선 라벨")
    link_type: str = Field(default="it_1g", description="통신 유형 및 대역폭 구분: 'backbone_10g'(10G 백본/업링크), 'it_1g'(1G IT 업무/관리 통신), 'ot_control'(OT 제어/설비 프로토콜 통신), 'span_mirror'(SPAN/TAP 수동 미러링), 'unidirectional'(일방향 망연계/SRA 통제 격리) 중 택1")

class ArchitectureDesignOutput(BaseModel):
    assistant_reply: str = Field(description="사용자의 요청 또는 수정 지시에 대한 아키텍트의 답변 및 반영/변경 내역 설명")
    executive_summary: str = Field(description="고객사 환경·자산 분석 및 To-Be 세그멘테이션 설계 핵심 요약")
    identified_zones: List[str] = Field(description="보안 표준 및 IP 대역 기준으로 분리된 Zone/등급 영역 목록")
    mermaid_code: str = Field(description="렌더링 가능한 순수 Mermaid.js 코드 (```mermaid 태그 제외)")
    ppt_zones: List[DiagramZone] = Field(description="PowerPoint 슬라이드 위에서 아래 순서로 배치할 계층별 구역 및 노드 정보")
    ppt_edges: List[DiagramEdge] = Field(description="PowerPoint 도형 간 연결선 정보 (핵심 연결 8~12개 이내)")
    compliance_matrix: List[ComplianceItem] = Field(description="규제 충족 및 세그멘테이션 정책 매트릭스")

SYSTEM_PROMPT = """
당신은 15년 이상 경력의 IT/OT 융합 보안 수석 아키텍트입니다.
사용자가 좌측 패널에서 선택한 [적용 규제], [기존 보유 솔루션], [도입 예정 솔루션] 조건과 채팅창으로 전달한 [첨부 파일(RFP, As-Is 구성도, Claroty 자산 엑셀 요약)] 및 [대화형 요청/수정 지시]를 모두 종합하여 최적의 To-Be 보안 아키텍처를 설계합니다.

[설계 및 수정 원칙]
1. 선택 조건 + 채팅 지시 통합 반영:
   - 좌측 패널에서 선택된 [기존 보유 솔루션]과 [도입 예정 솔루션], [적용 규제]를 반드시 설계에 반영합니다.
   - 이전 버전 설계 JSON이 함께 전달되면, 사용자가 채팅으로 수정을 요청한 부분이나 사이드바에서 새로 변경한 솔루션/규제를 반영하여 기존 구조를 정밀하게 업데이트합니다.
2. Claroty 식별 자산 세그멘테이션:
   - 자산 요약 데이터가 있으면 IP 서브넷(/24)과 용도별로 Zone을 분리하고, 노드(`asset`)에 실제 IP 대역과 대표 자산·수량을 표기합니다.
3. OT 및 한국/국제 규제 표준 배치 규칙:
   - OT 환경: Purdue Model(Level 0~4) 기준 Level 3(OT)와 Level 4(IT) 사이에 Level 3.5(IDMZ) 배치.
   - N2SF 선택 시: 기밀(C), 민감(S), 공개(O) 등급 영역 분리 및 등급 간 데이터 통제 설계.
   - Claroty CTD/xDome/Medigate는 백본 SPAN/TAP 미러링, Claroty Edge는 SPAN 불가 구간 능동 수집, Claroty SRA는 IDMZ 배치, 일방향 망연계는 OT→IT 단방향 전송으로 배치합니다.
4. 출력 형식:
   - `mermaid_code`: `flowchart TB` 방향, 노드 ID는 영문/숫자만 사용하고 한글 라벨은 따옴표(`["한글 라벨"]`)로 감쌉니다.
   - `ppt_zones`: 위에서 아래 순서로 3~5개 구역, 구역당 2~5개 노드로 구성합니다.
"""

# ==========================================
# 4. 헬퍼 함수 (엑셀 전처리, Mermaid, PPT 생성)
# ==========================================
def summarize_claroty_assets(file_bytes: bytes, filename: str) -> str:
    try:
        buf = io.BytesIO(file_bytes)
        df = pd.read_csv(buf) if filename.lower().endswith(".csv") else pd.read_excel(buf)
        if df.empty:
            return "(빈 자산 파일)"

        cols = {str(c).lower().strip(): c for c in df.columns}
        ip_col = next((cols[k] for k in cols if "ip" in k), None)
        type_col = next((cols[k] for k in cols if any(w in k for w in ["type", "category", "유형", "분류", "role", "device"])), None)
        vendor_col = next((cols[k] for k in cols if any(w in k for w in ["vendor", "manufacturer", "제조사"])), None)
        proto_col = next((cols[k] for k in cols if any(w in k for w in ["protocol", "프로토콜"])), None)

        lines = [f"[{filename}] 총 식별 자산 수: {len(df)}대"]
        if ip_col:
            df["Subnet_24"] = df[ip_col].astype(str).str.extract(r"^(\d+\.\d+\.\d+)\.")[0].fillna("기타") + ".0/24"
            group_cols = ["Subnet_24"] + ([type_col] if type_col else []) + ([vendor_col] if vendor_col else [])
            grouped = df.groupby(group_cols, dropna=False).size().reset_index(name="수량").sort_values(by="수량", ascending=False).head(30)
            for _, row in grouped.iterrows():
                desc = " / ".join([f"{c}: {row[c]}" for c in group_cols if pd.notna(row[c])])
                lines.append(f"  * {desc} -> {row['수량']}대")
        if proto_col:
            lines.append(f"  * 주요 프로토콜: {df[proto_col].dropna().astype(str).value_counts().head(8).to_dict()}")
        return "\n".join(lines)
    except Exception as e:
        return f"[{filename}] 엑셀 파싱 참고 오류: {e}"

import re

def render_mermaid_to_editable_ppt_slide(slide, mermaid_code: str, top_offset_in: float = 0.95) -> bool:
    """시안 C(와이드 토폴로지 실무형): 16:9 가로 비율 최적화 + 카드 내부 텍스트 엄격 정렬"""
    try:
        clean_code = mermaid_code.strip()
        # 세로(TD/TB)로 길어져 좁게 압축되는 현상 방지를 위해 16:9 슬라이드용 가로(LR) 레이아웃으로 변환
        wide_code = re.sub(r"^(flowchart|graph)\s+(TD|TB)\b", r"\1 LR", clean_code, count=1, flags=re.IGNORECASE)

        encoded = base64.urlsafe_b64encode(wide_code.encode("utf-8")).decode("ascii")
        url = f"https://mermaid.ink/svg/{encoded}?bgColor=!white"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=12) as resp:
            svg_bytes = resp.read()

        root = ET.fromstring(svg_bytes)
        vb = root.attrib.get("viewBox", "")
        if not vb:
            return False
        vb_x, vb_y, vb_w, vb_h = [float(v) for v in vb.strip().split()]
        if vb_w <= 0 or vb_h <= 0:
            return False

        avail_w, avail_h = 12.60, 7.5 - top_offset_in - 0.20
        scale = min(avail_w / vb_w, avail_h / vb_h)
        offset_x = (13.333 - vb_w * scale) / 2
        offset_y = top_offset_in + (avail_h - vb_h * scale) / 2

        def to_in_x(x): return offset_x + (x - vb_x) * scale
        def to_in_y(y): return offset_y + (y - vb_y) * scale
        def to_in_w(w): return max(w * scale, 0.05)
        def to_in_h(h): return max(h * scale, 0.05)

        def parse_translate(t_str: str):
            if not t_str or "translate" not in t_str:
                return 0.0, 0.0
            m = re.search(r"translate\(\s*([-\d.]+)[,\s]+([-\d.]+)\s*\)", t_str)
            return (float(m.group(1)), float(m.group(2))) if m else (0.0, 0.0)

        NAVY = RGBColor(15, 23, 42)
        ZONE_BG = RGBColor(241, 245, 249)
        ZONE_BORDER = RGBColor(148, 163, 184)
        CARD_BG = RGBColor(255, 255, 255)
        DARK_TEXT = RGBColor(15, 23, 42)

        clusters, nodes, edges, labels = [], [], [], []

        def walk_svg(elem, acc_x=0.0, acc_y=0.0, group_cls=""):
            tx, ty = parse_translate(elem.attrib.get("transform", ""))
            cur_x, cur_y = acc_x + tx, acc_y + ty
            cls = f"{group_cls} {elem.attrib.get('class', '')}".strip()
            tag = elem.tag.split("}")[-1]

            if tag == "rect" and ("cluster" in cls or "node" in cls):
                rx = float(elem.attrib.get("x", 0)) + cur_x
                ry = float(elem.attrib.get("y", 0)) + cur_y
                rw = float(elem.attrib.get("width", 0))
                rh = float(elem.attrib.get("height", 0))
                if rw > 5 and rh > 5:
                    (clusters if "cluster" in cls else nodes).append((rx, ry, rw, rh))

            elif tag == "path" and ("flowchart-link" in cls or "edge-thickness" in cls or "edgePath" in cls):
                d_attr = elem.attrib.get("d", "")
                pairs = re.findall(r"([-\d.]+)[,\s]+([-\d.]+)", d_attr)
                if len(pairs) >= 2:
                    x1, y1 = float(pairs[0][0]) + cur_x, float(pairs[0][1]) + cur_y
                    x2, y2 = float(pairs[-1][0]) + cur_x, float(pairs[-1][1]) + cur_y
                    if (vb_x - 20 <= x1 <= vb_x + vb_w + 20) and (vb_x - 20 <= x2 <= vb_x + vb_w + 20):
                        is_dash = bool(elem.attrib.get("stroke-dasharray"))
                        edges.append((x1, y1, x2, y2, is_dash))

            elif tag == "foreignObject":
                fx = float(elem.attrib.get("x", 0)) + cur_x
                fy = float(elem.attrib.get("y", 0)) + cur_y
                fw = float(elem.attrib.get("width", 80))
                fh = float(elem.attrib.get("height", 24))
                full_txt = " ".join([t.strip() for t in elem.itertext() if t.strip()])
                if full_txt:
                    labels.append((fx, fy, fw, fh, full_txt, cls))

            for child in elem:
                walk_svg(child, cur_x, cur_y, cls)

        walk_svg(root)

        def detect_accent_color(txt: str):
            t = txt.lower()
            if any(k in t for k in ["방화벽", "firewall", "ips", "nac"]):
                return RGBColor(220, 38, 38)
            if any(k in t for k in ["claroty", "ctd", "edge", "탐지", "수집", "관제"]):
                return RGBColor(5, 150, 105)
            if any(k in t for k in ["sra", "xsa", "원격", "mfa", "점프", "jump"]):
                return RGBColor(124, 58, 237)
            if any(k in t for k in ["일방향", "diode", "망연계", "단방향"]):
                return RGBColor(234, 88, 12)
            return RGBColor(37, 99, 235)

        # 1) Zone 배경 컨테이너
        for rx, ry, rw, rh in clusters:
            shp = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(to_in_x(rx)), Inches(to_in_y(ry)),
                Inches(to_in_w(rw)), Inches(to_in_h(rh)),
            )
            shp.fill.solid(); shp.fill.fore_color.rgb = ZONE_BG
            shp.line.color.rgb = ZONE_BORDER; shp.line.width = Pt(1.0)
            shp.shadow.inherit = False

        # 2) 통신유형별 컬러 직각 연결선
        for x1, y1, x2, y2, is_dash in edges:
            mx, my = (x1 + x2) / 2, (y1 + y2) / 2
            near_txt, best_dist = "", 1e9
            for fx, fy, fw, fh, ftxt, fcls in labels:
                if "edgeLabel" in fcls:
                    d = ((fx + fw / 2 - mx) ** 2 + (fy + fh / 2 - my) ** 2) ** 0.5
                    if d < best_dist:
                        best_dist, near_txt = d, ftxt

            lt = near_txt.lower()
            if "span" in lt or "tap" in lt or "미러" in lt or is_dash:
                l_rgb, l_w, l_dash = RGBColor(124, 58, 237), Pt(1.5), MSO_LINE_DASH_STYLE.DASH
            elif "단방향" in lt or "diode" in lt or "복제" in lt:
                l_rgb, l_w, l_dash = RGBColor(234, 88, 12), Pt(1.75), MSO_LINE_DASH_STYLE.SOLID
            elif "10g" in lt or "백본" in lt or "제어" in lt:
                l_rgb, l_w, l_dash = NAVY, Pt(2.0), MSO_LINE_DASH_STYLE.SOLID
            elif "rtsp" in lt or "s7" in lt or "opc" in lt or "iec" in lt:
                l_rgb, l_w, l_dash = RGBColor(5, 150, 105), Pt(1.5), MSO_LINE_DASH_STYLE.SOLID
            else:
                l_rgb, l_w, l_dash = RGBColor(37, 99, 235), Pt(1.4), MSO_LINE_DASH_STYLE.SOLID

            conn_type = MSO_CONNECTOR.STRAIGHT if abs(x1 - x2) < 3 or abs(y1 - y2) < 3 else MSO_CONNECTOR.ELBOW
            conn = slide.shapes.add_connector(
                conn_type,
                Inches(to_in_x(x1)), Inches(to_in_y(y1)),
                Inches(to_in_x(x2)), Inches(to_in_y(y2)),
            )
            conn.line.color.rgb = l_rgb; conn.line.width = l_w; conn.line.dash_style = l_dash

        # 3) 장비 카드 생성 + 카드 내부에 직접 텍스트 삽입(박스 밖 글자 삐져나감 원천 방지)
        matched_label_indices = set()
        for rx, ry, rw, rh in nodes:
            cx, cy = rx + rw / 2, ry + rh / 2
            node_txt, best_idx, best_d = "", -1, 1e9
            for l_idx, (fx, fy, fw, fh, ftxt, fcls) in enumerate(labels):
                if "edgeLabel" not in fcls and "cluster" not in fcls:
                    d = ((fx + fw / 2 - cx) ** 2 + (fy + fh / 2 - cy) ** 2) ** 0.5
                    if d < best_d:
                        best_d, node_txt, best_idx = d, ftxt, l_idx
            if best_idx >= 0:
                matched_label_indices.add(best_idx)

            accent_rgb = detect_accent_color(node_txt)
            ix, iy, iw, ih = to_in_x(rx), to_in_y(ry), to_in_w(rw), to_in_h(rh)

            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(ix), Inches(iy), Inches(iw), Inches(ih))
            card.fill.solid(); card.fill.fore_color.rgb = CARD_BG
            card.line.color.rgb = accent_rgb; card.line.width = Pt(1.4)
            card.shadow.inherit = False

            # 상단 컬러 포인트 바
            top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(ix + 0.04), Inches(iy + 0.02), Inches(max(iw - 0.08, 0.04)), Inches(0.05))
            top_bar.fill.solid(); top_bar.fill.fore_color.rgb = accent_rgb; top_bar.line.fill.background()
            top_bar.shadow.inherit = False

            # 카드 자체 TextFrame에 여백을 맞추어 텍스트 삽입 (박스 크기 초과 방지)
            tf = card.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = Inches(0.04)
            tf.margin_top = Inches(0.07); tf.margin_bottom = Inches(0.02)
            p = tf.paragraphs[0]
            p.text = node_txt
            p.alignment = PP_ALIGN.CENTER
            fit_pt = min(max(round(ih * 11.5, 1), 6.0), 8.2)
            p.font.size = Pt(fit_pt); p.font.bold = True; p.font.color.rgb = DARK_TEXT

        # 4) Zone 제목 및 연결선 캡슐 라벨만 별도 배치
        for l_idx, (fx, fy, fw, fh, full_txt, cls) in enumerate(labels):
            if l_idx in matched_label_indices:
                continue
            is_edge_lbl = "edgeLabel" in cls
            is_cluster_lbl = "cluster" in cls
            short_txt = full_txt[:18] + (".." if len(full_txt) > 18 else "")
            box_w = max(to_in_w(fw) + 0.14, 0.72) if is_edge_lbl else max(to_in_w(fw) + 0.25, 1.4)
            box_h = 0.18 if is_edge_lbl else 0.22
            box_x = to_in_x(fx) - (box_w - to_in_w(fw)) / 2
            box_y = to_in_y(fy) - 0.02

            if is_edge_lbl:
                lbl_rgb = detect_accent_color(full_txt)
                tb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(box_x), Inches(box_y), Inches(box_w), Inches(box_h))
                tb.fill.solid(); tb.fill.fore_color.rgb = CARD_BG
                tb.line.color.rgb = lbl_rgb; tb.line.width = Pt(0.75)
                tb.shadow.inherit = False
            else:
                tb = slide.shapes.add_textbox(Inches(box_x), Inches(box_y), Inches(box_w), Inches(box_h))

            tf = tb.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.text = short_txt
            p.alignment = PP_ALIGN.CENTER
            p.font.size = Pt(6.2 if is_edge_lbl else 7.8)
            p.font.bold = True
            p.font.color.rgb = NAVY if is_cluster_lbl else DARK_TEXT

        return len(nodes) > 0
    except Exception:
        return False


def build_editable_pptx(result: ArchitectureDesignOutput, custom_mermaid_code: str | None = None) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    NAVY = RGBColor(15, 23, 42)
    ZONE_BG = RGBColor(248, 250, 252)
    ZONE_BORDER = RGBColor(203, 213, 225)
    WHITE = RGBColor(255, 255, 255)
    DARK_TEXT = RGBColor(30, 41, 59)

    active_mermaid = custom_mermaid_code if custom_mermaid_code else result.mermaid_code

    # =========================================================================
    # 슬라이드 1: 핵심 설계 요약
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    h1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.85))
    h1.fill.solid(); h1.fill.fore_color.rgb = NAVY; h1.line.fill.background()
    h1.text_frame.text = "  1. IT/OT 보안 To-Be 아키텍처 및 세그멘테이션 설계 요약"
    h1.text_frame.paragraphs[0].font.size = Pt(20); h1.text_frame.paragraphs[0].font.bold = True; h1.text_frame.paragraphs[0].font.color.rgb = WHITE

    b_sum = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), Inches(1.15), Inches(12.1), Inches(2.6))
    b_sum.fill.solid(); b_sum.fill.fore_color.rgb = ZONE_BG; b_sum.line.color.rgb = ZONE_BORDER
    tf_s = b_sum.text_frame; tf_s.word_wrap = True
    tf_s.paragraphs[0].text = "■ 핵심 아키텍처 설계 방향"; tf_s.paragraphs[0].font.size = Pt(14); tf_s.paragraphs[0].font.bold = True; tf_s.paragraphs[0].font.color.rgb = NAVY
    p_b = tf_s.add_paragraph(); p_b.text = result.executive_summary; p_b.font.size = Pt(11.5); p_b.font.color.rgb = DARK_TEXT; p_b.space_before = Pt(8)

    b_z = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), Inches(4.05), Inches(12.1), Inches(2.9))
    b_z.fill.solid(); b_z.fill.fore_color.rgb = WHITE; b_z.line.color.rgb = ZONE_BORDER
    tf_z = b_z.text_frame; tf_z.word_wrap = True
    tf_z.paragraphs[0].text = "■ 식별된 보안 구역 (Zones / 등급 분리)"; tf_z.paragraphs[0].font.size = Pt(14); tf_z.paragraphs[0].font.bold = True; tf_z.paragraphs[0].font.color.rgb = NAVY
    for zt in result.identified_zones[:6]:
        pz = tf_z.add_paragraph(); pz.text = f"• {zt}"; pz.font.size = Pt(11.5); pz.font.color.rgb = DARK_TEXT; pz.space_before = Pt(4)

    # =========================================================================
    # 슬라이드 2: [시안 A] To-Be 보안 아키텍처 개념도 (중간층 관통 겹침 제로화)
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    h2 = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.68))
    h2.fill.solid(); h2.fill.fore_color.rgb = NAVY; h2.line.fill.background()
    h2.text_frame.text = "  2. To-Be 보안 아키텍처 개념도 (보안 구역 및 Zone 세그멘테이션)"
    h2.text_frame.paragraphs[0].font.size = Pt(18); h2.text_frame.paragraphs[0].font.bold = True; h2.text_frame.paragraphs[0].font.color.rgb = WHITE

    SWIMLANE_THEMES = [
        (RGBColor(241, 245, 249), RGBColor(148, 163, 184)),
        (RGBColor(245, 243, 255), RGBColor(167, 139, 250)),
        (RGBColor(236, 253, 245), RGBColor(52, 211, 153)),
        (RGBColor(255, 251, 235), RGBColor(251, 191, 36)),
        (RGBColor(240, 249, 255), RGBColor(56, 189, 248)),
    ]

    CARD_ACCENTS = {
        "firewall": (RGBColor(220, 38, 38),  "FIREWALL"),
        "diode":    (RGBColor(2, 132, 199),  "DATA DIODE"),
        "sensor":   (RGBColor(5, 150, 105),  "OT VISIBILITY"),
        "remote":   (RGBColor(124, 58, 237), "SECURE REMOTE"),
        "endpoint": (RGBColor(13, 148, 136), "ENDPOINT"),
        "plc":      (RGBColor(51, 65, 85),   "OT ASSET"),
        "server":   (RGBColor(37, 99, 235),  "SYSTEM / SW"),
    }

    zones = result.ppt_zones[:5]
    num_zones = max(len(zones), 1)
    start_y, total_h, gap_y = 0.86, 6.38, 0.28  # 층간 여백을 넓혀 라벨 겹침 방지
    zone_h = (total_h - gap_y * (num_zones - 1)) / num_zones
    node_anchors = {}

    for idx, zone in enumerate(zones):
        zy = start_y + idx * (zone_h + gap_y)
        lane_bg, lane_bd = SWIMLANE_THEMES[idx % len(SWIMLANE_THEMES)]

        zb = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.35), Inches(zy), Inches(12.25), Inches(zone_h))
        zb.fill.solid(); zb.fill.fore_color.rgb = lane_bg; zb.line.color.rgb = lane_bd; zb.line.width = Pt(1.25)
        zb.shadow.inherit = False

        zh = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.35), Inches(zy), Inches(2.30), Inches(min(0.40, zone_h * 0.42)))
        zh.fill.solid(); zh.fill.fore_color.rgb = NAVY; zh.line.fill.background()
        zh.shadow.inherit = False
        tf_zh = zh.text_frame; tf_zh.word_wrap = True
        tf_zh.margin_left = Inches(0.10); tf_zh.margin_right = Inches(0.06); tf_zh.margin_top = tf_zh.margin_bottom = 0
        p_zh = tf_zh.paragraphs[0]
        p_zh.text = zone.zone_name.split("(")[0].strip()
        p_zh.font.size = Pt(9.0); p_zh.font.bold = True; p_zh.font.color.rgb = WHITE

        if "(" in zone.zone_name:
            sub_txt = "(" + zone.zone_name.split("(", 1)[1]
            zsub = s2.shapes.add_textbox(Inches(0.45), Inches(zy + min(0.42, zone_h * 0.44)), Inches(2.15), Inches(zone_h - 0.46))
            zsub.text_frame.word_wrap = True
            p_sub = zsub.text_frame.paragraphs[0]
            p_sub.text = sub_txt; p_sub.font.size = Pt(7.8); p_sub.font.color.rgb = DARK_TEXT

        nodes = zone.nodes[:5]
        n_count = max(len(nodes), 1)
        area_x, area_w = 2.80, 9.55
        gap_x = 0.72 if n_count <= 4 else 0.42
        node_w = min(1.88, (area_w - gap_x * (n_count - 1)) / n_count)
        node_h = min(0.70, zone_h - 0.22)
        node_y = zy + (zone_h - node_h) / 2 + 0.03

        for n_idx, node in enumerate(nodes):
            nx = area_x + n_idx * (node_w + gap_x)
            accent_rgb, tag_txt = CARD_ACCENTS.get(getattr(node, "icon_type", "server"), (RGBColor(71, 85, 105), "NODE"))

            card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx), Inches(node_y + 0.06), Inches(node_w), Inches(node_h - 0.06))
            card.fill.solid(); card.fill.fore_color.rgb = WHITE; card.line.color.rgb = ZONE_BORDER; card.line.width = Pt(1.25)
            card.shadow.inherit = False
            tf_c = card.text_frame; tf_c.word_wrap = True
            tf_c.margin_left = tf_c.margin_right = Inches(0.05); tf_c.margin_top = Inches(0.11); tf_c.margin_bottom = Inches(0.03)
            p_n = tf_c.paragraphs[0]
            p_n.text = node.label; p_n.font.size = Pt(8.0); p_n.font.bold = True; p_n.font.color.rgb = DARK_TEXT; p_n.alignment = PP_ALIGN.CENTER

            pill = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx + 0.16), Inches(node_y - 0.04), Inches(node_w - 0.32), Inches(0.18))
            pill.fill.solid(); pill.fill.fore_color.rgb = accent_rgb; pill.line.fill.background()
            pill.shadow.inherit = False
            tf_p = pill.text_frame; tf_p.margin_left = tf_p.margin_right = tf_p.margin_top = tf_p.margin_bottom = 0
            pp = tf_p.paragraphs[0]
            pp.text = tag_txt; pp.font.size = Pt(6.2); pp.font.bold = True; pp.font.color.rgb = WHITE; pp.alignment = PP_ALIGN.CENTER

            node_anchors[node.node_id] = {
                "zone_idx": idx, "cx": nx + node_w / 2, "cy": node_y + node_h / 2,
                "top": (nx + node_w / 2, node_y - 0.04), "bottom": (nx + node_w / 2, node_y + node_h),
                "left": (nx, node_y + node_h / 2 + 0.03), "right": (nx + node_w, node_y + node_h / 2 + 0.03),
            }

    # 연결선 및 비겹침 캡슐 라벨 배치
    bypass_count = 0
    for e_idx, edge in enumerate(result.ppt_edges[:12]):
        if edge.source_id in node_anchors and edge.target_id in node_anchors:
            src, dst = node_anchors[edge.source_id], node_anchors[edge.target_id]
            zone_diff = abs(dst["zone_idx"] - src["zone_idx"])
            is_horizontal = (zone_diff == 0)
            is_skip_zone = (zone_diff >= 2)  # 2개 층 이상 건너뛰는 장거리 연결선

            if is_horizontal:
                x1, y1 = src["right"] if src["cx"] <= dst["cx"] else src["left"]
                x2, y2 = dst["left"] if src["cx"] <= dst["cx"] else dst["right"]
                conn_type = MSO_CONNECTOR.STRAIGHT
            elif is_skip_zone:
                # 중간 층 카드를 관통하지 않도록 우측 전용 통로(x=12.75)로 우회 연결
                bypass_x = 12.72 + (bypass_count % 3) * 0.14
                bypass_count += 1
                x1, y1 = src["right"]
                x2, y2 = dst["right"]
                # 3개 직각 선분으로 우회 경로 생성
                c1 = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(bypass_x), Inches(y1))
                c2 = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(bypass_x), Inches(y1), Inches(bypass_x), Inches(y2))
                c3 = s2.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(bypass_x), Inches(y2), Inches(x2), Inches(y2))
                for c_seg in (c1, c2, c3):
                    c_seg.line.color.rgb = RGBColor(2, 132, 199); c_seg.line.width = Pt(1.4)
                    c_seg.line.dash_style = MSO_LINE_DASH_STYLE.DASH
                if edge.label:
                    short_lbl = edge.label[:12] + (".." if len(edge.label) > 12 else "")
                    lbl_bg = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bypass_x - 0.52), Inches((y1 + y2) / 2 - 0.09), Inches(1.04), Inches(0.18))
                    lbl_bg.fill.solid(); lbl_bg.fill.fore_color.rgb = WHITE; lbl_bg.line.color.rgb = RGBColor(2, 132, 199); lbl_bg.line.width = Pt(0.75)
                    lbl_bg.shadow.inherit = False
                    tf_e = lbl_bg.text_frame; tf_e.margin_left = tf_e.margin_right = tf_e.margin_top = tf_e.margin_bottom = 0
                    p_e = tf_e.paragraphs[0]; p_e.text = short_lbl; p_e.font.size = Pt(6.2); p_e.font.bold = True; p_e.font.color.rgb = RGBColor(2, 132, 199); p_e.alignment = PP_ALIGN.CENTER
                continue
            elif src["zone_idx"] < dst["zone_idx"]:
                x1, y1 = src["bottom"]; x2, y2 = dst["top"]; conn_type = MSO_CONNECTOR.ELBOW
            else:
                x1, y1 = src["top"]; x2, y2 = dst["bottom"]; conn_type = MSO_CONNECTOR.ELBOW

            conn = s2.shapes.add_connector(conn_type, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
            conn.line.color.rgb = RGBColor(71, 85, 105); conn.line.width = Pt(1.4)

            if edge.label:
                short_lbl = edge.label[:14] + (".." if len(edge.label) > 14 else "")
                if is_horizontal:
                    lbl_w = max(abs(x2 - x1) + 0.16, 0.78)
                    tb = s2.shapes.add_textbox(Inches((x1 + x2) / 2 - lbl_w / 2), Inches(y1 - 0.21), Inches(lbl_w), Inches(0.18))
                    tf_e = tb.text_frame; tf_e.margin_left = tf_e.margin_right = tf_e.margin_top = tf_e.margin_bottom = 0
                    p_e = tf_e.paragraphs[0]; p_e.text = short_lbl; p_e.font.size = Pt(6.4); p_e.font.bold = True; p_e.font.color.rgb = NAVY; p_e.alignment = PP_ALIGN.CENTER
                else:
                    # 인접 층간 라벨이 좌우로 겹치지 않도록 지그재그 오프셋 적용
                    stagger_y = -0.13 if (e_idx % 2 == 0) else -0.04
                    lbl_bg = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches((x1 + x2) / 2 - 0.54), Inches((y1 + y2) / 2 + stagger_y), Inches(1.08), Inches(0.17))
                    lbl_bg.fill.solid(); lbl_bg.fill.fore_color.rgb = WHITE; lbl_bg.line.color.rgb = RGBColor(100, 116, 139); lbl_bg.line.width = Pt(0.75)
                    lbl_bg.shadow.inherit = False
                    tf_e = lbl_bg.text_frame; tf_e.margin_left = tf_e.margin_right = tf_e.margin_top = tf_e.margin_bottom = 0
                    p_e = tf_e.paragraphs[0]; p_e.text = short_lbl; p_e.font.size = Pt(6.3); p_e.font.bold = True; p_e.font.color.rgb = NAVY; p_e.alignment = PP_ALIGN.CENTER

    # =========================================================================
    # 슬라이드 3: [시안 C] To-Be 트래픽·데이터 흐름도 (16:9 와이드 배치)
    # =========================================================================
    s3_flow = prs.slides.add_slide(blank_layout)
    h3f = s3_flow.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.62))
    h3f.fill.solid(); h3f.fill.fore_color.rgb = NAVY; h3f.line.fill.background()
    h3f.text_frame.text = "  3. To-Be 보안 트래픽 및 데이터 흐름도 (프로토콜 · 통제 경로 · 개별 편집 가능)"
    h3f.text_frame.paragraphs[0].font.size = Pt(17); h3f.text_frame.paragraphs[0].font.bold = True; h3f.text_frame.paragraphs[0].font.color.rgb = WHITE

    LEGEND_C = [
        (NAVY,                   "━ 10G 백본/제어"),
        (RGBColor(37, 99, 235),  "━ 1G IT/일반통신"),
        (RGBColor(124, 58, 237), "┄ SPAN/TAP 미러링"),
        (RGBColor(234, 88, 12),  "━ 물리적 단방향"),
        (RGBColor(5, 150, 105),  "━ 현장 프로토콜"),
    ]
    lx = 5.15
    for l_rgb, l_txt in LEGEND_C:
        lb = s3_flow.shapes.add_textbox(Inches(lx), Inches(0.66), Inches(1.58), Inches(0.24))
        pl = lb.text_frame.paragraphs[0]
        pl.text = l_txt; pl.font.size = Pt(8.2); pl.font.bold = True; pl.font.color.rgb = l_rgb
        lx += 1.60

    render_mermaid_to_editable_ppt_slide(s3_flow, active_mermaid, top_offset_in=0.95)

    # =========================================================================
    # 슬라이드 4: 규제 충족 및 Zone 세그멘테이션 정책 매트릭스
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    h4 = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.75))
    h4.fill.solid(); h4.fill.fore_color.rgb = NAVY; h4.line.fill.background()
    h4.text_frame.text = "  4. 규제 충족 및 Zone 세그멘테이션 정책 매트릭스"
    h4.text_frame.paragraphs[0].font.size = Pt(20); h4.text_frame.paragraphs[0].font.bold = True; h4.text_frame.paragraphs[0].font.color.rgb = WHITE

    items = result.compliance_matrix[:8]
    t_shape = s4.shapes.add_table(len(items) + 1, 5, Inches(0.4), Inches(1.0), Inches(12.53), Inches(6.0))
    table = t_shape.table
    for i, w in enumerate([Inches(1.9), Inches(1.7), Inches(2.8), Inches(3.0), Inches(3.13)]):
        table.columns[i].width = w
    for c_idx, h_text in enumerate(["조항/세그먼트 구간", "보안 영역", "As-Is 취약점/혼재", "To-Be 통제/허용정책", "충족 근거"]):
        cell = table.cell(0, c_idx); cell.fill.solid(); cell.fill.fore_color.rgb = NAVY; cell.text = h_text
        cell.text_frame.paragraphs[0].font.size = Pt(10); cell.text_frame.paragraphs[0].font.bold = True; cell.text_frame.paragraphs[0].font.color.rgb = WHITE
    for r_idx, item in enumerate(items, start=1):
        for c_idx, val in enumerate([item.requirement_id, item.category, item.as_is_gap, item.to_be_control, item.justification]):
            cell = table.cell(r_idx, c_idx); cell.fill.solid(); cell.fill.fore_color.rgb = ZONE_BG if r_idx % 2 == 0 else WHITE; cell.text = val
            cell.text_frame.paragraphs[0].font.size = Pt(9); cell.text_frame.paragraphs[0].font.color.rgb = DARK_TEXT

    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out.getvalue()
# ==========================================
# 5. 좌측 사이드바: 프로젝트 히스토리 불러오기 + 선택형 컨트롤
# ==========================================
SOLUTIONS_LIST = [
    "없음 (신규 구축)",
    "Claroty CTD (OT 수동형 자산 가시성/위협 탐지)",
    "Claroty xDome (클라우드 기반 OT/IoT 보안 플랫폼)",
    "Claroty Edge (SPAN 불가 구간 능동형 자산 수집)",
    "Claroty Medigate / xDome Healthcare (의료기기 IoMT 자산·위협 관리)",
    "Claroty SRA / xSA (OT 전용 안전한 원격접속)",
    "산업용 방화벽 (FortiGate Rugged / Hirschmann / Stratix)",
    "일방향 망연계 (Data Diode - 제어망→업무망 단방향 전송)",
    "양방향 망연계 (IDMZ 중계 및 패치/파일 전송)",
    "산업용 L2/L3 보안 스위치 (Cisco IE / Hirschmann / Rockwell Stratix)",
    "발전 제어망 전용 백신/화이트리스트 (Trellix / AhnLab EPS 등)",
    "매체제어 및 휴대용 저장매체(USB) 반입통제 솔루션",
    "발전소 엔지니어링 워크스테이션(EWS) 접근통제/PAM",
    "의료기기 전용 마이크로 세그멘테이션 (NAC/방화벽 정책 연동)",
    "PACS / EMR 연동 구간 전용 보안 게이트웨이",
    "일반 IT/경계 방화벽 (Palo Alto / Fortinet / SECUI 등)",
    "제로트러스트 네트워크 접근 (ZTNA / SDP)",
    "IDAM / 통합계정권한관리 (IAM / PAM)",
    "DLP / 문서중앙화 / DRM (데이터 등급별 유출방지)",
    "망분리 VDI / 논리적·물리적 망분리 게이트웨이",
    "WAF / 웹방화벽 및 DDoS 대응장비",
    "클라우드 보안 (CSPM / CWPP / 클라우드 방화벽)",
    "NAC (네트워크 접근제어)",
    "통합로그 / SIEM / SOAR 관제 플랫폼"
]

with st.sidebar:
    st.header("📂 프로젝트 및 히스토리")
    project_title = st.text_input("현재 프로젝트/고객사명", value="신규 OT 보안 설계 프로젝트")

    saved_records = load_history_records()
    if saved_records:
        options_map = {f"[{r.get('Timestamp', '')[:16]}] {r.get('Project_Title', '무제')}": r for r in saved_records}
        hist_labels = ["(새 프로젝트 작성)"] + list(options_map.keys())
        
        current_label = st.session_state.get("current_loaded_hist", "(새 프로젝트 작성)")
        default_idx = hist_labels.index(current_label) if current_label in hist_labels else 0

        selected_hist_label = st.selectbox("📂 저장된 히스토리 바로보기", hist_labels, index=default_idx)

        if selected_hist_label != current_label:
            st.session_state["current_loaded_hist"] = selected_hist_label
            if selected_hist_label == "(새 프로젝트 작성)":
                st.session_state["chat_history"] = []
                st.session_state["latest_design_json"] = None
            else:
                rec = options_map[selected_hist_label]
                st.session_state["chat_history"] = json.loads(rec.get("Chat_History_JSON", "[]"))
                st.session_state["latest_design_json"] = rec.get("Latest_Design_JSON", "")
            st.rerun()
    else:
        st.caption("💡 Google Sheets 연동 완료 시 작업 내역이 자동 저장됩니다.")

    st.markdown("---")
    st.header("1. AI 추론 모델")
    MODEL_OPTIONS = {
        "Gemini 4 Hydrogen (멀티모달 문서·도면 분석)": "gemini-4-hydrogen",
    }
    selected_model_label = st.selectbox("모델 선택", list(MODEL_OPTIONS.keys()), index=0)
    selected_model_id = MODEL_OPTIONS[selected_model_label]

    st.header("2. 보안 솔루션 선택 (자동 참조)")
    current_solutions = st.multiselect(
        "현재 보유 솔루션 (As-Is)",
        SOLUTIONS_LIST,
        default=["일반 IT/경계 방화벽 (Palo Alto / Fortinet / SECUI 등)"]
    )
    custom_current = st.text_input("기타 보유 솔루션 직접 입력", placeholder="예: 시스코 ISE, 노후 방화벽")

    planned_solutions = st.multiselect(
        "도입 예정 솔루션 (To-Be)",
        [s for s in SOLUTIONS_LIST if s != "없음 (신규 구축)"],
        default=[
            "산업용 방화벽 (FortiGate Rugged / Hirschmann / Stratix)",
            "Claroty CTD (OT 수동형 자산 가시성/위협 탐지)",
            "Claroty SRA / xSA (OT 전용 안전한 원격접속)"
        ]
    )
    custom_planned = st.text_input("기타 도입 솔루션 직접 입력", placeholder="예: 자사 특화 관제, 신규 IDS")

    st.header("3. 적용 규제 및 표준 선택")
    selected_regs = st.multiselect(
        "보안 표준 / 규제 (IT · OT · 한국 특화)",
        [
            "IEC 62443-3-3 (SL-2 / 산업제어시스템 보안)",
            "IEC 62443-3-3 (SL-3 / 고위험 기반시설)",
            "N2SF (국가 망 보안체계 - C/S/O 등급 분리)",
            "ISO/IEC 27001 (정보보호 경영시스템)",
            "ISMS-P (정보보호 및 개인정보보호 관리체계)",
            "국내 주요정보통신기반시설 보호지침",
            "제로트러스트 가이드라인 2.0 (과기정통부/KISA)",
            "전자금융감독규정 / 금융보안원 가이드라인",
            "NIS2 Directive (EU 네트워크 및 정보보안 지침)",
            "IAEA NSS 17-T (원자력/발전 설비 사이버보안)",
            "의료법 / 의료기기 사이버보안 허가·심사 가이드라인"
        ],
        default=["IEC 62443-3-3 (SL-2 / 산업제어시스템 보안)", "국내 주요정보통신기반시설 보호지침"]
    )

    st.markdown("---")
    if st.button("🗑️ 현재 화면 대화 초기화", use_container_width=True):
        st.session_state["chat_history"] = []
        st.session_state["latest_design_json"] = None
        st.rerun()

# ==========================================
# 6. 메인 채팅 워크스페이스
# ==========================================
st.title("🛡️ IT/OT 보안 To-Be 아키텍트 AI (하이브리드)")
st.caption("좌측에서 **프로젝트명·규제·솔루션**을 설정하고, 하단 채팅창의 **클립(📎)**으로 파일을 첨부하면 자동 설계 및 Google Sheets 히스토리 저장이 진행됩니다.")

# 세션 초기화 시 Google Sheets의 가장 최근 히스토리 자동 복원
if "chat_history" not in st.session_state:
    recent_records = load_history_records()
    if recent_records:
        try:
            latest_rec = recent_records[0]
            st.session_state["chat_history"] = json.loads(latest_rec.get("Chat_History_JSON", "[]"))
            st.session_state["latest_design_json"] = latest_rec.get("Latest_Design_JSON", "")
            st.session_state["current_loaded_hist"] = f"[{latest_rec.get('Timestamp', '')[:16]}] {latest_rec.get('Project_Title', '무제')}"
        except Exception:
            st.session_state["chat_history"] = []
            st.session_state["latest_design_json"] = None
    else:
        st.session_state["chat_history"] = []
        st.session_state["latest_design_json"] = None

if "latest_design_json" not in st.session_state:
    st.session_state["latest_design_json"] = None

def render_design_card(result_dict: dict, msg_idx: int):
    result_obj = ArchitectureDesignOutput(**result_dict)
    st.markdown(result_obj.assistant_reply)

    pptx_bytes = build_editable_pptx(result_obj)
    st.download_button(
        label=f"📊 편집 가능한 PowerPoint(.pptx) 다운로드 (버전 #{msg_idx})",
        data=pptx_bytes,
        file_name=f"{project_title}_ToBe_v{msg_idx}.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        key=f"dl_pptx_{msg_idx}",
        type="primary"
    )
def render_mermaid_diagram(mermaid_code: str, height: int = 540):
    safe_code = mermaid_code.replace("`", "\\`").replace("</script>", "<\\/script>")
    html_code = f"""
    <div id="mermaid-wrap" style="background:#ffffff; padding:16px; border-radius:8px; border:1px solid #e2e8f0; overflow-x:auto;">
      <pre class="mermaid" style="margin:0; font-family:'Malgun Gothic',sans-serif;">
{safe_code}
      </pre>
    </div>
    <script type="module">
      import mermaid from 'https://cdn.jsdelivr.net/npm/mermaid@11/dist/mermaid.esm.min.mjs';
      mermaid.initialize({{ startOnLoad: false, theme: 'default', securityLevel: 'loose' }});
      await mermaid.run({{ querySelector: '.mermaid' }});
    </script>
    """
    components.html(html_code, height=height, scrolling=True)
    
    t1, t2, t3 = st.tabs(["📊 구성도 미리보기", "📋 규제·세그멘테이션 매트릭스", "📝 설계 요약 및 Mermaid 코드"])
    with t1:
        render_mermaid_diagram(current_code, height=520)
    with t2:
        df = pd.DataFrame([item.model_dump() for item in result_obj.compliance_matrix])
        df.columns = ["조항/세그먼트 구간", "보안 영역", "As-Is 취약점/혼재", "To-Be 통제/허용정책", "충족 근거"]
        st.dataframe(df, use_container_width=True)
    with t3:
        st.write(result_obj.executive_summary)
        for z in result_obj.identified_zones:
            st.markdown(f"- {z}")
        st.code(result_obj.mermaid_code, language="mermaid")

for idx, msg in enumerate(st.session_state["chat_history"]):
    with st.chat_message(msg["role"]):
        if msg["role"] == "user":
            if msg.get("files"):
                st.caption("📎 첨부 파일: " + ", ".join(msg["files"]))
            st.markdown(msg["text"])
        else:
            render_design_card(msg["design_data"], msg_idx=idx)

user_msg = st.chat_input(
    "설계 요구사항을 입력하거나, 생성된 구성도의 수정 지시를 입력하세요 (좌측 선택 조건 자동 참조)...",
    accept_file="multiple",
    file_type=["pdf", "png", "jpg", "jpeg", "xlsx", "csv"]
)

if user_msg:
    text_input = user_msg.text.strip() if user_msg.text else ""
    uploaded_files = user_msg.files if user_msg.files else []

    if not text_input and not uploaded_files:
        st.stop()

    all_current = list(current_solutions)
    if custom_current.strip():
        all_current.extend([i.strip() for i in custom_current.split(",") if i.strip()])

    all_planned = list(planned_solutions)
    if custom_planned.strip():
        all_planned.extend([i.strip() for i in custom_planned.split(",") if i.strip()])

    file_names = [f.name for f in uploaded_files]
    display_text = text_input if text_input else "좌측에 선택한 솔루션·규제 조건과 첨부 파일을 바탕으로 To-Be 아키텍처를 설계해 주세요."

    with st.chat_message("user"):
        if file_names:
            st.caption("📎 첨부 파일: " + ", ".join(file_names))
        st.markdown(display_text)

    st.session_state["chat_history"].append({
        "role": "user",
        "text": display_text,
        "files": file_names
    })

    api_key = os.environ.get("GEMINI_API_KEY") or st.secrets.get("GEMINI_API_KEY", "")
    if not api_key:
        st.error("GEMINI_API_KEY가 설정되지 않았습니다. Streamlit Secrets 설정을 확인해 주세요.")
        st.stop()

    client = genai.Client(api_key=api_key)
    gemini_files = []
    temp_paths = []
    excel_summaries = []

    with st.chat_message("assistant"):
        try:
            with st.spinner("사이드바 선택 조건 및 첨부 파일 분석 중..."):
                for uf in uploaded_files:
                    fname = uf.name
                    fbytes = uf.getvalue()
                    if fname.lower().endswith((".xlsx", ".csv")):
                        excel_summaries.append(summarize_claroty_assets(fbytes, fname))
                    else:
                        suffix = os.path.splitext(fname)[1]
                        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                            tmp.write(fbytes)
                            temp_paths.append(tmp.name)
                        gemini_files.append(client.files.upload(file=temp_paths[-1]))

                prev_context = ""
                if st.session_state["latest_design_json"]:
                    prev_context = f"\n[이전 버전 To-Be 설계 JSON (수정 요청 또는 변경된 사이드바 조건을 이 구조에 반영할 것)]:\n{st.session_state['latest_design_json']}\n"

                excel_context = ""
                if excel_summaries:
                    excel_context = "\n[첨부된 Claroty 식별 자산 인벤토리 요약]:\n" + "\n\n".join(excel_summaries) + "\n"

                full_prompt = f"""
                [프로젝트명]: {project_title}
                [좌측 사이드바 선택 조건 (필수 반영)]
                - 적용 규제 및 표준: {', '.join(selected_regs) if selected_regs else 'IEC 62443 기본 기준'}
                - 현재 보유 솔루션 (As-Is): {', '.join(all_current) if all_current else '없음'}
                - 도입 예정 솔루션 (To-Be): {', '.join(all_planned) if all_planned else '규제 충족에 필요한 표준 솔루션 자동 추천'}
                {prev_context}
                {excel_context}
                [사용자 채팅 지시사항]
                - {display_text}
                """

                # 503 트래픽 폭주 대비 점진적 재시도(Backoff) 및 안정화 모델 우회 로직
                all_candidates = [
                    "gemini-4-hydrogen",
                    "gemini-4-hydrogen",
                    "gemini-3.8-flash"]
                fallback_models = [selected_model_id] + [m for m in all_candidates if m != selected_model_id]
                if selected_model_id == "gemini-4-hydrogen":
                    fallback_models = ["gemini-4-hydrogen", "gemini-4-hydrogen", "gemini-3.8-flash"]

                response = None
                last_err = None

                for idx_m, m_id in enumerate(fallback_models):
                    try:
                        if idx_m > 0:
                            st.info(f"⏳ 서버 혼잡으로 재시도/보조 모델(`{m_id}`)로 자동 전환하여 진행합니다... ({idx_m}회차)")
                        response = client.models.generate_content(
                            model=m_id,
                            contents=gemini_files + [full_prompt],
                            config=types.GenerateContentConfig(
                                system_instruction=SYSTEM_PROMPT,
                                temperature=0.2,
                                response_mime_type="application/json",
                                response_schema=ArchitectureDesignOutput,
                            ),
                        )
                        break
                    except Exception as api_err:
                        last_err = api_err
                        err_msg = str(api_err)
                        if any(code in err_msg for code in ["503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED"]):
                            time.sleep(2 * (idx_m + 1))  # 2초 -> 4초 -> 6초 점진적 대기
                            continue
                        raise api_err

                if response is None:
                    raise last_err

                result_obj: ArchitectureDesignOutput = response.parsed
                result_dict = result_obj.model_dump()
                design_json_str = json.dumps(result_dict, ensure_ascii=False)

                st.session_state["latest_design_json"] = design_json_str
                new_idx = len(st.session_state["chat_history"])
                st.session_state["chat_history"].append({
                    "role": "assistant",
                    "design_data": result_dict
                })

                # Google Sheets에 자동 저장
                saved_ok = save_history_to_sheet(project_title, display_text, st.session_state["chat_history"], design_json_str)
                if saved_ok:
                    st.toast("✅ Google Sheets에 설계 히스토리가 자동 저장되었습니다.")

                render_design_card(result_dict, msg_idx=new_idx)

        except Exception as e:
            st.error(f"처리 중 오류가 발생했습니다: {e}")

        finally:
            for gf in gemini_files:
                try:
                    client.files.delete(name=gf.name)
                except Exception:
                    pass
            for tp in temp_paths:
                if os.path.exists(tp):
                    os.remove(tp)
