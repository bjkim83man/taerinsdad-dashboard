# v11.79: 관리자 과거 커밋 이력 초기화 · 최신 Git tree 보존 · 동시 저장 보호
# v11.78: 주요 미국 ETF 시세 59개 · Finviz 일봉 경량 이미지 · 2/3열 선택 · 순차 요청 및 재호출 제한
# v11.77: 미국 위험신호 날짜 표시 함수 실행 순서 오류 수정 · 전략/저장 구조 유지
# v11.76: 미국 위험신호/인버스 혼용 공통 HTS Excel 및 단일 GitHub 결과 · HYG/IEI 4개월 신용 안전핀
# v11.75: 미국 위험신호 QQQ/TIP 6개월 월봉 이동평균 · 구버전 저장 결과 표시 방지
# v11.74: 데이터 점검 명칭 변경 · 주요 수주잔고 원본 PNG 3열 연속 스크롤 · 주요일정 일반 표
# v11.73: 주요 일정 메뉴 · 일정 시트만 경량 저장 및 조회
# v11.72: 업종 수급 오실레이터 페이지 분할 제거 · 기존 3열 크기 유지
# v11.71: 업종 수급 오실레이터 원본 PNG 경량 저장 및 조회
# v11.70: 국내 ETF 좌수증가 Top30 경량 업로드 및 저장
# v11.69: 회원 홈 · 국내/미국 월단위 비중 자동연동 · 경량 요약 저장
# v11.68: 회원 전용 비밀번호 인증 추가 · 기존 전략 및 계산 유지
# v11.67: 미국 월단위 현금100% 표시/비중해석 교정 · 불필요 SPY 변동성 제한 완전 삭제 · 투자전략과 다른 메뉴 유지
# v11.65: 미국 월단위 V8.2 + 개선안 2조건(RESEARCH_TWO) · 날짜 및 전체평가기간 복구
# v11.64: 미국 월단위 V8.2 · 이상가격 ETF 과거 전체 자동 제외 폐지, 티커/날짜 검사 및 실행 중단 · 기존 화면 유지
import streamlit as st
import pandas as pd
import numpy as np
import yfinance as yf
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from datetime import datetime, timedelta
import io, contextlib, traceback, time
import base64, pickle, requests, gzip, re, gc, zipfile, math, posixpath
from xml.etree import ElementTree as ET

# v11.63: 미국 52주 최신 2018~ 52W/GROWTH 변동성 조건반영 · 미국 월간 V8.2 SPY 변동성 제한 반영 · 출력형식 유지
# v11.62: 미국 인버스 혼용 전략 원문 텍스트 전 구간 카드화 · 표/그래프/신호 로직 유지
# v11.61: 미국 인버스 혼용 결과 확정/임시 상세 박스 표시 · 기존 표/그래프 유지
# v11.60: 투자전략 메뉴 신설(맨 아래) · 미국 인버스 혼용 전략 독립 Excel/GitHub 계산 · 주도주업종 재배치
# v11.59: 국내 월단위 V2.6 · Breadth 60~75% 3M RS Top3 + 기존 적응형 변동성 제한, 화면 동일 양식
# v11.58: 미국 52주 개선전략 연도별 수익률 표 연도 표시 오류 수정
# v11.57: 미국 52주 개선전략 + 미국 ETF RS/Sortino를 공통 HTS Excel(DB) 입력으로 전환 · 해당 2개 메뉴 Yahoo 미사용
# v11.56: 일본·대만 v6.1 DAILY-FIRST + 아시아 피어그룹 일본·대만 종목/테마 확장
# v11.54: 미국 52주 신고가 전략 분할가격 오류 방어 · 데이터 처리만 수정, 기존 결과화면 유지
# v11.53: 미국 월단위 리밸런싱 티커 헤더(SPY/SOXX 등) 인식 복구 · 52개 전략 ETF만 사용
# v11.52: 한국 Fear & Greed 3-tuple 경량 결과 그래프 렌더링 수정
# v11.51: F&G·AI 화면 전용 경량 저장 · 필요한 그래프만 GitHub 저장
# v11.45: iPhone·Android 모바일 보기 강화 · safe-area/표/사이드바/1열 레이아웃 보정
# v11.44: 한국 일별 수급 2파트 재배치 · 기관 평균순위 2종 상위 50개 정확히 표시
# v11.43: 주도주·업종에 한국 일별 수급 동향 점검 추가 · KRX 매수대금/시총대비 Top50
# v11.42: 시장지표 5번째 한국 과매도 과매수 점검(SIO) 추가 · 날짜 시트 자동 인식
# v11.41: 미국 월단위 V8.1 52개 ETF + SUPER70 파라미터 반영
# v11.40: 국내/미국 월단위 리밸런싱을 HTS 직접 수집 ETF 엑셀 기반 코드로 교체
# v11.39: 일본·대만 VERIFIED v4 유지 + exchange_calendars 의존성 제거(실제 거래일 자동 추론)
# v11.38: 일본·대만 VERIFIED QUOTES v4 / FULL THEME VISIBILITY 반영
# v11.37: 일본·대만 시세점검 EXPANDED VERSION 반영 + 대만 .TW/.TWO 자동 fallback + Ticker Health Check
# v11.36: 한국 ETF 소라티노/상대강도 run_korea_sector NameError 수정
# v11.29: 월단위 전략 이번달/다음달 미리체크 요약 강화 + 미국 월말 신호 계산 수정 + 기존 v11.28 기능 유지
st.set_page_config(page_title="태린이아빠 Market Dashboard", page_icon="📊", layout="wide")

# v11.68: 회원 인증 — 모든 데이터 조회 및 메뉴 렌더링 전에 실행
import hashlib
import hmac

def require_member_login():
    try:
        expected = st.secrets["MEMBER_PASSWORD"]
        if not isinstance(expected, str) or not expected.strip():
            raise ValueError("Missing member password")
    except Exception:
        st.title("태린이아빠 Market Dashboard")
        st.warning("회원 인증 설정 중입니다. 관리자에게 문의해 주세요.")
        st.stop()

    fingerprint = hashlib.sha256(expected.encode("utf-8")).hexdigest()
    current = st.session_state.get("_member_auth_fingerprint", "")
    if hmac.compare_digest(current, fingerprint):
        return

    # 비밀번호 변경 또는 미인증 상태에서는 관리자 인증도 초기화
    if current or st.session_state.get("admin_authenticated"):
        st.session_state.clear()
    st.title("🔒 태린이아빠 Market Dashboard")
    st.subheader("유튜브 멤버십 회원 전용 서비스")
    st.info("비밀번호는 유튜브 커뮤니티 멤버십 전용 게시글에서 확인하실 수 있습니다.\n\n회원 전용 서비스 보호를 위해 비밀번호는 1~2주마다 변경됩니다.\n\n비밀번호의 외부 공유는 삼가 부탁드립니다.")
    with st.form("member_login_form", clear_on_submit=True):
        entered = st.text_input("회원 전용 비밀번호", type="password", placeholder="비밀번호를 입력해 주세요.")
        submitted = st.form_submit_button("입장하기", use_container_width=True)
    if submitted:
        if hmac.compare_digest(entered.encode("utf-8"), expected.encode("utf-8")):
            st.session_state["_member_auth_fingerprint"] = fingerprint
            st.rerun()
        else:
            st.error("비밀번호가 맞지 않습니다. 최신 커뮤니티 게시글을 확인해 주세요.")
    st.link_button("유튜브 커뮤니티 바로가기", "https://www.youtube.com/@Taerins_Dad/posts", use_container_width=True)
    st.stop()

require_member_login()



# ============================================================
# v10: GitHub 영구 저장
# - 앱 접속은 저장된 결과만 읽음
# - 관리자 업데이트 때만 계산 후 GitHub data repo에 저장
# - 별도 data repo 사용 권장: 저장할 때 Streamlit 앱 자체가 재배포되지 않음
# ============================================================
GH_OWNER = st.secrets.get("GITHUB_OWNER", "bjkim83man")
GH_DATA_REPO = st.secrets.get("GITHUB_DATA_REPO", "taerinsdad-dashboard-data")
GH_BRANCH = st.secrets.get("GITHUB_BRANCH", "main")
GH_TOKEN = st.secrets.get("GITHUB_TOKEN", "")

def _gh_headers():
    h = {
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    if GH_TOKEN:
        h["Authorization"] = f"Bearer {GH_TOKEN}"
    return h


@st.cache_data(ttl=300, show_spinner=False)
def github_storage_stats():
    """
    GitHub API에서 데이터 저장소 전체 크기와 dashboard_data 현재 파일 합계를 조회.
    - repo size: GitHub가 보고하는 저장소 전체 크기(KB, 커밋 이력 포함)
    - current data: dashboard_data 폴더의 현재 파일 size 합계
    """
    if not GH_OWNER or not GH_DATA_REPO:
        return {"ok": False, "error": "GitHub 저장소 설정이 없습니다."}

    try:
        repo_url = f"https://api.github.com/repos/{GH_OWNER}/{GH_DATA_REPO}"
        r = requests.get(repo_url, headers=_gh_headers(), timeout=20)
        r.raise_for_status()
        repo_info = r.json()
        repo_size_kb = float(repo_info.get("size", 0) or 0)

        folder_url = (
            f"https://api.github.com/repos/{GH_OWNER}/{GH_DATA_REPO}"
            f"/contents/dashboard_data"
        )
        fr = requests.get(
            folder_url,
            headers=_gh_headers(),
            params={"ref": GH_BRANCH},
            timeout=20,
        )

        data_bytes = 0
        file_count = 0
        if fr.status_code == 200:
            items = fr.json()
            if isinstance(items, list):
                for item in items:
                    if isinstance(item, dict) and item.get("type") == "file":
                        data_bytes += int(item.get("size", 0) or 0)
                        file_count += 1
        elif fr.status_code != 404:
            fr.raise_for_status()

        return {
            "ok": True,
            "repo_mb": repo_size_kb / 1024.0,
            "current_data_mb": data_bytes / (1024.0 * 1024.0),
            "file_count": file_count,
            "repo": f"{GH_OWNER}/{GH_DATA_REPO}",
        }
    except Exception as e:
        return {"ok": False, "error": str(e)}

# v11.79: data repository only; keep the entire current Git tree byte-for-byte.
def _reset_history_git(remote, branch, workdir, env):
    import subprocess
    def git(*args):
        try:
            p = subprocess.run(["git", "-C", workdir, *args], env=env,
                               capture_output=True, text=True, timeout=180, check=False)
        except subprocess.TimeoutExpired:
            raise RuntimeError("Git 작업 시간 초과. 원격 상태를 확인한 뒤 다시 시도하세요.") from None
        if p.returncode:
            # Do not expose raw stderr: it can contain credentials or internal URLs.
            raise RuntimeError(f"Git {args[0]} 실패. 권한/브랜치 보호/동시 업데이트 여부를 확인하세요.")
        return p.stdout.strip()
    ref = "refs/heads/" + branch
    git("init", "--bare", "--quiet")
    git("check-ref-format", ref)
    refs = git("ls-remote", "--heads", "--tags", remote).splitlines()
    parsed = [line.split("\t", 1) for line in refs if "\t" in line]
    if len(parsed) != 1 or parsed[0][1] != ref:
        raise RuntimeError("다른 브랜치/태그가 있거나 대상 브랜치가 없습니다. 안전을 위해 초기화하지 않습니다.")
    old = parsed[0][0]
    git("fetch", "--quiet", "--depth=1", "--no-tags", remote, ref)
    if git("rev-parse", "FETCH_HEAD") != old:
        raise RuntimeError("초기화 중 다른 업데이트가 발생했습니다. 변경 없이 중단합니다.")
    tree = git("rev-parse", old + "^{tree}")
    entries = git("ls-tree", "-r", "--name-only", tree, "dashboard_data").splitlines()
    if not entries or not any(p.endswith(".pkl") for p in entries):
        raise RuntimeError("현재 결과 파일을 찾지 못해 초기화를 중단합니다.")
    # A shallow fetch hides parents from rev-list, so inspect the raw commit object.
    raw = git("cat-file", "-p", old).split("\n\n", 1)[0]
    if not any(line.startswith("parent ") for line in raw.splitlines()):
        return {"changed": False, "files": len(entries), "tree": tree}
    new = git("-c", "user.name=Dashboard Maintenance", "-c", "user.email=dashboard-maintenance@users.noreply.github.com",
              "-c", "commit.gpgsign=false", "commit-tree", tree, "-m", "Reset data history; preserve current files")
    if git("rev-parse", new + "^{tree}") != tree:
        raise RuntimeError("파일 내용 검증 실패. 초기화하지 않습니다.")
    new_raw = git("cat-file", "-p", new).split("\n\n", 1)[0]
    if any(line.startswith("parent ") for line in new_raw.splitlines()):
        raise RuntimeError("신규 커밋 검증 실패. 초기화하지 않습니다.")
    # Atomic compare-and-swap: a concurrent save must never be overwritten.
    git("push", "--porcelain", f"--force-with-lease={ref}:{old}", remote, f"{new}:{ref}")
    try:
        current = git("ls-remote", "--refs", remote, ref)
    except RuntimeError:
        raise RuntimeError("전환 요청은 성공했지만 원격 재확인에 실패했습니다. GitHub에서 현재 상태를 확인하세요.") from None
    if current != f"{new}\t{ref}":
        raise RuntimeError("전환 후 원격에 추가 변경이 감지되었습니다. 재초기화하지 말고 최신 상태를 확인하세요.")
    return {"changed": True, "files": len(entries), "tree": tree}


def github_reset_data_history():
    import os, shutil, tempfile
    if not st.session_state.get("admin_authenticated"):
        raise RuntimeError("관리자 인증이 필요합니다.")
    if (str(GH_OWNER).lower(), str(GH_DATA_REPO).lower()) != ("bjkim83man", "taerinsdad-dashboard-data"):
        raise RuntimeError("지정된 전용 데이터 저장소에서만 초기화할 수 있습니다.")
    if not GH_TOKEN or not shutil.which("git"):
        raise RuntimeError("GITHUB_TOKEN 또는 Git 실행 환경이 없습니다.")
    remote = f"https://github.com/{GH_OWNER}/{GH_DATA_REPO}.git"
    # No token in the URL, command line, logs or disk. Use process-only Git config.
    env = {k: v for k, v in os.environ.items() if not k.startswith("GIT_")}
    auth = base64.b64encode(f"x-access-token:{GH_TOKEN}".encode()).decode()
    env.update({"GIT_TERMINAL_PROMPT": "0", "GIT_CONFIG_NOSYSTEM": "1",
                "GIT_CONFIG_GLOBAL": os.devnull, "GIT_CONFIG_COUNT": "2",
                "GIT_CONFIG_KEY_0": "http.https://github.com/.extraheader",
                "GIT_CONFIG_VALUE_0": "Authorization: Basic " + auth,
                "GIT_CONFIG_KEY_1": "credential.helper", "GIT_CONFIG_VALUE_1": ""})
    with tempfile.TemporaryDirectory(prefix="dashboard-history-") as folder:
        try:
            return _reset_history_git(remote, GH_BRANCH, folder, env)
        finally:
            # Only caches, not saved results or session data, are invalidated.
            github_storage_stats.clear()
            _github_fetch_raw_cached.clear()


def _figure_marker(fig):
    """Matplotlib figure를 이미지 대신 숫자 좌표 중심으로 저장한다."""
    try:
        axes = []
        positions = []
        figure_has_bars = any(len(ax.patches) > 0 for ax in fig.axes)
        for idx, ax in enumerate(fig.axes):
            pos = tuple(round(float(v), 5) for v in ax.get_position().bounds)
            sharex_with = None
            for j, p in enumerate(positions):
                if all(abs(a-b) < 1e-4 for a,b in zip(pos,p)):
                    sharex_with = j
                    break
            positions.append(pos)
            axd = {
                "title": ax.get_title(), "xlabel": ax.get_xlabel(), "ylabel": ax.get_ylabel(),
                "position": pos, "sharex_with": sharex_with,
                "ylim": tuple(float(v) for v in ax.get_ylim()),
                "lines": [], "bars": [],
            }
            for line in ax.get_lines():
                try:
                    x = np.asarray(line.get_xdata())
                    y = np.asarray(line.get_ydata())
                    # Gap30 figures contain hundreds/thousands of daily bars.
                    # The actual heat check uses 247 trading days, so keeping the most recent 400
                    # preserves the useful notebook view while greatly reducing persistent storage.
                    if figure_has_bars and len(x) > 400 and len(y) > 400:
                        x = x[-400:]
                        y = y[-400:]
                    is_hline = False
                    try:
                        xx = np.asarray(x, dtype=float)
                        is_hline = (len(xx) == 2 and np.allclose(xx, [0.0, 1.0]) and len(y) == 2 and float(y[0]) == float(y[1]) and line.get_transform() != ax.transData)
                    except Exception:
                        pass
                    axd["lines"].append({
                        "x": x, "y": y, "label": line.get_label(),
                        "linewidth": float(line.get_linewidth()),
                        "linestyle": line.get_linestyle(), "alpha": line.get_alpha(),
                        "color": line.get_color(), "is_hline": is_hline,
                    })
                except Exception:
                    pass
            _patches = list(ax.patches)
            if figure_has_bars and len(_patches) > 400:
                _patches = _patches[-400:]
            for patch in _patches:
                try:
                    if patch.__class__.__name__ != 'Rectangle':
                        continue
                    axd["bars"].append({
                        "x": float(patch.get_x()), "width": float(patch.get_width()),
                        "height": float(patch.get_height()), "bottom": float(patch.get_y()),
                        "alpha": patch.get_alpha(), "facecolor": tuple(float(v) for v in patch.get_facecolor()),
                    })
                except Exception:
                    pass
            axes.append(axd)
        if axes and any(a["lines"] or a["bars"] for a in axes):
            return {"__dashboard_chartdata__": True, "axes": axes}
    except Exception:
        pass
    # Very unusual figure fallback only.
    try:
        b = io.BytesIO()
        fig.savefig(b, format="png", dpi=72, bbox_inches="tight")
        return {"__dashboard_png__": True, "data": b.getvalue()}
    except Exception:
        return None

def _figure_png_marker(fig, dpi=105):
    """Colab 화면과 최대한 동일하게 축/범례/라벨까지 PNG로 보존한다.

    AI 하드웨어와 일본·대만 시세점검처럼 그래프의 범례·카테고리 라벨이
    해석에 중요한 화면에만 선택적으로 사용한다.
    """
    try:
        b = io.BytesIO()
        fig.savefig(
            b,
            format="png",
            dpi=dpi,
            bbox_inches="tight",
            facecolor=fig.get_facecolor(),
        )
        return {"__dashboard_png__": True, "data": b.getvalue()}
    except Exception:
        return _figure_marker(fig)


def _storage_safe(obj, depth=0):
    """계산 namespace에서 화면 재현에 필요한 직렬화 가능한 값만 남긴다."""
    if depth > 16:
        return None
    if obj is None or isinstance(obj, (str, int, float, bool, bytes)):
        return obj
    if isinstance(obj, np.generic):
        return obj.item()
    if isinstance(obj, (pd.DataFrame, pd.Series, pd.Index, pd.Timestamp)):
        return obj
    if isinstance(obj, datetime):
        return obj
    # matplotlib figure -> PNG bytes (가볍고 재시작 후에도 안전)
    if hasattr(obj, "savefig") and obj.__class__.__name__ == "Figure":
        return _figure_marker(obj)
    if isinstance(obj, dict):
        out = {}
        for k, v in obj.items():
            if callable(v):
                continue
            sv = _storage_safe(v, depth + 1)
            if sv is not None:
                out[k] = sv
        return out
    if isinstance(obj, (list, tuple)):
        # tuple/list는 위치 자체가 결과 포맷일 수 있으므로 None도 보존한다.
        # (한국 Fear & Greed의 마지막 err=None이 사라지면 저장 후 tuple 길이가 달라지는 문제 방지)
        vals = [_storage_safe(v, depth + 1) for v in obj]
        return tuple(vals) if isinstance(obj, tuple) else vals
    # numpy arrays are useful in some results
    if isinstance(obj, np.ndarray):
        return obj
    return None

def _render_saved_fig(fig):
    if isinstance(fig, dict) and fig.get("__dashboard_chartdata__"):
        axes_specs = fig.get("axes", [])
        if not axes_specs:
            return
        rf = plt.figure(figsize=(12, 4.8))
        made = []
        for i, axd in enumerate(axes_specs):
            share = axd.get("sharex_with")
            if i == 0 or share is None or share >= len(made):
                rax = rf.add_subplot(111) if i == 0 else made[0].twinx()
            else:
                rax = made[share].twinx()
            made.append(rax)
            for line in axd.get("lines", []):
                try:
                    label = line.get("label", "")
                    if isinstance(label, str) and label.startswith("_"):
                        label = None
                    kw = {"label": label, "linewidth": line.get("linewidth", 1.8)}
                    if line.get("linestyle") is not None: kw["linestyle"] = line.get("linestyle")
                    if line.get("alpha") is not None: kw["alpha"] = line.get("alpha")
                    if line.get("color") is not None: kw["color"] = line.get("color")
                    if line.get("is_hline"):
                        yy = np.asarray(line.get("y"))
                        if len(yy): rax.axhline(float(yy[0]), **kw)
                    else:
                        rax.plot(line.get("x"), line.get("y"), **kw)
                except Exception:
                    pass
            bars = axd.get("bars", [])
            if bars:
                try:
                    xs = [b["x"] for b in bars]
                    hs = [b["height"] for b in bars]
                    ws = [b["width"] for b in bars]
                    bs = [b["bottom"] for b in bars]
                    colors = [b.get("facecolor") for b in bars]
                    # 막대마다 저장된 개별 색상을 그대로 복원한다.
                    # (예: Positive / Negative 막대그래프의 색 구분 유지)
                    rax.bar(xs, hs, width=ws, bottom=bs, color=colors)
                except Exception:
                    pass
            if axd.get("title"): rax.set_title(axd["title"])
            if axd.get("xlabel"): rax.set_xlabel(axd["xlabel"])
            if axd.get("ylabel"): rax.set_ylabel(axd["ylabel"])
            try:
                yl=axd.get("ylim")
                if yl and np.isfinite(yl).all(): rax.set_ylim(*yl)
            except Exception:
                pass
            rax.grid(alpha=0.2)
        try:
            handles=[]; labels=[]
            for a in made:
                h,l=a.get_legend_handles_labels(); handles += h; labels += l
            pairs=[(h,l) for h,l in zip(handles,labels) if l and not str(l).startswith('_')]
            if pairs:
                h,l=zip(*pairs); made[0].legend(h,l,loc="best")
        except Exception:
            pass
        rf.tight_layout()
        st.pyplot(rf, use_container_width=True)
        plt.close(rf)
    elif isinstance(fig, dict) and fig.get("__dashboard_png__"):
        st.image(fig["data"], use_container_width=True)
    else:
        try:
            st.pyplot(fig, use_container_width=True)
        except Exception:
            pass

def github_save_result(key, result, updated):
    if not GH_TOKEN:
        return False, "GITHUB_TOKEN이 Secrets에 없습니다."
    payload_obj = {
        "key": key,
        "updated": updated,
        "result": _storage_safe(result),
        "format_version": 1,
    }
    # 장기 운영용: pickle 자체를 gzip 압축해서 GitHub 저장 용량과 전송량을 줄임
    packed = pickle.dumps(payload_obj, protocol=pickle.HIGHEST_PROTOCOL)
    raw = gzip.compress(packed, compresslevel=6)
    path = f"dashboard_data/{key}.pkl"
    url = f"https://api.github.com/repos/{GH_OWNER}/{GH_DATA_REPO}/contents/{path}"

    # 기존 파일이면 sha가 필요함
    g = requests.get(url, headers=_gh_headers(), params={"ref": GH_BRANCH}, timeout=30)
    sha = g.json().get("sha") if g.status_code == 200 else None

    body = {
        "message": f"Update dashboard result: {key} ({updated})",
        "content": base64.b64encode(raw).decode("ascii"),
        "branch": GH_BRANCH,
    }
    if sha:
        body["sha"] = sha

    r = requests.put(url, headers=_gh_headers(), json=body, timeout=90)
    if r.status_code in (200, 201):
        # 방금 저장한 최신 결과가 즉시 보이도록 읽기 캐시/용량 캐시 초기화
        try:
            _github_fetch_raw_cached.clear()
            github_storage_stats.clear()
        except Exception:
            pass
        if key in ("kr_monthly", "us_monthly"):
            try:
                source_sha = r.json().get("content", {}).get("sha")
                snapshot = _home_monthly_snapshot(result, updated)
                if snapshot is None or not source_sha:
                    raise ValueError("월간 신호 또는 저장 버전 확인 불가")
                snapshot["source_sha"] = source_sha
                home_ok, home_msg = github_save_result(key + "_home", snapshot, updated)
                if not home_ok:
                    st.warning("홈 경량 요약 저장 실패: 원본 전략 결과는 저장되었습니다. 홈은 원본에서 요약을 복원합니다.")
            except Exception:
                st.warning("홈 경량 요약 저장 실패: 원본 전략 결과는 저장되었습니다. 홈은 원본에서 요약을 복원합니다.")
            finally:
                _home_file_versions.clear()
        return True, f"GitHub 저장 완료 · 경량 저장 {len(raw)/1024/1024:.2f} MB"
    try:
        detail = r.json().get("message", r.text)
    except Exception:
        detail = r.text
    return False, f"GitHub 저장 실패 HTTP {r.status_code}: {detail}"

@st.cache_data(ttl=600, show_spinner=False, max_entries=20)
def _github_fetch_raw_cached(key):
    """GitHub에는 압축된 원본 bytes만 공용 캐시한다.
    큰 DataFrame/그래프 객체 자체를 전 페이지·전 세션 공용 캐시에 쌓지 않는다.
    """
    path = f"dashboard_data/{key}.pkl"
    url = f"https://api.github.com/repos/{GH_OWNER}/{GH_DATA_REPO}/contents/{path}"
    headers = _gh_headers().copy()
    headers["Accept"] = "application/vnd.github.raw+json"
    r = requests.get(url, headers=headers, params={"ref": GH_BRANCH}, timeout=60)
    if r.status_code != 200:
        return None
    return bytes(r.content)


def github_load_result(key):
    """현재 필요한 메뉴의 마지막 결과만 역직렬화한다.
    네트워크 응답은 압축 bytes로 10분 캐시해 동시 접속 시 중복 호출을 줄인다.
    """
    try:
        raw = _github_fetch_raw_cached(key)
        if not raw:
            return None, None
        if raw[:2] == b"\x1f\x8b":
            raw = gzip.decompress(raw)
        obj = pickle.loads(raw)
        result = obj.get("result")
        updated = obj.get("updated")

        # 구버전 미국 유동성/F&G 저장본에는 계산 namespace 전체가 들어 있어 메모리를 많이 썼다.
        # 화면은 namespace를 사용하지 않으므로 로드 즉시 버린다.
        if key in ("liq", "fg") and isinstance(result, tuple) and len(result) == 5:
            result = (result[0], {}, result[2], result[3], result[4])

        return result, updated
    except Exception:
        return None, None

def persist_current_result(key):
    updated = st.session_state.get(key + "_updated")
    result = st.session_state.get(key + "_result")
    if result is None or not updated:
        return False, "저장할 결과 또는 업데이트 시간이 없습니다."
    ok, msg = github_save_result(key, result, updated)
    if ok:
        st.toast("마지막 결과를 GitHub에 저장했습니다.", icon="💾")
    else:
        st.error(msg)
    return ok, msg

def load_active_result_only(active_key):
    """v11.20 메모리 절약형 로딩.

    - 방문자가 접속할 때 10개 결과를 한꺼번에 열지 않는다.
    - 현재 메뉴 결과 1개만 session_state에 둔다.
    - 메뉴를 바꾸면 이전 메뉴의 큰 결과 객체를 즉시 비우고 gc를 실행한다.
    """
    result_keys = [
        "liq", "fg", "canary", "trend", "rotation", "ai", "us_etf_charts", "jp_tw_market",
        "us_sector", "kr_sector", "kr_etf_shares", "kr_flow", "kr_sector_osc", "kr_fg", "kr_sio", "kr_schedule", "kr_backlog", "tw_revenue",
        "kr_monthly", "us_monthly", "us_inverse",
    ]

    released = False
    for key in result_keys:
        if key != active_key and st.session_state.get(key + "_result") is not None:
            st.session_state[key + "_result"] = None
            released = True

    if released:
        gc.collect()

    if not active_key:
        return

    if st.session_state.get(active_key + "_result") is None:
        result, updated = github_load_result(active_key)
        if result is not None:
            st.session_state[active_key + "_result"] = result
            st.session_state[active_key + "_updated"] = updated

    st.session_state["_active_storage_key"] = active_key


st.markdown("""
<style>
:root{
  --td-bg:#07111f;
  --td-panel:#101a31;
  --td-panel-2:#0f1728;
  --td-card:#121c32;
  --td-border:#2a3958;
  --td-text:#f5f7fb;
  --td-muted:#b9c5d8;
  --td-sub:#8e9db4;
  --td-link:#7db8ff;
}
html, body, [class*="css"]{
  color:var(--td-text) !important;
}
body{
  background:var(--td-bg) !important;
}
.stApp, [data-testid="stAppViewContainer"], .main, [data-testid="stHeader"]{
  background:var(--td-bg) !important;
  color:var(--td-text) !important;
}
[data-testid="stSidebar"]{
  background:var(--td-panel-2) !important;
  color:var(--td-text) !important;
}
[data-testid="stSidebar"] *{
  color:var(--td-text) !important;
}
.block-container{padding-top:1.15rem;max-width:1500px}
.hero{background:var(--td-panel);border-radius:18px;padding:22px;margin-bottom:14px}
.hero h1{color:var(--td-text);margin:0}
.hero p{color:var(--td-muted);margin:6px 0 0}
.youtube-cta{
  display:inline-block;
  margin-top:14px;
  padding:10px 16px;
  border-radius:10px;
  background:#ff0033 !important;
  color:#ffffff !important;
  font-weight:800;
  text-decoration:none !important;
  border:1px solid #ff3157;
  box-shadow:0 4px 14px rgba(255,0,51,.22);
}
.youtube-cta:hover{
  background:#e6002e !important;
  color:#ffffff !important;
  text-decoration:none !important;
}
.card{background:var(--td-card);border:1px solid var(--td-border);border-radius:14px;padding:15px;min-height:108px}
.label{color:#aab8cd;font-size:.85rem}
.value{color:var(--td-text);font-size:1.55rem;font-weight:800;margin-top:5px}
.sub{color:var(--td-sub);font-size:.76rem;margin-top:5px}
[data-testid="stSidebar"] .stButton>button{justify-content:flex-start;text-align:left;border-radius:9px}

h1,h2,h3,h4,h5,h6,p,span,label,div,li,small,strong{
  color:var(--td-text);
}
section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span,
section[data-testid="stSidebar"] div,
section[data-testid="stSidebar"] label{
  color:var(--td-text) !important;
}

a{color:var(--td-link) !important;}
hr{border-color:var(--td-border) !important;}

.stButton>button,
button[kind="secondary"],
button[kind="primary"]{
  background:#182645 !important;
  color:var(--td-text) !important;
  border:1px solid var(--td-border) !important;
}
.stButton>button:hover{
  background:#21325b !important;
  color:var(--td-text) !important;
  border:1px solid #355184 !important;
}

.stTextInput input,
.stTextArea textarea,
div[data-baseweb="select"] > div,
div[data-baseweb="base-input"] > div{
  background:#0c1527 !important;
  color:var(--td-text) !important;
  border-color:var(--td-border) !important;
}
.stTextInput input::placeholder,
.stTextArea textarea::placeholder{color:var(--td-sub) !important;}

[data-testid="stMetricValue"],
[data-testid="stMetricLabel"],
[data-testid="stMetricDelta"]{
  color:var(--td-text) !important;
}

div[data-testid="stMarkdownContainer"] p,
div[data-testid="stMarkdownContainer"] li,
div[data-testid="stMarkdownContainer"] span{
  color:var(--td-text);
}

div.stAlert{
  background:#13233e !important;
  color:var(--td-text) !important;
  border:1px solid var(--td-border) !important;
}

div.stAlert *{color:var(--td-text) !important;}

pre, code{
  color:#e8edf7 !important;
}

[data-testid="stDataFrame"],
[data-testid="stTable"]{
  color:var(--td-text) !important;
}

[data-testid="stExpander"] details{
  background:#0d1628 !important;
  border:1px solid var(--td-border) !important;
  border-radius:10px !important;
}


/* 계산 상세 결과: 원본 줄바꿈은 st.code가 보존하고, 색상만 고정 */
div[data-testid="stCode"]{
  background:#091322 !important;
  border:1px solid #263a5e !important;
  border-radius:10px !important;
}
div[data-testid="stCode"] pre,
div[data-testid="stCode"] code,
div[data-testid="stCode"] span{
  background:#091322 !important;
  color:#e9f0fb !important;
  font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace !important;
  font-size:.90rem !important;
  line-height:1.52 !important;
}
div[data-testid="stCode"] pre{
  white-space:pre-wrap !important;
  overflow-wrap:anywhere !important;
  word-break:normal !important;
  overflow-x:auto !important;
  line-height:1.58 !important;
}



/* v11.33 월단위 최종신호: Colab처럼 줄바꿈을 강제 보존 */
.td-monthly-signal-pre{
  display:block;
  width:100%;
  box-sizing:border-box;
  margin:8px 0 24px 0;
  padding:16px 18px;
  border-radius:12px;
  background:#091322;
  border:1px solid #263a5e;
  color:#e9f0fb !important;
  font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;
  font-size:.90rem;
  line-height:1.58;
  white-space:pre-wrap !important;
  word-break:normal;
  overflow-wrap:anywhere;
  overflow-x:auto;
}
.td-monthly-signal-pre.confirmed{
  border-left:5px solid #4f9cff;
}
.td-monthly-signal-pre.preview{
  border-left:5px solid #f2b84b;
}
@media (max-width:768px){
  .td-monthly-signal-pre{
    padding:13px 12px;
    font-size:.77rem;
    line-height:1.52;
    white-space:pre-wrap !important;
  }
}

/* 월단위 리밸런싱: 확정/임시 신호 2개를 줄 단위로 또렷하게 표시 */
.td-monthly-panel{
  margin:14px 0 22px 0;
  padding:18px 18px 14px 18px;
  background:#0b1628;
  border:1px solid #2b3d5e;
  border-radius:14px;
}
.td-monthly-panel.confirmed{border-left:5px solid #4f9cff;}
.td-monthly-panel.preview{border-left:5px solid #f2b84b;}
.td-monthly-head{margin-bottom:12px;}
.td-monthly-badge{
  display:inline-block;
  font-size:.80rem;
  font-weight:800;
  letter-spacing:.02em;
  padding:4px 8px;
  border-radius:999px;
  margin-bottom:7px;
  background:#16263f;
  color:#f3f7ff;
}
.td-monthly-title{
  font-size:1.18rem;
  line-height:1.35;
  font-weight:800;
  color:#ffffff;
  margin-bottom:4px;
}
.td-monthly-sub{
  font-size:.88rem;
  line-height:1.45;
  color:#aebbd0;
}
.td-monthly-grid{
  display:grid;
  grid-template-columns:minmax(160px, 235px) minmax(0, 1fr);
  border-top:1px solid rgba(160,180,210,.16);
}
.td-monthly-row{display:contents;}
.td-monthly-label,
.td-monthly-value{
  padding:8px 10px;
  border-bottom:1px solid rgba(160,180,210,.12);
  line-height:1.45;
}
.td-monthly-label{
  color:#9fb0ca;
  font-weight:700;
}
.td-monthly-value{
  color:#f7f9fd;
  font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;
  white-space:normal;
  overflow-wrap:anywhere;
  font-weight:650;
}
@media (max-width:768px){
  .td-monthly-panel{padding:14px 12px 10px 12px;}
  .td-monthly-grid{grid-template-columns:1fr;}
  .td-monthly-row{display:block;border-bottom:1px solid rgba(160,180,210,.12);padding:7px 2px;}
  .td-monthly-label,.td-monthly-value{display:block;border:0;padding:2px 6px;}
  .td-monthly-label{font-size:.80rem;}
  .td-monthly-value{font-size:.91rem;}
}

[data-testid="stFileUploader"] section{
  background:#0d1628 !important;
  border:1px solid var(--td-border) !important;
  color:var(--td-text) !important;
}

/* ============================================================
   v11.45 모바일 반응형 강화
   - 데스크톱(769px 이상)은 기존 화면 그대로
   - iPhone Safari / Android Chrome 공통 대응
   - 본문 가림, 사이드바 과폭, 표/컬럼 넘침, 하단 브라우저 UI 여백 보정
   ============================================================ */
@media (max-width: 768px) {
  /* 모든 요소가 padding 때문에 화면 밖으로 튀어나가지 않도록 */
  *, *::before, *::after{
    box-sizing:border-box !important;
  }

  html, body, .stApp, [data-testid="stAppViewContainer"]{
    width:100% !important;
    max-width:100% !important;
    overflow-x:hidden !important;
  }

  /* iPhone 노치/홈 인디케이터 + Android 브라우저 하단 UI 여유 */
  .block-container{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
    padding-top:.55rem !important;
    padding-left:max(.50rem, env(safe-area-inset-left)) !important;
    padding-right:max(.50rem, env(safe-area-inset-right)) !important;
    padding-bottom:calc(3.25rem + env(safe-area-inset-bottom)) !important;
    overflow-x:hidden !important;
  }

  /* Streamlit 내부 부모도 폭을 넘지 않게 */
  [data-testid="stMain"],
  [data-testid="stMainBlockContainer"],
  [data-testid="stVerticalBlock"],
  [data-testid="stVerticalBlockBorderWrapper"],
  .element-container{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
  }

  /* 상단 헤더는 작게, safe-area는 유지 */
  [data-testid="stHeader"]{
    height:2.7rem !important;
    min-height:2.7rem !important;
    padding-left:env(safe-area-inset-left) !important;
    padding-right:env(safe-area-inset-right) !important;
  }

  /* Hero */
  .hero{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
    padding:14px 12px !important;
    border-radius:13px !important;
    margin-bottom:10px !important;
    overflow:hidden !important;
  }
  .hero h1{
    font-size:1.38rem !important;
    line-height:1.25 !important;
    word-break:keep-all !important;
    overflow-wrap:anywhere !important;
  }
  .hero p{
    font-size:.82rem !important;
    line-height:1.45 !important;
    overflow-wrap:anywhere !important;
  }
  .youtube-cta{
    display:block !important;
    width:100% !important;
    max-width:100% !important;
    box-sizing:border-box !important;
    text-align:center !important;
    padding:11px 10px !important;
    font-size:.90rem !important;
    margin-top:11px !important;
  }

  /* 모든 Streamlit columns를 모바일에서는 1열로 */
  [data-testid="stHorizontalBlock"]{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
    flex-direction:column !important;
    align-items:stretch !important;
    gap:.55rem !important;
  }
  [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
  [data-testid="stHorizontalBlock"] > div{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
    flex:1 1 100% !important;
  }

  /* 카드/메트릭 */
  .card{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
    min-height:0 !important;
    padding:12px 12px !important;
    border-radius:11px !important;
    overflow:hidden !important;
  }
  .label{font-size:.78rem !important; overflow-wrap:anywhere !important;}
  .value{font-size:1.24rem !important; overflow-wrap:anywhere !important;}
  .sub{font-size:.73rem !important; overflow-wrap:anywhere !important;}

  [data-testid="stMetric"]{
    width:100% !important;
    min-width:0 !important;
    padding:.4rem .1rem !important;
  }
  [data-testid="stMetricLabel"]{font-size:.78rem !important;}
  [data-testid="stMetricValue"]{font-size:1.30rem !important; overflow-wrap:anywhere !important;}

  /* 제목/본문 */
  h1{font-size:1.48rem !important; line-height:1.25 !important;}
  h2{font-size:1.24rem !important; line-height:1.30 !important;}
  h3{font-size:1.07rem !important; line-height:1.35 !important;}
  h4{font-size:.98rem !important; line-height:1.38 !important;}
  p, li, label{
    font-size:.88rem !important;
    line-height:1.48 !important;
  }
  h1,h2,h3,h4,p,li,label,span,small,strong{
    max-width:100% !important;
    overflow-wrap:anywhere !important;
  }

  /* 버튼: 손가락으로 누르기 쉽게 */
  .stButton > button,
  [data-testid="stLinkButton"] a,
  a[data-testid="stLinkButton"]{
    width:100% !important;
    max-width:100% !important;
    min-height:44px !important;
    padding:.55rem .65rem !important;
    font-size:.88rem !important;
    line-height:1.35 !important;
    white-space:normal !important;
    overflow-wrap:anywhere !important;
  }

  /* 그래프/이미지/iframe은 화면 폭 안쪽으로 */
  [data-testid="stImage"],
  [data-testid="stImage"] img,
  [data-testid="stImage"] svg,
  .stPlotlyChart,
  .stPlotlyChart > div,
  canvas,
  iframe{
    max-width:100% !important;
  }
  [data-testid="stImage"] img{
    width:100% !important;
    height:auto !important;
  }

  /* 표: 페이지 전체가 옆으로 밀리지 않고 표 안에서만 좌우 스크롤 */
  [data-testid="stDataFrame"],
  [data-testid="stTable"],
  .colab-table-wrap{
    display:block !important;
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
    overflow-x:auto !important;
    overflow-y:hidden !important;
    -webkit-overflow-scrolling:touch !important;
    overscroll-behavior-x:contain !important;
    touch-action:pan-x pan-y !important;
  }
  [data-testid="stDataFrame"] > div,
  [data-testid="stTable"] > div{
    max-width:100% !important;
    min-width:0 !important;
  }
  table.colab-static-table{
    width:max-content !important;
    min-width:100% !important;
    font-size:.74rem !important;
  }
  table.colab-static-table th,
  table.colab-static-table td{
    padding:4px 6px !important;
    white-space:nowrap !important;
  }

  /* 탭이 많아도 화면 밖으로 밀리지 않고 탭 줄만 스크롤 */
  [data-baseweb="tab-list"]{
    max-width:100% !important;
    overflow-x:auto !important;
    overflow-y:hidden !important;
    -webkit-overflow-scrolling:touch !important;
    scrollbar-width:thin !important;
  }
  [data-baseweb="tab"]{
    flex:0 0 auto !important;
    white-space:nowrap !important;
  }

  /* Colab/계산 상세 텍스트 */
  .colab-output{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
    font-size:.74rem !important;
    line-height:1.42 !important;
    overflow-x:auto !important;
    -webkit-overflow-scrolling:touch !important;
  }
  div[data-testid="stCode"]{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
  }
  div[data-testid="stCode"] pre,
  div[data-testid="stCode"] code,
  div[data-testid="stCode"] span{
    font-size:.74rem !important;
    line-height:1.42 !important;
  }
  div[data-testid="stCode"] pre{
    max-width:100% !important;
    overflow-x:auto !important;
    -webkit-overflow-scrolling:touch !important;
  }

  /* 월단위 확정/임시 패널도 모바일 1열 */
  .td-monthly-panel{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
    padding:13px 11px 10px 11px !important;
  }
  .td-monthly-grid{grid-template-columns:1fr !important;}
  .td-monthly-row{display:block !important;border-bottom:1px solid rgba(160,180,210,.12);padding:7px 2px;}
  .td-monthly-label,.td-monthly-value{display:block !important;border:0 !important;padding:2px 5px !important;}
  .td-monthly-label{font-size:.79rem !important;}
  .td-monthly-value{font-size:.88rem !important;overflow-wrap:anywhere !important;}
  .td-monthly-signal-pre{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
    padding:12px 10px !important;
    font-size:.74rem !important;
    line-height:1.50 !important;
    white-space:pre-wrap !important;
    overflow-x:auto !important;
  }

  /* Expander */
  [data-testid="stExpander"],
  [data-testid="stExpander"] details{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
  }
  [data-testid="stExpander"] details{border-radius:9px !important;}
  [data-testid="stExpander"] summary{
    min-height:42px !important;
    overflow-wrap:anywhere !important;
  }

  /* 입력창: 16px 이상으로 iPhone Safari 자동 확대 방지 */
  .stTextInput input,
  .stTextArea textarea,
  div[data-baseweb="select"] > div,
  div[data-baseweb="base-input"] > div{
    width:100% !important;
    max-width:100% !important;
    min-height:42px !important;
    font-size:16px !important;
  }

  /* 파일 업로더 */
  [data-testid="stFileUploader"],
  [data-testid="stFileUploader"] section{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
  }
  [data-testid="stFileUploader"] section{
    padding:.70rem !important;
  }
  [data-testid="stFileUploader"] button{
    max-width:100% !important;
    min-height:44px !important;
    white-space:normal !important;
  }

  /* 사이드바: iPhone/Android에서 본문을 과도하게 덮지 않게 제한 */
  [data-testid="stSidebar"]{
    width:min(86vw, 326px) !important;
    min-width:min(86vw, 326px) !important;
    max-width:min(86vw, 326px) !important;
    height:100dvh !important;
    max-height:100dvh !important;
    padding-left:env(safe-area-inset-left) !important;
    padding-bottom:calc(.75rem + env(safe-area-inset-bottom)) !important;
    overflow-y:auto !important;
    overflow-x:hidden !important;
  }
  [data-testid="stSidebar"] > div:first-child{
    width:100% !important;
    max-width:100% !important;
    min-width:0 !important;
  }
  [data-testid="stSidebar"] .stButton > button{
    min-height:44px !important;
    padding:.52rem .58rem !important;
    font-size:.85rem !important;
  }
  [data-testid="stSidebar"] [data-testid="stLinkButton"] a{
    min-height:44px !important;
  }

  /* 긴 캡션/주소/종목명 줄바꿈 */
  [data-testid="stCaptionContainer"],
  [data-testid="stMarkdownContainer"]{
    max-width:100% !important;
    min-width:0 !important;
    overflow-wrap:anywhere !important;
    word-break:keep-all !important;
  }
}

/* 작은 폰(아이폰 SE·소형 안드로이드) 추가 압축 */
@media (max-width: 430px) {
  .block-container{
    padding-left:max(.42rem, env(safe-area-inset-left)) !important;
    padding-right:max(.42rem, env(safe-area-inset-right)) !important;
  }
  .hero{padding:12px 10px !important;}
  .hero h1{font-size:1.28rem !important;}
  h1{font-size:1.38rem !important;}
  h2{font-size:1.18rem !important;}
  h3{font-size:1.03rem !important;}
  p,li,label{font-size:.85rem !important;}
  [data-testid="stSidebar"]{
    width:min(88vw, 310px) !important;
    min-width:min(88vw, 310px) !important;
    max-width:min(88vw, 310px) !important;
  }
  table.colab-static-table{font-size:.71rem !important;}
}

</style>
""", unsafe_allow_html=True)

def card(a,b,c=""):
    st.markdown(f'<div class="card"><div class="label">{a}</div><div class="value">{b}</div><div class="sub">{c}</div></div>',unsafe_allow_html=True)

def run_source(source):
    buf=io.StringIO(); shown=[]; figs=[]
    def _display(obj):
        try:
            shown.append(obj.data if hasattr(obj,"data") else obj)
        except Exception:
            shown.append(str(obj))
    old_show=plt.show
    def _show(*args, **kwargs):
        try:
            figs.append(plt.gcf())
        except Exception:
            pass
    plt.show=_show
    ns={"display":_display}
    try:
        with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(buf):
            exec(source,ns,ns)
        ok=True
    except Exception:
        ok=False
        buf.write("\n"+traceback.format_exc())
    finally:
        plt.show=old_show
    # 화면 재현에는 namespace가 필요하지 않다. 대형 DataFrame 중복 보관 방지.
    return ok,{},buf.getvalue(),shown,figs

def render_run(result, max_chars=22000):
    ok,ns,txt,shown,figs=result
    for fig in figs:
        _render_saved_fig(fig)
    for obj in shown[-8:]:
        if isinstance(obj,pd.DataFrame):
            st.dataframe(obj.tail(80),use_container_width=True)
        elif isinstance(obj,pd.Series):
            st.dataframe(obj.tail(80).to_frame(),use_container_width=True)

    if txt.strip():
        with st.expander("계산 상세 결과", expanded=(len(figs)==0)):
            # 원본 콘솔 출력의 줄바꿈/공백을 그대로 보존
            st.code(txt[-max_chars:], language="text")
    return ok,ns,txt,shown,figs

LIQ_SRC='# ============================================================\n# 미국 매크로 · 유동성 현재상황 판정\n# Google Colab용\n#\n# [기존 유지]\n# Liquidity Score : 4점\n#   1) 10Y 실질금리\n#   2) 2Y 금리\n#   3) 10Y-2Y Curve\n#   4) Fed/TGA/RRP Liquidity Proxy\n#\n# [신규 추가]\n# Private Credit Score : 2점\n#   1) 미국 상업은행 대출\n#   2) M2 광의통화\n#\n# [별도 경고등]\n#   - 은행 지급준비금\n#   - RRP 고갈 여부\n#\n# [별도 확인]\n#   - 30Y\n#   - 30Y-10Y\n#\n# [신규 별도 경고등]\n# Yen Carry Trade Unwind Risk\n#   - USD/JPY (엔화 강세)\n#   - 미국 2Y 급락\n#   - 미·일 단기금리차 축소(보조)\n#   - VIX 급등\n#   - Nikkei 급락\n#   - Sahm Rule 상승\n#   - 2024-08-05 엔캐리 청산 국면과 유사도 비교\n# ============================================================\n\n\nimport pandas as pd\nimport numpy as np\nfrom pandas_datareader import data as web\n\nSTART_DATE = "2023-01-01"\n\n# ============================================================\n# 1. FRED 데이터\n# ============================================================\n\nseries = {\n    # 금리\n    "Real10Y": "DFII10",\n    "Treasury2Y": "DGS2",\n    "Treasury10Y": "DGS10",\n    "Treasury30Y": "DGS30",\n\n    # Fed / Treasury Liquidity\n    "FedAssets": "WALCL",\n    "TGA": "WTREGEN",\n    "RRP": "RRPONTSYD",\n\n    # 신규 : 민간 신용 / 광의통화\n    "BankLoans": "TOTLL",      # Loans & Leases, All Commercial Banks\n    "Reserves": "WRESBAL",     # Reserve Balances with Federal Reserve Banks\n    "M2": "M2SL",              # M2 Money Stock\n\n    # 엔캐리 트레이드 모니터\n    # DEXJPUS = 1달러당 엔화. 하락하면 엔화 강세\n    "USDJPY": "DEXJPUS",\n    "VIX": "VIXCLS",\n    "Nikkei225": "NIKKEI225",\n    "Sahm": "SAHMREALTIME",\n\n    # 일본 단기금리. 월간 데이터라 실시간 판정보다는 보조지표로 사용\n    "JapanCall": "IRSTCI01JPM156N",\n}\n\ndownloaded = {}\n\nfor name, code in series.items():\n    try:\n        s = web.DataReader(code, "fred", START_DATE)[code]\n        downloaded[name] = s\n        print(f"{name:15s} 다운로드 완료")\n    except Exception as e:\n        print(f"{name} 다운로드 실패:", e)\n\n# 중요:\n# 각 시리즈의 날짜 빈도가 다르므로 concat으로 union index 생성\ndf = pd.concat(downloaded, axis=1).sort_index()\n\n# 핵심 시리즈가 다운로드되지 않았으면 뒤에서 애매한 KeyError가 나지 않도록\n# 여기서 명확하게 중단합니다.\nrequired_base = [\n    "Real10Y", "Treasury2Y", "Treasury10Y", "Treasury30Y",\n    "FedAssets", "TGA", "RRP", "BankLoans", "Reserves", "M2"\n]\n\nrequired_carry = [\n    "USDJPY", "VIX", "Nikkei225", "Sahm"\n]\n\nmissing_base = [x for x in required_base if x not in df.columns]\nmissing_carry = [x for x in required_carry if x not in df.columns]\n\nif missing_base:\n    raise ValueError(\n        f"필수 매크로 시리즈 다운로드 실패: {missing_base}"\n    )\n\nif missing_carry:\n    raise ValueError(\n        f"엔캐리 모니터 필수 시리즈 다운로드 실패: {missing_carry}"\n    )\n\n# ============================================================\n# 2. 단위 변환\n# ============================================================\n\n# WALCL / TGA / WRESBAL = Million USD\ndf["FedAssets_T"] = df["FedAssets"] / 1_000_000\ndf["TGA_T"] = df["TGA"] / 1_000_000\ndf["Reserves_T"] = df["Reserves"] / 1_000_000\n\n# RRP / TOTLL / M2 = Billion USD\ndf["RRP_T"] = df["RRP"] / 1_000\ndf["BankLoans_T"] = df["BankLoans"] / 1_000\ndf["M2_T"] = df["M2"] / 1_000\n\n# ============================================================\n# 3. Yield Curve\n# ============================================================\n\ndf["Spread10_2"] = df["Treasury10Y"] - df["Treasury2Y"]\ndf["Spread30_10"] = df["Treasury30Y"] - df["Treasury10Y"]\n\n# ============================================================\n# 4. 기존 Fed/Treasury Liquidity Proxy\n#\n# 기존 Net Liquidity 공식 유지\n# 다만 RRP가 거의 0이 된 환경에서는\n# "전체 유동성"이 아니라 Fed/Treasury Liquidity Proxy로 해석\n# ============================================================\n\ndf["NetLiquidity"] = (\n    df["FedAssets_T"]\n    - df["TGA_T"]\n    - df["RRP_T"]\n)\n\n# ============================================================\n# 5. 주간 데이터\n# ============================================================\n\nweekly_cols = [\n    "Real10Y",\n    "Treasury2Y",\n    "Treasury10Y",\n    "Treasury30Y",\n    "Spread10_2",\n    "Spread30_10",\n    "FedAssets_T",\n    "TGA_T",\n    "RRP_T",\n    "NetLiquidity",\n    "BankLoans_T",\n    "Reserves_T"\n]\n\nweekly = (\n    df[weekly_cols]\n    .resample("W-FRI")\n    .last()\n    .ffill()\n)\n\nif len(weekly) < 53:\n    raise ValueError("YoY 및 최근 4주 변화를 계산하기 위한 데이터가 부족합니다.")\n\nnow = weekly.iloc[-1]\nprev4 = weekly.iloc[-5]\nprev52 = weekly.iloc[-53]\n\n# ============================================================\n# 6. 최근 4주 금리 변화\n# ============================================================\n\nreal_change = now["Real10Y"] - prev4["Real10Y"]\ny2_change = now["Treasury2Y"] - prev4["Treasury2Y"]\ny10_change = now["Treasury10Y"] - prev4["Treasury10Y"]\ny30_change = now["Treasury30Y"] - prev4["Treasury30Y"]\n\nspread10_2_change = (\n    now["Spread10_2"] - prev4["Spread10_2"]\n)\n\nspread30_10_change = (\n    now["Spread30_10"] - prev4["Spread30_10"]\n)\n\nliq_change = (\n    now["NetLiquidity"] - prev4["NetLiquidity"]\n)\n\n# ============================================================\n# 7. 은행 대출 / 지급준비금 변화\n# ============================================================\n\nbankloan_4w_pct = (\n    now["BankLoans_T"] / prev4["BankLoans_T"] - 1\n) * 100\n\nbankloan_yoy = (\n    now["BankLoans_T"] / prev52["BankLoans_T"] - 1\n) * 100\n\nreserve_4w_change = (\n    now["Reserves_T"] - prev4["Reserves_T"]\n)\n\nreserve_4w_pct = (\n    now["Reserves_T"] / prev4["Reserves_T"] - 1\n) * 100\n\n# ============================================================\n# 8. M2\n#\n# M2는 월간 데이터이므로\n# 최근 4주 변화가 아니라\n#\n# 1) 3개월 연율화\n# 2) YoY\n#\n# 로 판단\n# ============================================================\n\nm2_monthly = (\n    df["M2_T"]\n    .dropna()\n    .resample("ME")\n    .last()\n    .dropna()\n)\n\nif len(m2_monthly) < 13:\n    raise ValueError("M2 YoY 계산을 위한 데이터가 부족합니다.")\n\nm2_now = m2_monthly.iloc[-1]\nm2_prev3 = m2_monthly.iloc[-4]\nm2_prev12 = m2_monthly.iloc[-13]\n\nm2_3m_ann = (\n    (m2_now / m2_prev3) ** 4 - 1\n) * 100\n\nm2_yoy = (\n    m2_now / m2_prev12 - 1\n) * 100\n\nm2_date = m2_monthly.index[-1]\n\n# ============================================================\n# 9. 기존 Liquidity Score (4점)\n# ============================================================\n\nscore = 0\nsignals = []\n\n# ① 10Y 실질금리\nif real_change < 0:\n    score += 1\n    signals.append(\n        "10Y 실질금리 하락 → 위험자산 할인율 부담 완화 (+)"\n    )\nelse:\n    signals.append(\n        "10Y 실질금리 상승 → 위험자산 할인율 부담 (-)"\n    )\n\n# ② 2Y\nif y2_change < 0:\n    score += 1\n    signals.append(\n        "2Y 금리 하락 → Fed 완화 기대 강화 (+)"\n    )\nelse:\n    signals.append(\n        "2Y 금리 상승 → Fed 긴축/고금리 기대 (-)"\n    )\n\n# ③ 좋은 Steepening\nif spread10_2_change > 0 and y2_change < 0:\n    score += 1\n    signals.append(\n        "2Y 하락형 10Y-2Y Steepening → 금융여건 완화 (+)"\n    )\n\nelif spread10_2_change > 0 and y10_change > 0:\n    signals.append(\n        "10Y 상승형 10Y-2Y Steepening "\n        "→ 재정·Term Premium 부담 (-)"\n    )\n\nelse:\n    signals.append(\n        "10Y-2Y → 뚜렷한 완화형 Steepening 없음"\n    )\n\n# ④ 기존 Net Liquidity\nif liq_change > 0:\n    score += 1\n    signals.append(\n        "Fed/Treasury Liquidity Proxy 증가 (+)"\n    )\nelse:\n    signals.append(\n        "Fed/Treasury Liquidity Proxy 감소 (-)"\n    )\n\n# ============================================================\n# 10. 기존 4점 판정\n# ============================================================\n\nif score == 4:\n    regime = "★★★★★ 매우 우호적"\nelif score == 3:\n    regime = "★★★★☆ 우호적"\nelif score == 2:\n    regime = "★★★☆☆ 혼조"\nelif score == 1:\n    regime = "★★☆☆☆ 비우호적"\nelse:\n    regime = "★☆☆☆☆ 긴축적"\n\n# ============================================================\n# 11. 신규 Private Credit Score (2점)\n#\n# 기존 4점 점수에는 섞지 않음.\n# "Fed 유동성"과 "민간 신용"을 분리해서 보기 위함.\n# ============================================================\n\ncredit_score = 0\ncredit_signals = []\n\n# 은행 대출\nif bankloan_4w_pct > 0 and bankloan_yoy > 0:\n    credit_score += 1\n    credit_signals.append(\n        "은행대출 증가 → 민간 신용창출 확대 (+)"\n    )\n\nelif bankloan_4w_pct <= 0 and bankloan_yoy > 0:\n    credit_signals.append(\n        "은행대출 YoY는 증가하지만 최근 4주는 둔화 → 신용확장 모멘텀 점검"\n    )\n\nelse:\n    credit_signals.append(\n        "은행대출 감소/부진 → 민간 신용창출 약화 (-)"\n    )\n\n# M2\nif m2_3m_ann > 0 and m2_yoy > 0:\n    credit_score += 1\n    credit_signals.append(\n        "M2 증가 → 광의통화 확장 (+)"\n    )\n\nelif m2_yoy > 0:\n    credit_signals.append(\n        "M2 YoY는 증가하지만 최근 3개월 모멘텀 둔화"\n    )\n\nelse:\n    credit_signals.append(\n        "M2 YoY 감소 → 광의통화 위축 (-)"\n    )\n\nif credit_score == 2:\n    credit_regime = "★★★★★ 민간 신용 강한 확장"\nelif credit_score == 1:\n    credit_regime = "★★★☆☆ 민간 신용 혼조"\nelse:\n    credit_regime = "★☆☆☆☆ 민간 신용 위축"\n\n# ============================================================\n# 12. 지급준비금 경고등\n#\n# 준비금은 단순히 \'증가=무조건 호재\'가 아니므로\n# 점수에는 넣지 않고 Stress Indicator로 사용\n# ============================================================\n\nif reserve_4w_pct <= -5:\n    reserve_signal = (\n        "⚠️ 경고 — 은행 지급준비금이 최근 4주 급감 "\n        "→ 단기 자금시장 스트레스 점검 필요"\n    )\n\nelif reserve_4w_pct < 0:\n    reserve_signal = (\n        "주의 — 지급준비금 감소 중 "\n        "→ 아직 즉각적 위험 신호는 아니지만 추세 점검"\n    )\n\nelse:\n    reserve_signal = (\n        "양호 — 지급준비금 안정/증가 "\n        "→ 은행시스템 유동성 부담 제한적"\n    )\n\n# ============================================================\n# 13. RRP 상태\n#\n# RRP가 거의 고갈되면 과거처럼\n# RRP 감소가 QT를 흡수하는 효과가 사라짐\n# ============================================================\n\nif now["RRP_T"] < 0.05:\n    rrp_signal = (\n        "⚠️ RRP Buffer 거의 소진 "\n        "→ 향후 유동성 판단에서 은행대출·M2·준비금 중요도 상승"\n    )\nelif now["RRP_T"] < 0.20:\n    rrp_signal = (\n        "RRP Buffer 낮음 "\n        "→ 과거 대비 QT 완충 능력 크게 감소"\n    )\nelse:\n    rrp_signal = (\n        "RRP Buffer 존재 "\n        "→ 일부 유동성 완충 여력 존재"\n    )\n\n# ============================================================\n# 14. Fed + Private Credit 종합판정\n# ============================================================\n\nif score >= 3 and credit_score == 2:\n    total_liquidity_view = (\n        "★★★★★ 매우 우호적 — "\n        "금융여건과 민간 신용이 동시에 확장"\n    )\n\nelif score <= 1 and credit_score == 0:\n    total_liquidity_view = (\n        "★☆☆☆☆ 매우 비우호적 — "\n        "Fed/Treasury 환경과 민간 신용이 동시에 약화"\n    )\n\nelif score <= 1 and credit_score == 2:\n    total_liquidity_view = (\n        "★★★☆☆ 체제 전환형 혼조 — "\n        "Fed/Treasury 지표는 약하지만 은행 신용이 이를 보완"\n    )\n\nelif score >= 3 and credit_score == 0:\n    total_liquidity_view = (\n        "★★★☆☆ 정책완화 선행 — "\n        "시장금리/Fed 환경은 좋아지지만 민간 신용 확산은 아직 미확인"\n    )\n\nelif score == 2 and credit_score == 2:\n    total_liquidity_view = (\n        "★★★★☆ 우호적 — "\n        "기존 유동성은 혼조지만 민간 신용 확장이 강함"\n    )\n\nelse:\n    total_liquidity_view = (\n        "★★★☆☆ 혼조 — "\n        "Fed/Treasury와 민간 신용 신호가 완전히 일치하지 않음"\n    )\n\n# ============================================================\n# 15. 기존 종합 매크로 해석\n# ============================================================\n\nif real_change < 0 and y2_change < 0 and liq_change > 0:\n    macro_comment = (\n        "금리환경과 Fed/Treasury 유동성 Proxy가 동시에 개선되고 있습니다. "\n        "기존 유동성 기준으로 Risk-On 환경에 가깝습니다."\n    )\n\nelif real_change < 0 and y2_change < 0 and liq_change <= 0:\n    macro_comment = (\n        "Fed 완화 기대와 실질금리 하락은 나타나지만 "\n        "Fed/Treasury Liquidity Proxy는 아직 증가하지 않습니다."\n    )\n\nelif real_change > 0 and liq_change < 0:\n    macro_comment = (\n        "실질금리가 오르고 Fed/Treasury Liquidity Proxy도 감소해 "\n        "기존 프레임상 위험자산에 비우호적입니다."\n    )\n\nelif liq_change > 0 and real_change > 0:\n    macro_comment = (\n        "유동성 Proxy는 증가하지만 실질금리 상승이 이를 일부 상쇄합니다."\n    )\n\nelse:\n    macro_comment = (\n        "금리와 Fed/Treasury 유동성 신호가 엇갈립니다."\n    )\n\n# ============================================================\n# 16. 30Y / 30Y-10Y 판정\n# ============================================================\n\nif y30_change < 0 and spread30_10_change < 0:\n    long_rate_signal = (\n        "★★★★★ 매우 긍정적 — 30Y 하락 + 30Y-10Y 축소 "\n        "→ 초장기 인플레·재정·Term Premium 부담 완화"\n    )\n\nelif y30_change < 0 and y10_change < 0:\n    long_rate_signal = (\n        "★★★★☆ 긍정적 — 10Y·30Y 동반 하락 "\n        "→ 장기 금융여건 완화"\n    )\n\nelif y10_change < 0 and y30_change >= 0:\n    long_rate_signal = (\n        "★★☆☆☆ 주의 — 10Y는 하락하지만 30Y는 버팀/상승 "\n        "→ Fed 완화 기대와 달리 초장기 재정 부담 지속"\n    )\n\nelif y30_change > 0 and spread30_10_change > 0:\n    long_rate_signal = (\n        "★☆☆☆☆ 부정적 — 30Y 상승 + 30Y-10Y 확대 "\n        "→ 장기 인플레·재정·Term Premium 부담 증가"\n    )\n\nelse:\n    long_rate_signal = (\n        "★★★☆☆ 중립 — 초장기금리 방향 추가 확인 필요"\n    )\n\n# ============================================================\n# 17. 금리 구조 종합\n# ============================================================\n\nif (\n    real_change < 0\n    and y2_change < 0\n    and y30_change < 0\n    and spread30_10_change < 0\n):\n    rate_structure_comment = (\n        "단기금리·실질금리·초장기금리가 함께 완화됩니다. "\n        "Fed 완화 기대와 장기 위험 프리미엄 완화가 동시에 나타납니다."\n    )\n\nelif y2_change < 0 and y10_change < 0 and y30_change >= 0:\n    rate_structure_comment = (\n        "2Y와 10Y는 하락하지만 30Y가 따라오지 않습니다. "\n        "통화정책 완화 기대는 있으나 초장기 재정/국채공급 부담이 남아 있습니다."\n    )\n\nelif y2_change < 0 and y30_change > 0 and spread30_10_change > 0:\n    rate_structure_comment = (\n        "Fed 완화 기대와 초장기 재정 부담이 동시에 나타나는 "\n        "분화된 금리시장입니다."\n    )\n\nelif y2_change > 0 and real_change > 0 and y30_change > 0:\n    rate_structure_comment = (\n        "단기·실질·초장기금리가 모두 상승합니다. "\n        "금융여건의 긴축 압력이 강합니다."\n    )\n\nelse:\n    rate_structure_comment = (\n        "금리곡선 내부 신호가 혼재되어 있습니다."\n    )\n\n# ============================================================\n# 18. 자산별 해석\n# ============================================================\n\n# Gold\nif real_change < 0 and y30_change < 0:\n    gold_view = (\n        "매우 우호적 — 실질금리 하락 + 초장기금리 하락"\n    )\n\nelif real_change < 0:\n    gold_view = (\n        "우호적 — 실질금리 하락"\n    )\n\nelse:\n    gold_view = (\n        "부담 — 실질금리 상승"\n    )\n\n# Bitcoin\nif (\n    (liq_change > 0 or credit_score == 2)\n    and real_change < 0\n    and y2_change < 0\n):\n    btc_view = (\n        "매우 우호적 — 금리환경 개선 + 유동성/민간신용 확장"\n    )\n\nelif real_change < 0 and y2_change < 0:\n    btc_view = (\n        "우호적 — 금리환경 개선, 유동성 확산 추가 확인"\n    )\n\nelif liq_change < 0 and credit_score == 0:\n    btc_view = (\n        "주의 — Fed/Treasury 유동성과 민간신용 모두 약화"\n    )\n\nelse:\n    btc_view = (\n        "중립 — 뚜렷한 방향 확인 필요"\n    )\n\n# 중소형주\nif (\n    y2_change < 0\n    and credit_score == 2\n    and y30_change < 0\n):\n    smallcap_view = (\n        "매우 우호적 — 단기금리 하락 + 민간신용 확장 + 장기금리 안정"\n    )\n\nelif y2_change < 0 and credit_score == 2:\n    smallcap_view = (\n        "우호적 — 단기금리 하락 + 은행신용/M2 확장"\n    )\n\nelif y2_change < 0 and real_change < 0:\n    smallcap_view = (\n        "개선 가능 — 금융여건 완화 기대가 먼저 나타남"\n    )\n\nelse:\n    smallcap_view = (\n        "아직 확인 필요"\n    )\n\n# ============================================================\n# 19. 엔캐리 트레이드 청산 위험\n#\n# 기준 사건 : 2024-08-05 전후 글로벌 엔캐리 청산\n#\n# 핵심 논리\n# 1) 엔화 급등          : USDJPY 급락\n# 2) 미국 단기금리 하락 : 미국 2Y 하락 → 미일 금리차 축소 압력\n# 3) VIX 급등          : 위험회피 / 레버리지 청산 확인\n# 4) Nikkei 급락       : 일본 위험자산 스트레스 확인\n# 5) Sahm Rule 상승    : 미국 경기둔화 우려 확인\n# 6) 일본 단기금리     : 월간 보조지표\n#\n# 주의:\n# VIX 급등이나 Nikkei 급락만으로는 엔캐리 청산이라고 판정하지 않습니다.\n# 반드시 \'엔화 강세\'가 먼저 확인되어야 합니다.\n# ============================================================\n\n\ndef _clean_series(name):\n    return df[name].dropna().sort_index()\n\n\ndef _latest_before(name, date=None):\n    s = _clean_series(name)\n\n    if date is not None:\n        s = s[s.index <= pd.Timestamp(date)]\n\n    if len(s) == 0:\n        return np.nan\n\n    return float(s.iloc[-1])\n\n\ndef _value_days_before(name, date=None, days=28):\n    s = _clean_series(name)\n\n    if len(s) == 0:\n        return np.nan\n\n    if date is None:\n        end_date = s.index[-1]\n    else:\n        end_date = pd.Timestamp(date)\n\n    target_date = end_date - pd.Timedelta(days=days)\n    old = s[s.index <= target_date]\n\n    if len(old) == 0:\n        return np.nan\n\n    return float(old.iloc[-1])\n\n\ndef _safe_pct_change(now_value, old_value):\n    if pd.isna(now_value) or pd.isna(old_value) or old_value == 0:\n        return np.nan\n    return (now_value / old_value - 1) * 100\n\n\ndef _safe_diff(now_value, old_value):\n    if pd.isna(now_value) or pd.isna(old_value):\n        return np.nan\n    return now_value - old_value\n\n\ndef carry_snapshot(date=None):\n    # USD/JPY\n    usd_now = _latest_before("USDJPY", date)\n    usd_5d = _value_days_before("USDJPY", date, 7)\n    usd_4w = _value_days_before("USDJPY", date, 28)\n\n    # 미국 2Y\n    us2_now = _latest_before("Treasury2Y", date)\n    us2_4w = _value_days_before("Treasury2Y", date, 28)\n\n    # VIX\n    vix_now = _latest_before("VIX", date)\n    vix_5d = _value_days_before("VIX", date, 7)\n\n    # Nikkei\n    nikkei_now = _latest_before("Nikkei225", date)\n    nikkei_5d = _value_days_before("Nikkei225", date, 7)\n\n    # Sahm Rule\n    sahm_now = _latest_before("Sahm", date)\n\n    # 일본 단기금리: 월간 데이터라 있으면 보조적으로만 사용\n    if "JapanCall" in df.columns:\n        japan_now = _latest_before("JapanCall", date)\n        japan_4w = _value_days_before("JapanCall", date, 28)\n    else:\n        japan_now = np.nan\n        japan_4w = np.nan\n\n    jpy_5d_pct = _safe_pct_change(usd_now, usd_5d)\n    jpy_4w_pct = _safe_pct_change(usd_now, usd_4w)\n    us2_4w_change = _safe_diff(us2_now, us2_4w)\n    vix_5d_pct = _safe_pct_change(vix_now, vix_5d)\n    nikkei_5d_pct = _safe_pct_change(nikkei_now, nikkei_5d)\n\n    # 단순 미일 단기금리 차이(미국 2Y - 일본 단기금리)\n    # 일본 단기금리는 월간이라 보조지표입니다.\n    if (\n        not pd.isna(us2_now)\n        and not pd.isna(japan_now)\n    ):\n        carry_gap_now = us2_now - japan_now\n    else:\n        carry_gap_now = np.nan\n\n    if (\n        not pd.isna(us2_4w)\n        and not pd.isna(japan_4w)\n    ):\n        carry_gap_4w = us2_4w - japan_4w\n    else:\n        carry_gap_4w = np.nan\n\n    carry_gap_change = _safe_diff(\n        carry_gap_now,\n        carry_gap_4w\n    )\n\n    return {\n        "USDJPY": usd_now,\n        "JPY_5D": jpy_5d_pct,\n        "JPY_4W": jpy_4w_pct,\n        "US2Y": us2_now,\n        "US2Y_4W": us2_4w_change,\n        "VIX": vix_now,\n        "VIX_5D": vix_5d_pct,\n        "Nikkei": nikkei_now,\n        "Nikkei_5D": nikkei_5d_pct,\n        "Sahm": sahm_now,\n        "JapanRate": japan_now,\n        "CarryGap": carry_gap_now,\n        "CarryGapChange": carry_gap_change,\n    }\n\n\ncarry_now = carry_snapshot()\ncarry_2024 = carry_snapshot("2024-08-05")\n\n\n# ------------------------------------------------------------\n# 19-1. 현재 엔캐리 청산 Trigger\n# ------------------------------------------------------------\n\n# ① 엔화 급등\n# USDJPY가 내려가면 엔화 강세입니다.\nyen_trigger = (\n    (\n        not pd.isna(carry_now["JPY_5D"])\n        and carry_now["JPY_5D"] <= -2.5\n    )\n    or\n    (\n        not pd.isna(carry_now["JPY_4W"])\n        and carry_now["JPY_4W"] <= -5.0\n    )\n)\n\n# ② 미국 2Y 급락\n# Fed 완화 기대 / 미국 성장 우려로 미일 금리차가 빠르게 좁아지는 경우\nrate_trigger = (\n    not pd.isna(carry_now["US2Y_4W"])\n    and carry_now["US2Y_4W"] <= -0.30\n)\n\n# ③ 미일 단기금리차 축소\n# 일본 데이터가 월간이므로 반드시 보조 신호로만 사용\ngap_trigger = (\n    not pd.isna(carry_now["CarryGapChange"])\n    and carry_now["CarryGapChange"] <= -0.25\n)\n\n# ④ VIX 급등\nvol_trigger = (\n    (\n        not pd.isna(carry_now["VIX"])\n        and carry_now["VIX"] >= 25\n    )\n    or\n    (\n        not pd.isna(carry_now["VIX_5D"])\n        and carry_now["VIX_5D"] >= 50\n    )\n)\n\n# ⑤ Nikkei 급락\nnikkei_trigger = (\n    not pd.isna(carry_now["Nikkei_5D"])\n    and carry_now["Nikkei_5D"] <= -7\n)\n\n# ⑥ 미국 경기둔화 경고\ngrowth_trigger = (\n    not pd.isna(carry_now["Sahm"])\n    and carry_now["Sahm"] >= 0.40\n)\n\ncarry_score = int(sum([\n    yen_trigger,\n    rate_trigger,\n    gap_trigger,\n    vol_trigger,\n    nikkei_trigger,\n    growth_trigger,\n]))\n\n\n# ------------------------------------------------------------\n# 19-2. 엔캐리 위험 판정\n# ------------------------------------------------------------\n\n# 핵심 원칙:\n# 엔화가 강해지지 않으면 VIX/Nikkei가 흔들려도\n# \'엔캐리 청산\'이라고 부르지 않습니다.\nif not yen_trigger:\n    carry_regime = (\n        "🟢 낮음 — 엔화 급등 신호 없음"\n    )\n\nelif (\n    yen_trigger\n    and (rate_trigger or gap_trigger)\n    and vol_trigger\n    and nikkei_trigger\n):\n    carry_regime = (\n        "🔴 매우 높음 — 엔화 급등 + 금리차 축소 + "\n        "VIX/일본증시 스트레스 동시 발생"\n    )\n\nelif (\n    yen_trigger\n    and (rate_trigger or gap_trigger)\n    and (vol_trigger or nikkei_trigger)\n):\n    carry_regime = (\n        "🔴 높음 — 엔화 강세 + 금리차 축소 + "\n        "위험자산 스트레스 확인"\n    )\n\nelif (\n    yen_trigger\n    and (rate_trigger or gap_trigger)\n):\n    carry_regime = (\n        "🟠 높아지는 중 — 엔화 강세와 "\n        "Carry 금리차 축소가 동시 발생"\n    )\n\nelse:\n    carry_regime = (\n        "🟡 관찰 — 엔화 강세는 있으나 "\n        "금리차 축소/시장 스트레스 확인 필요"\n    )\n\n\n# ------------------------------------------------------------\n# 19-3. 2024-08-05 엔캐리 청산 국면과 현재 유사도\n# ------------------------------------------------------------\n\n# 2024-08-05 당시와 현재를 절대 레벨 그대로 비교하면\n# 시대별 금리/환율 레벨 차이 때문에 왜곡될 수 있으므로,\n# \'스트레스 방향의 변화폭\'을 비교합니다.\n\n\ndef _positive_stress(value, reverse=False, baseline=0.0):\n    if pd.isna(value):\n        return 0.0\n\n    if reverse:\n        return max(0.0, -(value - baseline))\n\n    return max(0.0, value - baseline)\n\n\ndef _stress_ratio(current, reference):\n    # 기준 사건에서 해당 신호가 거의 없었다면 유사도 계산에서 0 처리\n    if pd.isna(reference) or reference <= 0:\n        return 0.0\n\n    if pd.isna(current):\n        return 0.0\n\n    # 2024 사건보다 더 심해도 유사도는 최대 100%로 제한\n    return min(max(current / reference, 0.0), 1.0)\n\n\ncurrent_stress = {\n    # USDJPY 하락폭: 마이너스가 위험 방향이므로 부호 반전\n    "JPY": _positive_stress(\n        carry_now["JPY_4W"],\n        reverse=True\n    ),\n\n    # 미국 2Y 하락폭\n    "US2Y": _positive_stress(\n        carry_now["US2Y_4W"],\n        reverse=True\n    ),\n\n    # VIX는 평시 15를 기준으로 초과분 사용\n    "VIX": _positive_stress(\n        carry_now["VIX"],\n        baseline=15.0\n    ),\n\n    # Nikkei 5일 하락폭\n    "Nikkei": _positive_stress(\n        carry_now["Nikkei_5D"],\n        reverse=True\n    ),\n\n    # Sahm Rule\n    "Sahm": _positive_stress(\n        carry_now["Sahm"]\n    ),\n}\n\n\nevent_stress = {\n    "JPY": _positive_stress(\n        carry_2024["JPY_4W"],\n        reverse=True\n    ),\n    "US2Y": _positive_stress(\n        carry_2024["US2Y_4W"],\n        reverse=True\n    ),\n    "VIX": _positive_stress(\n        carry_2024["VIX"],\n        baseline=15.0\n    ),\n    "Nikkei": _positive_stress(\n        carry_2024["Nikkei_5D"],\n        reverse=True\n    ),\n    "Sahm": _positive_stress(\n        carry_2024["Sahm"]\n    ),\n}\n\n\n# 엔화 + 미국 단기금리를 가장 중요하게 둠\ncarry_weights = {\n    "JPY": 0.30,\n    "US2Y": 0.25,\n    "VIX": 0.20,\n    "Nikkei": 0.15,\n    "Sahm": 0.10,\n}\n\ncarry_similarity = 0.0\n\nfor key, weight in carry_weights.items():\n    carry_similarity += (\n        _stress_ratio(\n            current_stress[key],\n            event_stress[key]\n        )\n        * weight\n    )\n\ncarry_similarity *= 100\n\n\n# ------------------------------------------------------------\n# 19-4. 유사도 레이블\n# ------------------------------------------------------------\n\nif carry_similarity >= 75:\n    carry_similarity_view = (\n        "🔴 2024년 8월 청산국면과 매우 유사"\n    )\nelif carry_similarity >= 50:\n    carry_similarity_view = (\n        "🟠 2024년 8월 청산국면과 유사성 상승"\n    )\nelif carry_similarity >= 25:\n    carry_similarity_view = (\n        "🟡 일부 유사 신호 존재"\n    )\nelse:\n    carry_similarity_view = (\n        "🟢 2024년 8월과 유사성 낮음"\n    )\n\n\n# ------------------------------------------------------------\n# 19-5. 현재 상황 설명\n# ------------------------------------------------------------\n\ncarry_signals = []\n\ncarry_signals.append(\n    f"엔화 5일 {carry_now[\'JPY_5D\']:+.2f}%, "\n    f"4주 {carry_now[\'JPY_4W\']:+.2f}% "\n    "(USDJPY 기준, 마이너스=엔화 강세)"\n)\n\nif yen_trigger:\n    carry_signals.append(\n        "엔화가 빠르게 강해져 Carry 포지션 청산 압력이 커지는 방향"\n    )\nelse:\n    carry_signals.append(\n        "엔화 급등 조건은 아직 충족하지 않음"\n    )\n\nif rate_trigger:\n    carry_signals.append(\n        "미국 2Y가 빠르게 하락 → 미일 금리차 축소 압력 확대"\n    )\nelse:\n    carry_signals.append(\n        "미국 2Y 급락 조건 없음 → 2024년 8월과 핵심 차이"\n    )\n\nif vol_trigger:\n    carry_signals.append(\n        "VIX 스트레스 확인 → 레버리지 축소/위험회피 동반"\n    )\nelse:\n    carry_signals.append(\n        "VIX 급등 신호 없음"\n    )\n\nif nikkei_trigger:\n    carry_signals.append(\n        "Nikkei 급락 확인 → 일본 위험자산 청산 압력 동반"\n    )\nelse:\n    carry_signals.append(\n        "Nikkei 급락 조건 없음"\n    )\n\nif growth_trigger:\n    carry_signals.append(\n        "Sahm Rule 상승 → 미국 경기둔화 우려가 Carry 청산을 자극할 수 있음"\n    )\nelse:\n    carry_signals.append(\n        "Sahm Rule 기준 경기침체 스트레스 낮음"\n    )\n\n\n# ============================================================\n# 20. 출력\n# ============================================================\n\nprint()\nprint("=" * 90)\nprint("현재 미국 매크로 / 유동성 상황")\nprint("=" * 90)\n\nprint(f"기준일                    : {weekly.index[-1].date()}")\n\nprint()\nprint("[금리]")\nprint(f"10Y 실질금리              : {now[\'Real10Y\']:.2f}%")\nprint(f"2Y 국채금리               : {now[\'Treasury2Y\']:.2f}%")\nprint(f"10Y 국채금리              : {now[\'Treasury10Y\']:.2f}%")\nprint(f"30Y 국채금리              : {now[\'Treasury30Y\']:.2f}%")\nprint(f"10Y-2Y                    : {now[\'Spread10_2\']:.2f}%p")\nprint(f"30Y-10Y                   : {now[\'Spread30_10\']:.2f}%p")\n\nprint()\nprint("[Fed / Treasury]")\nprint(f"Fed Assets                : ${now[\'FedAssets_T\']:.2f}T")\nprint(f"TGA                       : ${now[\'TGA_T\']:.2f}T")\nprint(f"RRP                       : ${now[\'RRP_T\']:.3f}T")\nprint(f"Liquidity Proxy           : ${now[\'NetLiquidity\']:.2f}T")\n\nprint()\nprint("[은행 / 민간 신용]")\nprint(f"은행대출                  : ${now[\'BankLoans_T\']:.2f}T")\nprint(f"은행 지급준비금           : ${now[\'Reserves_T\']:.2f}T")\nprint(f"M2 ({m2_date.date()})     : ${m2_now:.2f}T")\n\n# ============================================================\n\nprint()\nprint("=" * 90)\nprint("최근 4주 변화")\nprint("=" * 90)\n\nprint(f"10Y 실질금리              : {real_change:+.2f}%p")\nprint(f"2Y                        : {y2_change:+.2f}%p")\nprint(f"10Y                       : {y10_change:+.2f}%p")\nprint(f"30Y                       : {y30_change:+.2f}%p")\nprint(f"10Y-2Y                    : {spread10_2_change:+.2f}%p")\nprint(f"30Y-10Y                   : {spread30_10_change:+.2f}%p")\nprint(f"Liquidity Proxy           : {liq_change:+.3f}T")\n\nprint()\nprint(f"은행대출 4주              : {bankloan_4w_pct:+.2f}%")\nprint(f"은행대출 YoY              : {bankloan_yoy:+.2f}%")\nprint(f"지급준비금 4주            : {reserve_4w_change:+.3f}T")\nprint(f"지급준비금 4주 %          : {reserve_4w_pct:+.2f}%")\n\nprint()\nprint(f"M2 3개월 연율화           : {m2_3m_ann:+.2f}%")\nprint(f"M2 YoY                    : {m2_yoy:+.2f}%")\n\n# ============================================================\n\nprint()\nprint("=" * 90)\nprint("기존 Liquidity Score")\nprint("=" * 90)\n\nfor signal in signals:\n    print("•", signal)\n\nprint()\nprint(f"Liquidity Score           : {score} / 4")\nprint(f"판정                      : {regime}")\nprint()\nprint(macro_comment)\n\n# ============================================================\n\nprint()\nprint("=" * 90)\nprint("신규 Private Credit / 광의통화")\nprint("=" * 90)\n\nfor signal in credit_signals:\n    print("•", signal)\n\nprint()\nprint(f"Private Credit Score      : {credit_score} / 2")\nprint(f"판정                      : {credit_regime}")\n\nprint()\nprint("•", reserve_signal)\nprint("•", rrp_signal)\n\n# ============================================================\n\nprint()\nprint("=" * 90)\nprint("Fed + 은행신용 종합 유동성 판정")\nprint("=" * 90)\n\nprint(total_liquidity_view)\n\n# ============================================================\n\nprint()\nprint("=" * 90)\nprint("초장기금리 / 재정·Term Premium")\nprint("=" * 90)\n\nprint(long_rate_signal)\nprint()\nprint(rate_structure_comment)\n\n# ============================================================\n\nprint()\nprint("=" * 90)\nprint("자산별 현재 해석")\nprint("=" * 90)\n\nprint(f"Gold                      : {gold_view}")\nprint(f"Bitcoin                   : {btc_view}")\nprint(f"중소형주                  : {smallcap_view}")\n\n# ============================================================\n\nprint()\nprint("=" * 90)\nprint("엔캐리 트레이드 청산 위험")\nprint("=" * 90)\n\nprint(f"USDJPY                    : {carry_now[\'USDJPY\']:.2f}")\nprint(f"엔화 5일 변화             : {carry_now[\'JPY_5D\']:+.2f}%")\nprint(f"엔화 4주 변화             : {carry_now[\'JPY_4W\']:+.2f}%")\n\nprint()\nprint(f"미국 2Y                   : {carry_now[\'US2Y\']:.2f}%")\nprint(f"미국 2Y 4주 변화          : {carry_now[\'US2Y_4W\']:+.2f}%p")\n\nif not pd.isna(carry_now["JapanRate"]):\n    print(f"일본 단기금리(보조)       : {carry_now[\'JapanRate\']:.2f}%")\n\nif not pd.isna(carry_now["CarryGap"]):\n    print(f"미·일 단기금리차(보조)    : {carry_now[\'CarryGap\']:+.2f}%p")\n\nif not pd.isna(carry_now["CarryGapChange"]):\n    print(f"금리차 4주 변화(보조)     : {carry_now[\'CarryGapChange\']:+.2f}%p")\n\nprint()\nprint(f"VIX                       : {carry_now[\'VIX\']:.2f}")\nprint(f"VIX 5일 변화              : {carry_now[\'VIX_5D\']:+.1f}%")\nprint(f"Nikkei 5일 변화           : {carry_now[\'Nikkei_5D\']:+.2f}%")\nprint(f"Sahm Rule                 : {carry_now[\'Sahm\']:.2f}")\n\nprint()\nfor signal in carry_signals:\n    print("•", signal)\n\nprint()\nprint(f"엔캐리 위험점수           : {carry_score} / 6")\nprint(f"현재 판정                 : {carry_regime}")\nprint(\n    f"2024-08-05 유사도         : "\n    f"{carry_similarity:.0f}%"\n)\nprint(f"유사도 해석               : {carry_similarity_view}")\n\nprint()\nprint("[2024-08-05 기준 사건]")\nprint(f"엔화 4주 변화             : {carry_2024[\'JPY_4W\']:+.2f}%")\nprint(f"미국 2Y 4주 변화          : {carry_2024[\'US2Y_4W\']:+.2f}%p")\nprint(f"VIX                       : {carry_2024[\'VIX\']:.2f}")\nprint(f"Nikkei 5일 변화           : {carry_2024[\'Nikkei_5D\']:+.2f}%")\nprint(f"Sahm Rule                 : {carry_2024[\'Sahm\']:.2f}")\n\n# ============================================================\n\nprint()\nprint("=" * 90)\nprint("최종 한눈에 보기")\nprint("=" * 90)\n\nprint(f"기존 유동성               : {regime}")\nprint(f"민간 신용                 : {credit_regime}")\nprint(f"종합 유동성               : {total_liquidity_view}")\nprint(f"지급준비금                : {reserve_signal}")\nprint(f"RRP                       : {rrp_signal}")\nprint(f"초장기금리                : {long_rate_signal}")\nprint(f"엔캐리 청산               : {carry_regime}")\nprint(f"2024 엔캐리 유사도        : {carry_similarity:.0f}% — {carry_similarity_view}")\n\nprint()\nprint(f"Gold                      : {gold_view}")\nprint(f"Bitcoin                   : {btc_view}")\nprint(f"중소형주                  : {smallcap_view}")'
FG_SRC='# ============================================================\n# Full Code\n# US Market Fear & Greed Index + EMA20 + Oscillator + Index\n# + QQQ/SPY SuperMA & Gap\n# + Elder Impulse\n# + DeMark TD Setup\n#\n# Fear & Greed 구성:\n# 1. 125일 모멘텀\n# 2. RSI 10일\n# 3. 10년-5년 금리 스프레드\n# 4. VIX\n# 5. Risk Appetite (HYG / IEF)\n#\n# 그래프 표시 기간:\n# DISPLAY_MONTHS 값을 변경\n# 6 = 최근 6개월\n# 12 = 최근 1년\n# 18 = 최근 1년 6개월\n# ============================================================\n\nimport yfinance as yf\nimport pandas as pd\nimport matplotlib.pyplot as plt\nfrom sklearn.preprocessing import MinMaxScaler\nimport numpy as np\n\n\n# ============================================================\n# 0) 기본 설정\n# ============================================================\n\nplt.rcParams[\'axes.unicode_minus\'] = False\n\nDISPLAY_MONTHS = 6\n\n# 색상\nCOL_FG_INDEX = \'#1565C0\'\nCOL_FG_EMA20 = \'#F57C00\'\nCOL_OSC = \'#6A5ACD\'\nCOL_PRICE = \'#555555\'\nGRID_ALPHA = 0.30\n\n\n# ============================================================\n# 1) 데이터 다운로드\n# ============================================================\n\ntickers = [\n    \'^GSPC\',\n    \'^IXIC\',\n    \'^VIX\',\n    \'^TNX\',\n    \'^FVX\',\n    \'HYG\',\n    \'IEF\',\n    \'QQQ\',\n    \'SPY\'\n]\n\nraw = yf.download(\n    tickers,\n    start=\'2024-01-01\',\n    auto_adjust=False,\n    progress=False\n)\n\n# yfinance 결과가 MultiIndex일 때 Close만 추출\nif isinstance(raw.columns, pd.MultiIndex):\n    data = raw[\'Close\'].copy()\nelse:\n    data = raw.copy()\n\ndata = data.rename(\n    columns={\n        \'^GSPC\': \'S&P500\',\n        \'^IXIC\': \'NASDAQ\',\n        \'^VIX\': \'VIX\',\n        \'^TNX\': \'10Y\',\n        \'^FVX\': \'5Y\'\n    }\n)\n\nrequired_cols = [\n    \'S&P500\',\n    \'NASDAQ\',\n    \'VIX\',\n    \'10Y\',\n    \'5Y\',\n    \'HYG\',\n    \'IEF\',\n    \'QQQ\',\n    \'SPY\'\n]\n\nmissing_cols = [\n    col for col in required_cols\n    if col not in data.columns\n]\n\nif missing_cols:\n    raise KeyError(\n        f\'다운로드되지 않은 컬럼이 있습니다: {missing_cols}\'\n    )\n\ndata = data[required_cols].copy()\n\nfor col in required_cols:\n    data[col] = pd.to_numeric(\n        data[col],\n        errors=\'coerce\'\n    )\n\ndata = data.replace(\n    [np.inf, -np.inf],\n    np.nan\n)\n\ndata = data.dropna().copy()\n\n# Risk Appetite\ndata[\'Risk_Appetite\'] = (\n    data[\'HYG\']\n    / data[\'IEF\'].replace(0, np.nan)\n)\n\n\n# ============================================================\n# 2) RSI 함수\n# ============================================================\n\ndef calculate_rsi(\n    series,\n    window=10\n):\n    delta = series.diff()\n\n    gain = (\n        delta.where(delta > 0, 0)\n        .rolling(window=window)\n        .mean()\n    )\n\n    loss = (\n        -delta.where(delta < 0, 0)\n        .rolling(window=window)\n        .mean()\n    )\n\n    rs = (\n        gain\n        / loss.replace(0, np.nan)\n    )\n\n    rsi = (\n        100\n        - (100 / (1 + rs))\n    )\n\n    rsi.loc[\n        (loss == 0)\n        & (gain > 0)\n    ] = 100\n\n    return rsi\n\n\n# ============================================================\n# 3) MACD 함수\n# ============================================================\n\ndef calculate_macd_components(\n    series\n):\n    ema12 = (\n        series\n        .ewm(\n            span=12,\n            adjust=False\n        )\n        .mean()\n    )\n\n    ema26 = (\n        series\n        .ewm(\n            span=26,\n            adjust=False\n        )\n        .mean()\n    )\n\n    macd = ema12 - ema26\n\n    signal = (\n        macd\n        .ewm(\n            span=9,\n            adjust=False\n        )\n        .mean()\n    )\n\n    oscillator = macd - signal\n\n    return macd, signal, oscillator\n\n\ndef calculate_macd(\n    df,\n    column\n):\n    _, _, oscillator = (\n        calculate_macd_components(\n            df[column]\n        )\n    )\n\n    return oscillator\n\n\n# ============================================================\n# 4) Fear & Greed 계산\n# ============================================================\n\ndef calculate_fear_greed(\n    df,\n    index_col,\n    label\n):\n    df = df.copy()\n\n    # 125일 모멘텀\n    df[f\'{label}_125MA\'] = (\n        df[index_col]\n        .rolling(window=125)\n        .mean()\n    )\n\n    df[f\'{label}_Momentum\'] = (\n        (\n            df[index_col]\n            - df[f\'{label}_125MA\']\n        )\n        / df[f\'{label}_125MA\']\n        * 100\n    )\n\n    # RSI\n    df[f\'{label}_RSI\'] = (\n        calculate_rsi(\n            df[index_col],\n            window=10\n        )\n    )\n\n    # 금리 스프레드\n    df[f\'{label}_BondSpread\'] = (\n        df[\'10Y\']\n        - df[\'5Y\']\n    )\n\n    # VIX\n    df[f\'{label}_VIX\'] = (\n        df[\'VIX\']\n    )\n\n    # Risk Appetite\n    df[f\'{label}_RiskAppetite\'] = (\n        df[\'Risk_Appetite\']\n    )\n\n    feature_cols = [\n        f\'{label}_Momentum\',\n        f\'{label}_RSI\',\n        f\'{label}_BondSpread\',\n        f\'{label}_VIX\',\n        f\'{label}_RiskAppetite\'\n    ]\n\n    valid_index = (\n        df\n        .dropna(\n            subset=feature_cols\n        )\n        .index\n    )\n\n    # 결과 컬럼 초기화\n    df[f\'{label}_FGI\'] = np.nan\n    df[f\'{label}_FG_Score\'] = np.nan\n    df[f\'{label}_FG_EMA20\'] = np.nan\n    df[f\'{label}_FG_EMA20_Score\'] = np.nan\n    df[f\'{label}_MACD\'] = np.nan\n    df[f\'{label}_Signal\'] = np.nan\n    df[f\'{label}_Oscillator\'] = np.nan\n\n    if len(valid_index) == 0:\n        return df\n\n    # 유효 구간만 Min-Max 정규화\n    scaler = MinMaxScaler()\n\n    scaled = scaler.fit_transform(\n        df.loc[\n            valid_index,\n            feature_cols\n        ]\n    )\n\n    scaled_cols = [\n        f\'{label}_Momentum_Scaled\',\n        f\'{label}_RSI_Scaled\',\n        f\'{label}_BondSpread_Scaled\',\n        f\'{label}_VIX_Scaled\',\n        f\'{label}_RiskAppetite_Scaled\'\n    ]\n\n    scaled_df = pd.DataFrame(\n        scaled,\n        index=valid_index,\n        columns=scaled_cols\n    )\n\n    for col in scaled_cols:\n        df.loc[\n            valid_index,\n            col\n        ] = scaled_df[col]\n\n    # Fear & Greed Index: 0~1\n    df.loc[\n        valid_index,\n        f\'{label}_FGI\'\n    ] = (\n        df.loc[\n            valid_index,\n            f\'{label}_Momentum_Scaled\'\n        ] * 0.20\n        +\n        df.loc[\n            valid_index,\n            f\'{label}_RiskAppetite_Scaled\'\n        ] * 0.20\n        +\n        (\n            1\n            - df.loc[\n                valid_index,\n                f\'{label}_VIX_Scaled\'\n            ]\n        ) * 0.20\n        +\n        df.loc[\n            valid_index,\n            f\'{label}_BondSpread_Scaled\'\n        ] * 0.20\n        +\n        df.loc[\n            valid_index,\n            f\'{label}_RSI_Scaled\'\n        ] * 0.20\n    )\n\n    # 화면 표시용 0~100\n    df[f\'{label}_FG_Score\'] = (\n        df[f\'{label}_FGI\']\n        * 100\n    )\n\n    # Fear & Greed EMA20\n    df[f\'{label}_FG_EMA20\'] = (\n        df[f\'{label}_FGI\']\n        .ewm(\n            span=20,\n            adjust=False\n        )\n        .mean()\n    )\n\n    df[f\'{label}_FG_EMA20_Score\'] = (\n        df[f\'{label}_FG_EMA20\']\n        * 100\n    )\n\n    # Fear & Greed MACD\n    macd, signal, oscillator = (\n        calculate_macd_components(\n            df[f\'{label}_FGI\']\n        )\n    )\n\n    df[f\'{label}_MACD\'] = macd\n    df[f\'{label}_Signal\'] = signal\n    df[f\'{label}_Oscillator\'] = oscillator\n\n    return df\n\n\n# S&P500 및 NASDAQ Fear & Greed\ndata = calculate_fear_greed(\n    data,\n    index_col=\'S&P500\',\n    label=\'SPX\'\n)\n\ndata = calculate_fear_greed(\n    data,\n    index_col=\'NASDAQ\',\n    label=\'NDX\'\n)\n\n\n# ============================================================\n# 5) QQQ / SPY SuperMA + 괴리율\n# ============================================================\n\ndef add_super_ma_gap(\n    df,\n    price_col,\n    label,\n    windows=(20, 60, 120, 200)\n):\n    df = df.copy()\n\n    for window in windows:\n        df[f\'{label}_MA{window}\'] = (\n            df[price_col]\n            .rolling(window)\n            .mean()\n        )\n\n    ma_cols = [\n        f\'{label}_MA{window}\'\n        for window in windows\n    ]\n\n    df[f\'{label}_SuperMA\'] = (\n        df[ma_cols]\n        .mean(axis=1)\n    )\n\n    df[f\'{label}_GapPct\'] = (\n        (\n            df[price_col]\n            - df[f\'{label}_SuperMA\']\n        )\n        / df[f\'{label}_SuperMA\']\n        * 100\n    )\n\n    return df\n\n\ndata = add_super_ma_gap(\n    data,\n    price_col=\'QQQ\',\n    label=\'QQQ\'\n)\n\ndata = add_super_ma_gap(\n    data,\n    price_col=\'SPY\',\n    label=\'SPY\'\n)\n\n\n# ============================================================\n# 6) Elder Impulse\n# ============================================================\n\ndef add_impulse_components(\n    df,\n    price_col,\n    label\n):\n    df = df.copy()\n\n    df[f\'{label}_EMA13\'] = (\n        df[price_col]\n        .ewm(\n            span=13,\n            adjust=False\n        )\n        .mean()\n    )\n\n    df[f\'{label}_MACD_Hist\'] = (\n        calculate_macd(\n            df,\n            price_col\n        )\n    )\n\n    return df\n\n\ndef get_impulse_colors(\n    df,\n    ema_col,\n    macd_col\n):\n    colors = []\n\n    ema = df[ema_col]\n    macd = df[macd_col]\n\n    for i in range(len(df)):\n        if i == 0:\n            colors.append(\'gray\')\n            continue\n\n        ema_up = (\n            ema.iloc[i]\n            > ema.iloc[i - 1]\n        )\n\n        ema_down = (\n            ema.iloc[i]\n            < ema.iloc[i - 1]\n        )\n\n        macd_up = (\n            macd.iloc[i]\n            > macd.iloc[i - 1]\n        )\n\n        macd_down = (\n            macd.iloc[i]\n            < macd.iloc[i - 1]\n        )\n\n        if ema_up and macd_up:\n            colors.append(\'green\')\n\n        elif ema_down and macd_down:\n            colors.append(\'red\')\n\n        else:\n            colors.append(\'blue\')\n\n    return colors\n\n\ndata = add_impulse_components(\n    data,\n    price_col=\'QQQ\',\n    label=\'QQQ\'\n)\n\ndata = add_impulse_components(\n    data,\n    price_col=\'SPY\',\n    label=\'SPY\'\n)\n\n\n# ============================================================\n# 7) DeMark TD Setup\n# ============================================================\n\ndef add_td_setup_counts(\n    df,\n    price_col,\n    label\n):\n    df = df.copy()\n\n    n = len(df)\n\n    sell = np.zeros(n)\n    buy = np.zeros(n)\n\n    prices = df[price_col].values\n\n    for i in range(n):\n\n        # Sell Setup\n        if (\n            i >= 4\n            and np.isfinite(prices[i])\n            and np.isfinite(prices[i - 4])\n            and prices[i] > prices[i - 4]\n        ):\n            sell[i] = sell[i - 1] + 1\n        else:\n            sell[i] = 0\n\n        # Buy Setup\n        if (\n            i >= 2\n            and np.isfinite(prices[i])\n            and np.isfinite(prices[i - 2])\n            and prices[i] < prices[i - 2]\n        ):\n            buy[i] = buy[i - 1] + 1\n        else:\n            buy[i] = 0\n\n    df[f\'{label}_TD_SellSetup\'] = sell\n    df[f\'{label}_TD_BuySetup\'] = buy\n\n    return df\n\n\ndata = add_td_setup_counts(\n    data,\n    price_col=\'SPY\',\n    label=\'SPY\'\n)\n\ndata = add_td_setup_counts(\n    data,\n    price_col=\'QQQ\',\n    label=\'QQQ\'\n)\n\n\n# ============================================================\n# 8) 표시 기간 필터\n# ============================================================\n\ncutoff_date = (\n    data.index.max()\n    - pd.DateOffset(\n        months=DISPLAY_MONTHS\n    )\n)\n\nrecent = data[\n    data.index >= cutoff_date\n].copy()\n\n\n# ============================================================\n# 9) Fear & Greed 통합 그래프 함수\n# ============================================================\n\ndef plot_fear_greed_combined(\n    df,\n    label,\n    price_col,\n    market_name\n):\n    required = [\n        f\'{label}_FG_Score\',\n        f\'{label}_FG_EMA20_Score\',\n        f\'{label}_Oscillator\',\n        price_col\n    ]\n\n    chart_df = (\n        df\n        .dropna(\n            subset=required\n        )\n        .copy()\n    )\n\n    if chart_df.empty:\n        print(\n            f\'{market_name}: \'\n            f\'그래프로 표시할 데이터가 없습니다.\'\n        )\n        return\n\n    fig, ax_fg = plt.subplots(\n        figsize=(16, 8)\n    )\n\n    fig.subplots_adjust(\n        right=0.82\n    )\n\n    # ----------------------------------\n    # 왼쪽 축: F&G Index + EMA20\n    # ----------------------------------\n\n    line_fg, = ax_fg.plot(\n        chart_df.index,\n        chart_df[\n            f\'{label}_FG_Score\'\n        ],\n        color=COL_FG_INDEX,\n        linewidth=2.5,\n        label=\'Fear & Greed Index\'\n    )\n\n    line_ema, = ax_fg.plot(\n        chart_df.index,\n        chart_df[\n            f\'{label}_FG_EMA20_Score\'\n        ],\n        color=COL_FG_EMA20,\n        linewidth=2.1,\n        label=\'F&G EMA20\'\n    )\n\n    ax_fg.set_ylim(\n        0,\n        100\n    )\n\n    ax_fg.set_ylabel(\n        \'Fear & Greed Index\',\n        color=COL_FG_INDEX\n    )\n\n    ax_fg.tick_params(\n        axis=\'y\',\n        labelcolor=COL_FG_INDEX\n    )\n\n    for level in [20, 50, 80]:\n        ax_fg.axhline(\n            level,\n            color=\'gray\',\n            linestyle=\'--\',\n            linewidth=0.8,\n            alpha=0.5,\n            label=\'_nolegend_\'\n        )\n\n    ax_fg.grid(\n        True,\n        alpha=GRID_ALPHA\n    )\n\n    ax_fg.set_xlabel(\'Date\')\n\n\n    # ----------------------------------\n    # 오른쪽 축 1: 시장 지수\n    # ----------------------------------\n\n    ax_price = ax_fg.twinx()\n\n    line_price, = ax_price.plot(\n        chart_df.index,\n        chart_df[price_col],\n        color=COL_PRICE,\n        linewidth=1.5,\n        alpha=0.50,\n        label=market_name\n    )\n\n    ax_price.set_ylabel(\n        market_name,\n        color=COL_PRICE\n    )\n\n    ax_price.tick_params(\n        axis=\'y\',\n        labelcolor=COL_PRICE\n    )\n\n\n    # ----------------------------------\n    # 오른쪽 축 2: Oscillator\n    # ----------------------------------\n\n    ax_osc = ax_fg.twinx()\n\n    ax_osc.spines[\n        \'right\'\n    ].set_position(\n        (\'axes\', 1.11)\n    )\n\n    line_osc, = ax_osc.plot(\n        chart_df.index,\n        chart_df[\n            f\'{label}_Oscillator\'\n        ],\n        color=COL_OSC,\n        linewidth=2.0,\n        label=\'Fear & Greed Oscillator\'\n    )\n\n    ax_osc.axhline(\n        0,\n        color=COL_OSC,\n        linewidth=0.9,\n        alpha=0.7,\n        label=\'_nolegend_\'\n    )\n\n    ax_osc.set_ylabel(\n        \'Oscillator\',\n        color=COL_OSC\n    )\n\n    ax_osc.tick_params(\n        axis=\'y\',\n        labelcolor=COL_OSC\n    )\n\n\n    # ----------------------------------\n    # 최신값\n    # ----------------------------------\n\n    latest = chart_df.iloc[-1]\n\n    latest_fg = (\n        latest[\n            f\'{label}_FG_Score\'\n        ]\n    )\n\n    latest_ema = (\n        latest[\n            f\'{label}_FG_EMA20_Score\'\n        ]\n    )\n\n    latest_osc = (\n        latest[\n            f\'{label}_Oscillator\'\n        ]\n    )\n\n\n    # ----------------------------------\n    # 범례\n    # ----------------------------------\n\n    lines = [\n        line_fg,\n        line_ema,\n        line_osc,\n        line_price\n    ]\n\n    labels = [\n        line.get_label()\n        for line in lines\n    ]\n\n    ax_fg.legend(\n        lines,\n        labels,\n        loc=\'upper left\',\n        ncol=2,\n        frameon=True\n    )\n\n\n    # ----------------------------------\n    # 제목\n    # ----------------------------------\n\n    ax_fg.set_title(\n        f\'{market_name} – \'\n        f\'Fear & Greed Index + EMA20 + Oscillator\\n\'\n        f\'Fear & Greed {latest_fg:.1f} | \'\n        f\'EMA20 {latest_ema:.1f} | \'\n        f\'Oscillator {latest_osc:.4f}\',\n        fontsize=14\n    )\n\n    plt.show()\n\n\n# S&P500 통합 그래프\nplot_fear_greed_combined(\n    recent,\n    label=\'SPX\',\n    price_col=\'S&P500\',\n    market_name=\'S&P500\'\n)\n\n# NASDAQ 통합 그래프\nplot_fear_greed_combined(\n    recent,\n    label=\'NDX\',\n    price_col=\'NASDAQ\',\n    market_name=\'NASDAQ\'\n)\n\n\n# ============================================================\n# 10) QQQ SuperMA + Gap%\n# ============================================================\n\ndef plot_super_ma_gap(\n    df,\n    price_col,\n    label,\n    title\n):\n    chart_df = df.dropna(\n        subset=[\n            price_col,\n            f\'{label}_SuperMA\',\n            f\'{label}_GapPct\'\n        ]\n    ).copy()\n\n    if chart_df.empty:\n        print(\n            f\'{title}: 표시할 데이터가 없습니다.\'\n        )\n        return\n\n    fig, ax1 = plt.subplots(\n        figsize=(14, 7)\n    )\n\n    ax1.plot(\n        chart_df.index,\n        chart_df[price_col],\n        label=f\'{label} Price\',\n        color=\'black\'\n    )\n\n    ax1.plot(\n        chart_df.index,\n        chart_df[\n            f\'{label}_SuperMA\'\n        ],\n        label=(\n            f\'{label} SuperMA \'\n            f\'(20/60/120/200 avg)\'\n        ),\n        linestyle=\'--\',\n        color=\'orange\'\n    )\n\n    ax1.set_ylabel(\n        f\'{label} Price\'\n    )\n\n    ax1.grid(True)\n\n    ax2 = ax1.twinx()\n\n    ax2.plot(\n        chart_df.index,\n        chart_df[\n            f\'{label}_GapPct\'\n        ],\n        label=(\n            f\'{label} Gap% \'\n            f\'vs SuperMA\'\n        ),\n        color=\'purple\',\n        alpha=0.7\n    )\n\n    ax2.set_ylabel(\n        \'Gap %\',\n        color=\'purple\'\n    )\n\n    lines1, labels1 = (\n        ax1.get_legend_handles_labels()\n    )\n\n    lines2, labels2 = (\n        ax2.get_legend_handles_labels()\n    )\n\n    ax1.legend(\n        lines1 + lines2,\n        labels1 + labels2,\n        loc=\'upper left\'\n    )\n\n    plt.title(title)\n\n    plt.show()\n\n\nplot_super_ma_gap(\n    recent,\n    price_col=\'QQQ\',\n    label=\'QQQ\',\n    title=(\n        f\'QQQ vs SuperMA and Gap% \'\n        f\'(Last {DISPLAY_MONTHS} Months)\'\n    )\n)\n\nplot_super_ma_gap(\n    recent,\n    price_col=\'SPY\',\n    label=\'SPY\',\n    title=(\n        f\'SPY vs SuperMA and Gap% \'\n        f\'(Last {DISPLAY_MONTHS} Months)\'\n    )\n)\n\n\n# ============================================================\n# 11) Elder Impulse 그래프\n# ============================================================\n\ndef plot_impulse(\n    df,\n    price_col,\n    ema_col,\n    macd_col,\n    title\n):\n    chart_df = df.dropna(\n        subset=[\n            price_col,\n            ema_col,\n            macd_col\n        ]\n    ).copy()\n\n    if chart_df.empty:\n        print(\n            f\'{title}: 표시할 데이터가 없습니다.\'\n        )\n        return\n\n    impulse_colors = (\n        get_impulse_colors(\n            chart_df,\n            ema_col,\n            macd_col\n        )\n    )\n\n    fig, ax = plt.subplots(\n        figsize=(14, 7)\n    )\n\n    ax.plot(\n        chart_df.index,\n        chart_df[price_col],\n        color=\'black\',\n        label=f\'{price_col} Price\'\n    )\n\n    ax.scatter(\n        chart_df.index,\n        chart_df[price_col],\n        c=impulse_colors,\n        s=20,\n        label=\'Impulse\'\n    )\n\n    ax.set_ylabel(\n        f\'{price_col} Price\'\n    )\n\n    ax.grid(True)\n\n    ax.legend(\n        loc=\'upper left\'\n    )\n\n    plt.title(title)\n\n    plt.show()\n\n\nplot_impulse(\n    recent,\n    price_col=\'QQQ\',\n    ema_col=\'QQQ_EMA13\',\n    macd_col=\'QQQ_MACD_Hist\',\n    title=(\n        f\'QQQ Price with Elder Impulse System \'\n        f\'(Last {DISPLAY_MONTHS} Months)\'\n    )\n)\n\nplot_impulse(\n    recent,\n    price_col=\'SPY\',\n    ema_col=\'SPY_EMA13\',\n    macd_col=\'SPY_MACD_Hist\',\n    title=(\n        f\'SPY Price with Elder Impulse System \'\n        f\'(Last {DISPLAY_MONTHS} Months)\'\n    )\n)\n\n\n# ============================================================\n# 12) DeMark TD Setup 그래프\n# ============================================================\n\ndef plot_td_setup(\n    df,\n    price_col,\n    label,\n    title\n):\n    sell_col = (\n        f\'{label}_TD_SellSetup\'\n    )\n\n    buy_col = (\n        f\'{label}_TD_BuySetup\'\n    )\n\n    chart_df = df.dropna(\n        subset=[\n            price_col,\n            sell_col,\n            buy_col\n        ]\n    ).copy()\n\n    if chart_df.empty:\n        print(\n            f\'{title}: 표시할 데이터가 없습니다.\'\n        )\n        return\n\n    fig, ax1 = plt.subplots(\n        figsize=(14, 7)\n    )\n\n    line_price, = ax1.plot(\n        chart_df.index,\n        chart_df[price_col],\n        color=\'black\',\n        label=f\'{label} Price\'\n    )\n\n    ax1.set_ylabel(\n        f\'{label} Price\',\n        color=\'black\'\n    )\n\n    ax1.tick_params(\n        axis=\'y\',\n        labelcolor=\'black\'\n    )\n\n    ax1.grid(True)\n\n\n    ax2 = ax1.twinx()\n\n    line_sell, = ax2.plot(\n        chart_df.index,\n        chart_df[sell_col],\n        color=\'red\',\n        label=\'TD Sell Setup\'\n    )\n\n    line_buy, = ax2.plot(\n        chart_df.index,\n        chart_df[buy_col],\n        color=\'blue\',\n        label=\'TD Buy Setup\'\n    )\n\n    ax2.set_ylabel(\n        \'TD Setup Count\',\n        color=\'gray\'\n    )\n\n    ax2.tick_params(\n        axis=\'y\',\n        labelcolor=\'gray\'\n    )\n\n    max_td = (\n        chart_df[\n            [\n                sell_col,\n                buy_col\n            ]\n        ]\n        .max()\n        .max()\n    )\n\n    ax2.set_ylim(\n        0,\n        max_td + 2\n    )\n\n    lines = [\n        line_price,\n        line_sell,\n        line_buy\n    ]\n\n    ax1.legend(\n        lines,\n        [\n            line.get_label()\n            for line in lines\n        ],\n        loc=\'upper left\'\n    )\n\n    plt.title(title)\n\n    plt.show()\n\n\nplot_td_setup(\n    recent,\n    price_col=\'SPY\',\n    label=\'SPY\',\n    title=(\n        f\'SPY Price with DeMark TD Setup Counts \'\n        f\'(Last {DISPLAY_MONTHS} Months)\'\n    )\n)\n\nplot_td_setup(\n    recent,\n    price_col=\'QQQ\',\n    label=\'QQQ\',\n    title=(\n        f\'QQQ Price with DeMark TD Setup Counts \'\n        f\'(Last {DISPLAY_MONTHS} Months)\'\n    )\n)\n\n\n# ============================================================\n# 13) 최신 Fear & Greed 수치 출력\n# ============================================================\n\ndef print_latest_fear_greed(\n    df,\n    label,\n    market_name,\n    price_col\n):\n    required = [\n        f\'{label}_FG_Score\',\n        f\'{label}_FG_EMA20_Score\',\n        f\'{label}_MACD\',\n        f\'{label}_Signal\',\n        f\'{label}_Oscillator\',\n        price_col\n    ]\n\n    valid = (\n        df\n        .dropna(\n            subset=required\n        )\n        .copy()\n    )\n\n    if valid.empty:\n        print(\n            f\'{market_name}: \'\n            f\'계산 가능한 데이터가 없습니다.\'\n        )\n        return\n\n    latest = valid.iloc[-1]\n\n    print(\'=\' * 60)\n    print(f\'{market_name} 최신 Fear & Greed\')\n    print(\'=\' * 60)\n\n    print(\n        f\'기준일: \'\n        f\'{latest.name.strftime("%Y-%m-%d")}\'\n    )\n\n    print(\n        f\'{market_name}: \'\n        f\'{latest[price_col]:,.2f}\'\n    )\n\n    print(\n        f\'Fear & Greed Index: \'\n        f\'{latest[f"{label}_FG_Score"]:.2f}\'\n    )\n\n    print(\n        f\'F&G EMA20: \'\n        f\'{latest[f"{label}_FG_EMA20_Score"]:.2f}\'\n    )\n\n    print(\n        f\'MACD: \'\n        f\'{latest[f"{label}_MACD"]:.6f}\'\n    )\n\n    print(\n        f\'Signal: \'\n        f\'{latest[f"{label}_Signal"]:.6f}\'\n    )\n\n    print(\n        f\'Oscillator: \'\n        f\'{latest[f"{label}_Oscillator"]:.6f}\'\n    )\n\n\nprint_latest_fear_greed(\n    data,\n    label=\'SPX\',\n    market_name=\'S&P500\',\n    price_col=\'S&P500\'\n)\n\nprint_latest_fear_greed(\n    data,\n    label=\'NDX\',\n    market_name=\'NASDAQ\',\n    price_col=\'NASDAQ\'\n)'
AI_SRC='# ============================================================\n# AI Tech Breadth & Peak-out Dashboard\n# ============================================================\n\n\nimport yfinance as yf\nimport pandas as pd\nimport numpy as np\nimport matplotlib.pyplot as plt\n\n# ============================================================\n# 1. Universe\n# ============================================================\n\nstocks = {\n    # US\n    "NVDA": "NVDA",\n    "AVGO": "AVGO",\n    "AMD": "AMD",\n    "TSM": "TSM",\n    "ASML": "ASML",\n    "MU": "MU",\n    "ARM": "ARM",\n    "QCOM": "QCOM",\n    "MRVL": "MRVL",\n    "LRCX": "LRCX",\n    "AMAT": "AMAT",\n    "KLAC": "KLAC",\n    "CDNS": "CDNS",\n    "SNPS": "SNPS",\n    "ANET": "ANET",\n    "TXN": "TXN",\n    "ON": "ON",\n    "DELL": "DELL",\n\n    # Added US\n    "Sandisk": "SNDK",\n    "Intel": "INTC",\n    "Amkor": "AMKR",\n    "WesternDigital": "WDC",\n    "Seagate": "STX",\n    "Lumentum": "LITE",\n    "Corning": "GLW",\n    "AsteraLabs": "ALAB",\n\n    # Korea\n    "Samsung": "005930.KS",\n    "SKHynix": "000660.KS",\n    "SamsungElectroMechanics": "009150.KS",\n\n    # Japan\n    "TokyoElectron": "8035.T",\n    "Advantest": "6857.T",\n    "Disco": "6146.T",\n    "Lasertec": "6920.T",\n    "SCREEN": "7735.T",\n    "Socionext": "6526.T",\n    "Murata": "6981.T",\n    "Kioxia": "285A.T",\n\n    # Taiwan / ADR\n    "UMC": "UMC",\n    "ASE": "ASX",\n    "Himax": "HIMX",\n    "SiliconMotion": "SIMO"\n}\n\n# ============================================================\n# 2. Download\n# ============================================================\n\nraw = yf.download(\n    list(stocks.values()),\n    period="3y",\n    auto_adjust=True,\n    progress=False,\n    group_by="column"\n)\n\nprices = raw["Close"].copy()\n\nreverse = {\n    ticker: name\n    for name, ticker in stocks.items()\n}\n\nprices = prices.rename(columns=reverse)\nprices = prices.sort_index()\n\n# 국가별 휴장일 차이를 고려\nprices = prices.ffill(limit=5)\n\n# 200일선 계산이 가능한 종목만 사용\nminimum_data = 220\n\nvalid_columns = prices.columns[\n    prices.notna().sum() >= minimum_data\n]\n\nexcluded_columns = [\n    col for col in prices.columns\n    if col not in valid_columns\n]\n\nprices = prices[valid_columns]\n\nprint(f"분석 종목 수: {len(prices.columns)}개")\n\nif excluded_columns:\n    print("데이터 부족으로 제외:", excluded_columns)\n\nprint(\n    f"분석 기간: "\n    f"{prices.index.min().date()} ~ "\n    f"{prices.index.max().date()}"\n)\n\n# ============================================================\n# 3. Positive / Negative Counts\n# ============================================================\n\nperiods = {\n    "1M": 21,\n    "2M": 42,\n    "3M": 63,\n    "6M": 126\n}\n\ncount_rows = []\n\nfor period_name, days in periods.items():\n\n    period_return = (\n        prices\n        .pct_change(days, fill_method=None)\n        .iloc[-1]\n        .dropna()\n    )\n\n    positive_count = int((period_return > 0).sum())\n    negative_count = int((period_return < 0).sum())\n    zero_count = int((period_return == 0).sum())\n    total_count = len(period_return)\n\n    count_rows.append({\n        "Period": period_name,\n        "Positive": positive_count,\n        "Negative": negative_count,\n        "Zero": zero_count,\n        "Total": total_count,\n        "Positive_Ratio": (\n            positive_count / total_count * 100\n            if total_count > 0 else np.nan\n        ),\n        "Negative_Ratio": (\n            negative_count / total_count * 100\n            if total_count > 0 else np.nan\n        )\n    })\n\ncount_table = pd.DataFrame(\n    count_rows\n).set_index("Period")\n\nprint("\\n기간별 상승·하락 종목 수")\n\ndisplay(\n    count_table.style.format({\n        "Positive": "{:.0f}",\n        "Negative": "{:.0f}",\n        "Zero": "{:.0f}",\n        "Total": "{:.0f}",\n        "Positive_Ratio": "{:.1f}%",\n        "Negative_Ratio": "{:.1f}%"\n    })\n)\n\n# ============================================================\n# 4. Breadth Indicators\n# ============================================================\n\nma20 = prices.rolling(\n    20,\n    min_periods=15\n).mean()\n\nma60 = prices.rolling(\n    60,\n    min_periods=45\n).mean()\n\nma200 = prices.rolling(\n    200,\n    min_periods=160\n).mean()\n\nret60 = prices.pct_change(\n    60,\n    fill_method=None\n)\n\n# 각 날짜마다 실제 데이터가 있는 종목만 계산\nvalid_count = prices.notna().sum(axis=1)\n\nabove_ma20_count = (\n    (prices > ma20) &\n    prices.notna() &\n    ma20.notna()\n).sum(axis=1)\n\nabove_ma60_count = (\n    (prices > ma60) &\n    prices.notna() &\n    ma60.notna()\n).sum(axis=1)\n\nabove_ma200_count = (\n    (prices > ma200) &\n    prices.notna() &\n    ma200.notna()\n).sum(axis=1)\n\npositive_60d_count = (\n    (ret60 > 0) &\n    ret60.notna()\n).sum(axis=1)\n\nma20_available = (\n    prices.notna() &\n    ma20.notna()\n).sum(axis=1)\n\nma60_available = (\n    prices.notna() &\n    ma60.notna()\n).sum(axis=1)\n\nma200_available = (\n    prices.notna() &\n    ma200.notna()\n).sum(axis=1)\n\nret60_available = ret60.notna().sum(axis=1)\n\nabove_ma20 = (\n    above_ma20_count /\n    ma20_available.replace(0, np.nan) *\n    100\n)\n\nabove_ma60 = (\n    above_ma60_count /\n    ma60_available.replace(0, np.nan) *\n    100\n)\n\nabove_ma200 = (\n    above_ma200_count /\n    ma200_available.replace(0, np.nan) *\n    100\n)\n\npositive_60d = (\n    positive_60d_count /\n    ret60_available.replace(0, np.nan) *\n    100\n)\n\nbreadth = pd.DataFrame({\n    "Above_MA20": above_ma20,\n    "Above_MA60": above_ma60,\n    "Above_MA200": above_ma200,\n    "Positive_60D": positive_60d\n})\n\n# ============================================================\n# 5. Breadth Score\n# ============================================================\n\n# 단기 20%, 중기 35%, 장기 25%, 수익률 확산 20%\nbreadth["Breadth_Score"] = (\n    breadth["Above_MA20"] * 0.20 +\n    breadth["Above_MA60"] * 0.35 +\n    breadth["Above_MA200"] * 0.25 +\n    breadth["Positive_60D"] * 0.20\n)\n\n# 노이즈 축소\nbreadth["Breadth_Score_MA5"] = (\n    breadth["Breadth_Score"]\n    .rolling(5, min_periods=3)\n    .mean()\n)\n\nbreadth["Breadth_Score_MA10"] = (\n    breadth["Breadth_Score"]\n    .rolling(10, min_periods=5)\n    .mean()\n)\n\n# 당일 점수와 5일 평균의 차이\nbreadth["Breadth_Diff"] = (\n    breadth["Breadth_Score"] -\n    breadth["Breadth_Score_MA5"]\n)\n\n# 기울기\nbreadth["Slope_3D"] = (\n    breadth["Breadth_Score_MA5"] -\n    breadth["Breadth_Score_MA5"].shift(3)\n)\n\nbreadth["Slope_5D"] = (\n    breadth["Breadth_Score_MA5"] -\n    breadth["Breadth_Score_MA5"].shift(5)\n)\n\nbreadth["Slope_10D"] = (\n    breadth["Breadth_Score_MA5"] -\n    breadth["Breadth_Score_MA5"].shift(10)\n)\n\n# 최근 10일 중 점수가 하락한 날짜 수\nbreadth["Falling_Days_10D"] = (\n    breadth["Breadth_Score_MA5"]\n    .diff()\n    .lt(0)\n    .rolling(10)\n    .sum()\n)\n\n# ============================================================\n# 6. Equal-weight AI Tech Index\n# ============================================================\n\n# 개별 종목을 시작점 100으로 정규화\nnormalized_prices = (\n    prices /\n    prices.apply(\n        lambda col: col.dropna().iloc[0]\n        if not col.dropna().empty\n        else np.nan\n    )\n) * 100\n\n# 동일가중 지수\nbreadth["AI_Tech_Index"] = (\n    normalized_prices.mean(axis=1)\n)\n\nbreadth["AI_Index_MA20"] = (\n    breadth["AI_Tech_Index"]\n    .rolling(20)\n    .mean()\n)\n\nbreadth["AI_Index_20D_Return"] = (\n    breadth["AI_Tech_Index"]\n    .pct_change(20) *\n    100\n)\n\nbreadth["AI_Index_60D_Return"] = (\n    breadth["AI_Tech_Index"]\n    .pct_change(60) *\n    100\n)\n\n# ============================================================\n# 7. Divergence Detection\n# ============================================================\n\n# 지수는 20일 신고가 부근인데\n# Breadth Score는 최근 20일 고점 대비 약해지는 경우\nindex_high_20 = (\n    breadth["AI_Tech_Index"]\n    .rolling(20)\n    .max()\n)\n\nbreadth_high_20 = (\n    breadth["Breadth_Score_MA5"]\n    .rolling(20)\n    .max()\n)\n\nbreadth["Index_Near_20D_High"] = (\n    breadth["AI_Tech_Index"] >=\n    index_high_20 * 0.99\n)\n\nbreadth["Breadth_From_20D_High"] = (\n    breadth["Breadth_Score_MA5"] -\n    breadth_high_20\n)\n\nbreadth["Bearish_Divergence"] = (\n    breadth["Index_Near_20D_High"] &\n    (breadth["Breadth_From_20D_High"] <= -10) &\n    (breadth["Slope_5D"] < 0)\n)\n\n# 강한 다이버전스:\n# 지수는 고점권인데 Breadth가 고점보다 20점 이상 낮음\nbreadth["Strong_Bearish_Divergence"] = (\n    breadth["Index_Near_20D_High"] &\n    (breadth["Breadth_From_20D_High"] <= -20) &\n    (breadth["Slope_10D"] < 0)\n)\n\n# ============================================================\n# 8. Risk Level\n# ============================================================\n\ndef classify_risk(row):\n\n    score = row["Breadth_Score_MA5"]\n    slope_5d = row["Slope_5D"]\n    slope_10d = row["Slope_10D"]\n    divergence = row["Bearish_Divergence"]\n    strong_divergence = row["Strong_Bearish_Divergence"]\n\n    if pd.isna(score):\n        return "데이터 부족"\n\n    if strong_divergence:\n        return "피크아웃 강경고"\n\n    if divergence:\n        return "피크아웃 경고"\n\n    if score >= 70 and slope_5d >= 0:\n        return "강세"\n\n    if score >= 70 and slope_5d < 0:\n        return "고점 경계"\n\n    if score >= 60:\n        return "정상"\n\n    if score >= 50:\n        if slope_5d < 0:\n            return "주의"\n        return "중립"\n\n    if score >= 35:\n        if slope_10d < 0:\n            return "위험"\n        return "약세 반등"\n\n    if score < 35 and slope_5d < 0:\n        return "투매 진행"\n\n    if score < 35 and slope_5d >= 0:\n        return "투매 후 반등"\n\n    return "중립"\n\nbreadth["Risk_Level"] = breadth.apply(\n    classify_risk,\n    axis=1\n)\n\n# ============================================================\n# 9. Current Summary\n# ============================================================\n\nlatest = breadth.dropna(\n    subset=["Breadth_Score_MA5"]\n).iloc[-1]\n\nlatest_date = breadth.dropna(\n    subset=["Breadth_Score_MA5"]\n).index[-1]\n\nlatest_summary = pd.DataFrame({\n    "현재값": {\n        "20일선 위 종목 비율": latest["Above_MA20"],\n        "60일선 위 종목 비율": latest["Above_MA60"],\n        "200일선 위 종목 비율": latest["Above_MA200"],\n        "60일 수익률 플러스 비율": latest["Positive_60D"],\n        "Breadth Score": latest["Breadth_Score"],\n        "Breadth Score MA5": latest["Breadth_Score_MA5"],\n        "Breadth Diff": latest["Breadth_Diff"],\n        "3일 기울기": latest["Slope_3D"],\n        "5일 기울기": latest["Slope_5D"],\n        "10일 기울기": latest["Slope_10D"],\n        "최근 10일 하락 일수": latest["Falling_Days_10D"],\n        "20일 고점 대비 Breadth": latest["Breadth_From_20D_High"]\n    }\n})\n\nprint(f"\\n기준일: {latest_date.date()}")\n\ndisplay(\n    latest_summary.style.format("{:.1f}")\n)\n\nprint(f"현재 위험 단계: {latest[\'Risk_Level\']}")\nprint(\n    "Bearish Divergence:",\n    bool(latest["Bearish_Divergence"])\n)\nprint(\n    "Strong Bearish Divergence:",\n    bool(latest["Strong_Bearish_Divergence"])\n)\n\n# ============================================================\n# 10. Positive / Negative Count Chart\n# ============================================================\n\ncount_plot = count_table[\n    ["Positive", "Negative"]\n]\n\nax = count_plot.plot(\n    kind="bar",\n    figsize=(10, 5)\n)\n\nax.set_title(\n    "AI Tech Positive / Negative Count"\n)\nax.set_xlabel("")\nax.set_ylabel("Number of Stocks")\nax.tick_params(\n    axis="x",\n    rotation=0\n)\nax.grid(\n    axis="y",\n    alpha=0.3\n)\n\nplt.tight_layout()\nplt.show()\n\n# ============================================================\n# 11. Moving Average Breadth\n# ============================================================\n\nplt.figure(figsize=(15, 6))\n\nplt.plot(\n    breadth.index,\n    breadth["Above_MA20"],\n    label="Above MA20"\n)\n\nplt.plot(\n    breadth.index,\n    breadth["Above_MA60"],\n    label="Above MA60"\n)\n\nplt.plot(\n    breadth.index,\n    breadth["Above_MA200"],\n    label="Above MA200"\n)\n\nplt.axhline(\n    70,\n    linestyle="--",\n    alpha=0.5\n)\n\nplt.axhline(\n    50,\n    linestyle="--",\n    alpha=0.5\n)\n\nplt.axhline(\n    30,\n    linestyle="--",\n    alpha=0.5\n)\n\nplt.title(\n    "AI Tech Moving Average Breadth"\n)\nplt.ylabel("Stocks (%)")\nplt.ylim(0, 100)\nplt.legend()\nplt.grid(alpha=0.3)\n\nplt.tight_layout()\nplt.show()\n\n# ============================================================\n# 12. Breadth Score\n# ============================================================\n\nplt.figure(figsize=(15, 6))\n\nplt.plot(\n    breadth.index,\n    breadth["Breadth_Score"],\n    alpha=0.30,\n    label="Daily Breadth Score"\n)\n\nplt.plot(\n    breadth.index,\n    breadth["Breadth_Score_MA5"],\n    linewidth=2,\n    label="Breadth Score MA5"\n)\n\nplt.axhline(\n    70,\n    linestyle="--",\n    alpha=0.5\n)\n\nplt.axhline(\n    60,\n    linestyle="--",\n    alpha=0.5\n)\n\nplt.axhline(\n    50,\n    linestyle="--",\n    alpha=0.5\n)\n\nplt.axhline(\n    35,\n    linestyle="--",\n    alpha=0.5\n)\n\nplt.title("AI Tech Breadth Score")\nplt.ylabel("Score")\nplt.ylim(0, 100)\nplt.legend()\nplt.grid(alpha=0.3)\n\nplt.tight_layout()\nplt.show()\n\n# ============================================================\n# 13. Breadth Slope\n# ============================================================\n\nplt.figure(figsize=(15, 5))\n\nplt.plot(\n    breadth.index,\n    breadth["Slope_5D"],\n    label="5D Breadth Slope"\n)\n\nplt.plot(\n    breadth.index,\n    breadth["Slope_10D"],\n    label="10D Breadth Slope"\n)\n\nplt.axhline(\n    0,\n    linewidth=1\n)\n\nplt.axhline(\n    -10,\n    linestyle="--",\n    alpha=0.5\n)\n\nplt.axhline(\n    10,\n    linestyle="--",\n    alpha=0.5\n)\n\nplt.title("AI Tech Breadth Slope")\nplt.ylabel("Score Change")\nplt.legend()\nplt.grid(alpha=0.3)\n\nplt.tight_layout()\nplt.show()\n\n# ============================================================\n# 14. AI Tech Index vs Breadth Score\n# ============================================================\n\nfig, ax1 = plt.subplots(figsize=(15, 6))\n\n# 왼쪽 축: 동일가중 지수\nline1 = ax1.plot(\n    breadth.index,\n    breadth["AI_Tech_Index"],\n    color="black",\n    linewidth=1.8,\n    label="AI Tech Equal-weight Index"\n)\n\nax1.set_ylabel(\n    "AI Tech Index",\n    color="black"\n)\n\nax1.tick_params(\n    axis="y",\n    labelcolor="black"\n)\n\nax1.grid(alpha=0.3)\n\n# 오른쪽 축: Breadth Score\nax2 = ax1.twinx()\n\nline2 = ax2.plot(\n    breadth.index,\n    breadth["Breadth_Score_MA5"],\n    color="orange",\n    linewidth=2.0,\n    label="Breadth Score MA5"\n)\n\nax2.set_ylabel(\n    "Breadth Score",\n    color="orange"\n)\n\nax2.tick_params(\n    axis="y",\n    labelcolor="orange"\n)\n\nax2.set_ylim(0, 100)\n\n# 강한 다이버전스 구간 표시\nstrong_divergence_dates = breadth.index[\n    breadth["Strong_Bearish_Divergence"].fillna(False)\n]\n\nfor date in strong_divergence_dates:\n    ax1.axvline(\n        date,\n        color="red",\n        alpha=0.10\n    )\n\n# 범례 합치기\nlines = line1 + line2\nlabels = [\n    line.get_label()\n    for line in lines\n]\n\nax1.legend(\n    lines,\n    labels,\n    loc="upper left"\n)\n\nplt.title(\n    "AI Tech Equal-weight Index vs Breadth"\n)\n\nplt.tight_layout()\nplt.show()\n\n# ============================================================\n# 15. Recent 30 Trading Days\n# ============================================================\n\nrecent_columns = [\n    "Above_MA20",\n    "Above_MA60",\n    "Above_MA200",\n    "Positive_60D",\n    "Breadth_Score_MA5",\n    "Breadth_Diff",\n    "Slope_5D",\n    "Slope_10D",\n    "Breadth_From_20D_High",\n    "Bearish_Divergence",\n    "Strong_Bearish_Divergence",\n    "Risk_Level"\n]\n\nrecent_table = (\n    breadth[recent_columns]\n    .tail(30)\n)\n\ndisplay(\n    recent_table.style.format({\n        "Above_MA20": "{:.1f}",\n        "Above_MA60": "{:.1f}",\n        "Above_MA200": "{:.1f}",\n        "Positive_60D": "{:.1f}",\n        "Breadth_Score_MA5": "{:.1f}",\n        "Breadth_Diff": "{:+.1f}",\n        "Slope_5D": "{:+.1f}",\n        "Slope_10D": "{:+.1f}",\n        "Breadth_From_20D_High": "{:+.1f}"\n    })\n)'
ROT_SRC='# ============================================================\n# 미국 업종 ETF MASTER\n# 52W FIXED + Rotation_B FIXED\n#\n# 목적\n# ① 순수 52주 신고가 전략 (BUG FIX)\n# ② 52주 신고가 + Weak Regime Rotation_B (BUG FIX)\n# ③ SPY Buy & Hold\n#\n# ------------------------------------------------------------\n# 공통 52W 전략\n# - 6개월 SPY 대비 RS Top20\n# - 종가 > 직전 252거래일 종가 최고치\n# - 최대 4종목\n# - 종목당 최대 25%\n# - Close < 설정된 매도 이동평균(SELL_MA_DAYS) 이면 매도\n# - 그룹 제한 유지\n#\n# ------------------------------------------------------------\n# Rotation_B\n#\n# Weak Regime 판단:\n# - "순수 52W FIXED 전략"의 최근 20거래일 수익률을\n#   SPY와 QQQ 두 기준지수에 각각 비교\n# - SPY 대비 초과수익 <= -1% AND QQQ 대비 초과수익 <= -1%\n#   두 조건을 동시에 만족할 때만 WEAK_ROTATION\n# - 둘 중 하나라도 -1%보다 양호하면 NORMAL_52W\n# - 6개월 RS 및 Rotation_B 후보 계산 기준은 기존처럼 SPY 유지\n#\n# WEAK_ROTATION에서 신규매수 후보:\n# - 5D 수익률이 SPY 5D보다 강함\n# - 20D RS 순위가 10거래일 전보다 10등 이상 개선\n# - 당일 종가가 직전 20거래일 종가 최고치 돌파\n#\n# 후보 우선순위:\n# 1) 10일간 RS순위 개선폭 큰 순\n# 2) 5D SPY 대비 RS 강한 순\n# 3) 현재 20D RS 순위 좋은 순\n#\n# 중요:\n# - Regime이 바뀌어도 기존 보유종목은 강제매도하지 않음.\n# - 기존 보유종목은 설정된 매도 이동평균(SELL_MA_DAYS) 이탈 때만 매도.\n# - Regime은 "빈 슬롯에 무엇을 새로 살지"만 결정.\n#\n# ------------------------------------------------------------\n# ★ BUG FIX\n#\n# 과거 문제:\n# 신규종목을 무조건 25% 추가하면서\n# 기존 보유 비중 drift 때문에 총 투자비중이 100%를 넘을 수 있었음.\n#\n# 이번 버전:\n# available_cash = 1 - 현재 투자비중\n# buy_weight = min(25%, available_cash)\n#\n# → 52W와 Rotation_B 모두 동일하게 수정\n# → 총 투자비중은 절대 100% 초과 불가\n#\n# ------------------------------------------------------------\n# 체결 가정\n# - signal_date 종가에서 신호 확인\n# - signal_date 종가 체결 가정\n# - 다음 거래일부터 수익률 반영\n#\n# 최신일 신호는 성과에 소급하지 않고\n# Final_Weights에만 즉시 반영\n# ============================================================\n\n\n# ============================================================\n# 0. 설치 / Import\n# ============================================================\n\n\nimport time\nimport numpy as np\nimport pandas as pd\nimport yfinance as yf\nimport matplotlib.pyplot as plt\n\n\n\n# ============================================================\n# 1. 기본 설정\n# ============================================================\n\nDOWNLOAD_PERIOD = "3y"\nDOWNLOAD_INTERVAL = "1d"\n\nBATCH_SIZE = 10\nMAX_RETRIES = 3\nRETRY_WAIT_SECONDS = 4\nBATCH_WAIT_SECONDS = 2\n\nBENCHMARK = "SPY"\nREGIME_BENCHMARK = "QQQ"  # Weak Regime 보조 기준지수\n\n# 52W 전략\nRS_LOOKBACK = 126\nHIGH_LOOKBACK = 252\nSELL_MA_DAYS = 20  # 기본 실행값. 아래 민감도 테스트에서 20/40/60일선을 모두 비교\nRS_TOP_N = 20\n\nMAX_HOLDINGS = 4\nMAX_WEIGHT_PER_ETF = 0.25\n\nTRANSACTION_COST = 0.001\n\nUSE_GROUP_LIMIT = True\n\n# Rotation_B / Regime\nWEAK_LOOKBACK = 20\nWEAK_THRESHOLD = -0.01\n\nROT_RS_SHORT = 5\nROT_RS_MEDIUM = 20\n\nROT_RANK_LOOKBACK = 10\nROT_RANK_IMPROVE = 10\n\nROT_BREAKOUT = 20\n\nEPS = 1e-10\n\n\n# ============================================================\n# 가격 데이터 신뢰성 검증 설정 (2026-11 SOXX / ITA 3:1 split)\n# ------------------------------------------------------------\n# 1) Yahoo의 자동 가격 복구(repair=True)를 우선 시도\n# 2) 분할일 인접한 3배/1/3배 불연속을 명시된 분할 비율로 보정\n# 3) 그래도 일간 50% 초과 급등락이 있으면 ETF를 매매 대상에서 제외\n#    (임의로 수익률을 0으로 바꾸거나 비정상 가격으로 매수하지 않음)\n# ============================================================\n\nUSE_YFINANCE_REPAIR = True\nKNOWN_FORWARD_SPLITS = {\n    "SOXX": {"effective_date": "2026-11-05", "ratio": 3.0},\n    "ITA": {"effective_date": "2026-11-05", "ratio": 3.0},\n}\nSPLIT_SCAN_DAYS_BEFORE = 14\nSPLIT_SCAN_DAYS_AFTER = 7\nSPLIT_RATIO_TOLERANCE = (0.65, 1.35)\nABNORMAL_DAILY_RETURN_LIMIT = 0.50\nPRICE_VALIDATION_REPORT_ROWS = 10\n\n# ============================================================\n# 2. 미국 업종 ETF 유니버스\n# ============================================================\n\nindustry_etfs = {\n\n    "SPY": "S&P 500",\n\n    "XLK": "Technology",\n    "XLC": "Communication Services",\n    "XLY": "Consumer Discretionary",\n    "XLP": "Consumer Staples",\n    "XLI": "Industrials",\n    "XLB": "Materials",\n    "XLE": "Energy",\n    "XLF": "Financials",\n    "XLV": "Health Care",\n    "XLU": "Utilities",\n    "XLRE": "Real Estate",\n\n    "SOXX": "Semiconductors",\n    "IGV": "Software",\n    "SKYY": "Cloud Computing",\n    "FDN": "Internet",\n    "BUG" : "Cybersecurity",\n\n    "XOP": "Oil & Gas Exploration",\n    "OIH": "Oil Services",\n    "CRAK": "Oil Refining",\n    "AMLP": "Energy Infrastructure",\n    "URA": "Uranium",\n\n    "KRE": "Regional Banks",\n    "IAI": "Broker Dealers & Exchanges",\n    "KIE": "Insurance",\n    "BIZD": "Business Development Companies",\n\n    "IBB": "Biotechnology",\n    "IHI": "Medical Devices",\n    "IHF": "Health Care Providers",\n    "IHE": "Pharmaceuticals",\n    "ARKG": "Genomic Revolution",\n    "GNOM": "Genomics & Biotechnology",\n\n    "XRT": "Retail",\n    "XHB": "Homebuilders",\n    "PEJ": "Leisure & Entertainment",\n    "PBJ": "Food & Beverage",\n\n    "ITA": "Aerospace & Defense",\n    "IYT": "Transportation",\n    "TOLZ": "Global Infrastructure",\n    "CGW": "Global Water",\n    "AIRR": "US Industrial Renaissance",\n\n    "GDX": "Gold Miners",\n    "SIL": "Silver Miners",\n    "SLX": "Steel",\n    "COPX": "Copper Miners",\n    "REMX": "Rare Earth & Strategic Metals",\n    "MOO": "Agribusiness",\n    "WOOD": "Timber & Forestry",\n\n    "ICLN": "Global Clean Energy",\n    "TAN": "Solar Energy",\n    "FAN": "Wind Energy",\n    "GRID": "Smart Grid",\n\n    "IYZ": "Telecom",\n    "LIT": "Lithium & Battery Tech",\n    "SEA": "Shipping",\n    "CARZ": "Global Auto",\n    "UFO": "Space & Satellite",\n    "ROBO": "Robotics & Automation",\n}\n\n\n# ============================================================\n# 3. 그룹 제한\n# ============================================================\n\nGROUP_MAP = {\n\n    "GDX": "Mining",\n    "SIL": "Mining",\n    "COPX": "Mining",\n    "REMX": "Mining",\n\n    "ICLN": "Clean_Energy",\n    "TAN": "Clean_Energy",\n    "FAN": "Clean_Energy",\n    "GRID": "Clean_Energy",\n}\n\n\nfor ticker in industry_etfs:\n\n    GROUP_MAP.setdefault(\n        ticker,\n        ticker\n    )\n\n\nall_tickers = list(\n    dict.fromkeys(\n        list(industry_etfs.keys())\n        + [REGIME_BENCHMARK]\n    )\n)\n\n\n# ============================================================\n# 4. Yahoo Finance 다운로드\n# ============================================================\n\ndef split_batches(items, size):\n\n    return [\n\n        items[\n            i:i + size\n        ]\n\n        for i in range(\n            0,\n            len(items),\n            size\n        )\n    ]\n\n\ndef extract_close(downloaded, requested):\n\n    if (\n        downloaded is None\n        or\n        downloaded.empty\n    ):\n\n        return pd.DataFrame()\n\n\n    if isinstance(\n        downloaded.columns,\n        pd.MultiIndex\n    ):\n\n        if (\n            "Close"\n            in downloaded.columns.get_level_values(0)\n        ):\n\n            close = (\n                downloaded[\n                    "Close"\n                ]\n                .copy()\n            )\n\n        elif (\n            "Close"\n            in downloaded.columns.get_level_values(1)\n        ):\n\n            close = (\n                downloaded.xs(\n                    "Close",\n                    axis=1,\n                    level=1\n                )\n                .copy()\n            )\n\n        else:\n\n            return pd.DataFrame()\n\n    else:\n\n        if (\n            "Close"\n            not in downloaded.columns\n        ):\n\n            return pd.DataFrame()\n\n\n        close = (\n            downloaded[\n                ["Close"]\n            ]\n            .copy()\n        )\n\n\n        close.columns = [\n            requested[0]\n        ]\n\n\n    if isinstance(\n        close,\n        pd.Series\n    ):\n\n        close = (\n            close.to_frame()\n        )\n\n\n    return close\n\n\ndef download_prices(tickers):\n\n    parts = []\n    failed = []\n\n\n    batches = split_batches(\n        tickers,\n        BATCH_SIZE\n    )\n\n\n    for batch_no, batch in enumerate(\n        batches,\n        start=1\n    ):\n\n\n        print(\n\n            f"다운로드 "\n            f"{batch_no}/{len(batches)}: "\n\n            + ", ".join(\n                batch\n            )\n        )\n\n\n        close = pd.DataFrame()\n\n\n        for attempt in range(\n            1,\n            MAX_RETRIES + 1\n        ):\n\n\n            try:\n\n                raw = yf.download(\n\n                    tickers=batch,\n\n                    period=DOWNLOAD_PERIOD,\n\n                    interval=DOWNLOAD_INTERVAL,\n\n                    auto_adjust=True,\n\n                    repair=USE_YFINANCE_REPAIR,\n\n                    progress=False,\n\n                    threads=False,\n\n                    group_by="column",\n                )\n\n\n                close = extract_close(\n                    raw,\n                    batch\n                )\n\n\n                if (\n                    not close.empty\n                ):\n\n                    break\n\n\n            except Exception as error:\n\n                print(\n\n                    f"시도 {attempt} 실패: "\n                    f"{error}"\n                )\n\n\n            if (\n                attempt\n                < MAX_RETRIES\n            ):\n\n                time.sleep(\n                    RETRY_WAIT_SECONDS\n                )\n\n\n        usable = [\n\n            ticker\n\n            for ticker\n            in batch\n\n            if (\n\n                ticker\n                in close.columns\n\n                and\n\n                not close[\n                    ticker\n                ].dropna().empty\n            )\n        ]\n\n\n        failed.extend([\n\n            ticker\n\n            for ticker\n            in batch\n\n            if (\n                ticker\n                not in usable\n            )\n        ])\n\n\n        if usable:\n\n            parts.append(\n                close[\n                    usable\n                ]\n            )\n\n\n        time.sleep(\n            BATCH_WAIT_SECONDS\n        )\n\n\n    if not parts:\n\n        raise RuntimeError(\n            "Yahoo Finance 가격 다운로드 실패"\n        )\n\n\n    prices = pd.concat(\n        parts,\n        axis=1\n    )\n\n\n    prices = prices.loc[\n        :,\n        ~prices.columns.duplicated()\n    ]\n\n\n    prices = (\n        prices\n        .sort_index()\n        .dropna(\n            how="all"\n        )\n    )\n\n\n    return (\n        prices,\n        sorted(\n            set(\n                failed\n            )\n        )\n    )\n\n\n# ============================================================\n# 4-1. 가격 보정 / 차단 (모든 신호 계산보다 먼저 실행)\n# ============================================================\n\ndef repair_declared_splits(raw_prices):\n    """공식적으로 확인된 분할일 주변의 \'가격 단위 혼재\'만 보정.\n\n    최신(분할 이후) 종가를 1배 가격 기준으로 삼아 이전 날짜를 역방향\n    검사한다. 정상 분할조정 가격이라면 아무 것도 수정하지 않는다.\n    중간 3배 가격 구간만 존재하면 해당 구간만 1/3로 복구한다.\n    """\n    corrected = raw_prices.copy()\n    events = []\n    blocked = {}\n    all_market_date = pd.Timestamp(raw_prices.index.max()).normalize()\n\n    for ticker, rule in KNOWN_FORWARD_SPLITS.items():\n        if ticker not in corrected.columns:\n            continue\n\n        s = pd.to_numeric(corrected[ticker], errors="coerce").dropna()\n        if s.empty:\n            continue\n\n        split_date = pd.Timestamp(rule["effective_date"])\n        ratio = float(rule["ratio"])\n        latest_ticker_date = pd.Timestamp(s.index[-1]).normalize()\n\n        # 분할 이후 시장 데이터는 있지만 해당 ETF의 분할 이후 종가가 없다면\n        # 수동 보정을 강행하지 않고 해당 ETF를 제외한다.\n        if all_market_date >= split_date and latest_ticker_date < split_date:\n            blocked[ticker] = (\n                f"분할일 {split_date.date()} 이후 유효 종가 없음 "\n                f"(마지막 종가: {latest_ticker_date.date()})"\n            )\n            continue\n\n        # 분할 이후 종가를 확인할 수 없는 실행에서는 3배 단위가 어느 쪽인지\n        # 확정할 수 없다. 데이터는 그대로 두고 이상급등락 검사에 맡긴다.\n        if latest_ticker_date < split_date:\n            continue\n\n        raw_values = s.to_numpy(dtype=float)\n        dates_this = pd.DatetimeIndex(s.index)\n        factors = np.ones(len(s), dtype=float)\n        applied_factor = 1.0\n        first_day = split_date - pd.Timedelta(days=SPLIT_SCAN_DAYS_BEFORE)\n        last_day = split_date + pd.Timedelta(days=SPLIT_SCAN_DAYS_AFTER)\n\n        # 분할 이후 가격에서 과거로 이동하며, 분할 조정 여부가 바뀐 경계를\n        # 만나면 보정 배율(×3 또는 ÷3)을 변경한다.\n        for i in range(len(s) - 2, -1, -1):\n            prev_raw, next_raw = raw_values[i], raw_values[i + 1]\n            prev_date, next_date = dates_this[i], dates_this[i + 1]\n            previous_factor = applied_factor\n\n            nearby_split = (\n                first_day <= next_date.normalize() <= last_day\n                and (next_date - prev_date).days <= 7\n            )\n            if nearby_split and prev_raw > 0 and next_raw > 0:\n                raw_ratio = prev_raw / next_raw\n                candidate_divide = raw_ratio / ratio\n                candidate_multiply = raw_ratio * ratio\n                lower, upper = SPLIT_RATIO_TOLERANCE\n\n                if raw_ratio > 2.0 and lower <= candidate_divide <= upper:\n                    # 이전 날짜가 약 3배 높게 기재됨\n                    previous_factor = applied_factor / ratio\n                elif raw_ratio < 0.5 and lower <= candidate_multiply <= upper:\n                    # 이전 날짜가 약 1/3로 기재됨\n                    previous_factor = applied_factor * ratio\n\n            if not np.isclose(previous_factor, applied_factor):\n                events.append({\n                    "Ticker": ticker,\n                    "Boundary": str(next_date.date()),\n                    "Prev_Raw": round(float(prev_raw), 4),\n                    "Next_Raw": round(float(next_raw), 4),\n                    "Raw_Ratio": round(float(prev_raw / next_raw), 4),\n                    "Previous_Factor": round(float(previous_factor), 6),\n                    "Next_Factor": round(float(applied_factor), 6),\n                })\n\n            factors[i] = previous_factor\n            applied_factor = previous_factor\n\n        repaired = s * factors\n        corrected.loc[s.index, ticker] = repaired.to_numpy()\n\n        changed = ~np.isclose(factors, 1.0)\n        if changed.any():\n            change_count = int(changed.sum())\n            print(\n                f"[분할 보정] {ticker}: {change_count}개 날짜 가격 배율 변경 "\n                f"(예: {s.index[np.flatnonzero(changed)[-1]].date()})"\n            )\n\n        # 이번 분할 주변에 가격 불연속이 남았다면 매수 판단에 사용하지 않는다.\n        # 50% 기준은 전체 ETF에 대한 후속 검증에서도 동일하게 사용한다.\n        window = repaired.loc[\n            (repaired.index >= first_day) & (repaired.index <= last_day)\n        ]\n        jumps = window.pct_change(fill_method=None).abs() > ABNORMAL_DAILY_RETURN_LIMIT\n        if jumps.any():\n            blocked[ticker] = (\n                "분할 보정 후에도 분할일 주변에 비정상적 일간 변동 존재: "\n                + ", ".join(str(x.date()) for x in jumps[jumps].index)\n            )\n\n    return corrected, pd.DataFrame(events), blocked\n\n\ndef audit_all_etf_prices(price_data, preblocked=None):\n    """보정 불가능한 비정상 가격이 있는 ETF는 거래 후보에서 제외.\n\n    일간 절대수익률 50% 초과를 \'잠재적 데이터오류\'로 처리한다.\n    진짜 급등락일 수도 있으므로 가격을 임의 보간하지 않는다.\n    """\n    blocked = dict(preblocked or {})\n    for ticker in price_data.columns:\n        valid = pd.to_numeric(price_data[ticker], errors="coerce").dropna()\n        if valid.empty:\n            blocked[ticker] = "유효 가격 없음"\n            continue\n        if (valid <= 0).any():\n            blocked[ticker] = "0 이하 가격 존재"\n            continue\n        returns = valid.pct_change(fill_method=None)\n        bad = returns[returns.abs() > ABNORMAL_DAILY_RETURN_LIMIT]\n        if not bad.empty:\n            info = ", ".join(\n                f"{idx.date()} {ret:+.1%}" for idx, ret in bad.iloc[:3].items()\n            )\n            blocked[ticker] = (\n                f"절대 일간 수익률 {ABNORMAL_DAILY_RETURN_LIMIT:.0%} 초과: {info}"\n            )\n    return blocked\n\n# ============================================================\n# 5. 다운로드 실행\n# ============================================================\n\nprices, failed_tickers = (\n    download_prices(\n        all_tickers\n    )\n)\n\n# 최우선: 분할 오류 검증은 ffill / 상대강도 / 신고가 계산 전에 수행\nraw_prices_before_split_fix = prices.copy()\nprices, split_repair_log, quarantined_tickers = repair_declared_splits(prices)\nquarantined_tickers = audit_all_etf_prices(prices, quarantined_tickers)\n\nprint("\\n" + "=" * 90)\nprint("★ 가격 품질 검사 및 분할 조정 결과")\nprint("=" * 90)\nif not split_repair_log.empty:\n    display(split_repair_log)\nelse:\n    print("공식 분할일 부근에서 추가 보정이 필요한 3배 가격 불연속 없음")\n\nfor diagnostic_ticker in ("SOXX", "ITA"):\n    if diagnostic_ticker in prices.columns:\n        diagnostic_window = pd.DataFrame({\n            "Yahoo_Original": raw_prices_before_split_fix[diagnostic_ticker],\n            "Verified_Close": prices[diagnostic_ticker],\n        }).loc["2026-10-28":"2026-11-06"].dropna(how="all")\n        if not diagnostic_window.empty:\n            print(f"\\n[{diagnostic_ticker}] 분할 전후 가격 확인:")\n            display(diagnostic_window.round(4))\n\nif quarantined_tickers:\n    print("\\n[주의] 데이터 신뢰성 검증 실패 → 매수/매도 대상에서 제외:")\n    for ticker, reason in sorted(quarantined_tickers.items()):\n        print(f"  {ticker}: {reason}")\n\n# SPY, QQQ가 비정상이면 상대강도 / Regime / 성과 모두 신뢰할 수 없음\nfor benchmark_ticker in (BENCHMARK, REGIME_BENCHMARK):\n    if benchmark_ticker in quarantined_tickers:\n        raise RuntimeError(\n            f"기준지수 {benchmark_ticker} 가격 오류: "\n            + quarantined_tickers[benchmark_ticker]\n        )\n\n\nif (\n    BENCHMARK\n    not in prices.columns\n):\n\n    raise ValueError(\n        "SPY 다운로드 실패"\n    )\n\nif (\n    REGIME_BENCHMARK\n    not in prices.columns\n):\n\n    raise ValueError(\n        "QQQ 다운로드 실패"\n    )\n\n\ndates = (\n\n    prices[\n        BENCHMARK\n    ]\n\n    .dropna()\n\n    .index\n)\n\n\nprices = (\n\n    prices\n\n    .reindex(\n        dates\n    )\n\n    .ffill(\n        limit=3\n    )\n)\n\n\nsector_cols = [\n\n    ticker\n\n    for ticker\n    in industry_etfs\n\n    if (\n\n        ticker\n        != BENCHMARK\n\n        and\n\n        ticker not in quarantined_tickers\n\n        and\n\n        ticker\n        in prices.columns\n\n        and\n\n        prices[\n            ticker\n        ].notna().sum()\n        >= HIGH_LOOKBACK + 5\n    )\n]\n\n\nprint(\n    "\\n"\n    + "=" * 90\n)\n\nprint(\n    "다운로드 결과"\n)\n\nprint(\n    "=" * 90\n)\n\n\nprint(\n\n    f"데이터 기간: "\n    f"{dates.min().date()} "\n    f"~ "\n    f"{dates.max().date()}"\n)\n\n\nprint(\n\n    f"사용 업종 ETF 수: "\n    f"{len(sector_cols)}"\n)\n\n\nif failed_tickers:\n\n    print(\n        "다운로드 실패:",\n        failed_tickers\n    )\n\nprint("가격검증 제외 ETF 수:", len(quarantined_tickers))\nif not sector_cols:\n    raise RuntimeError("가격검증 통과 업종 ETF가 없습니다.")\n\n# ============================================================\n# 6. 공통 지표\n# ============================================================\n\nsector_prices = prices[\n    sector_cols\n]\n\n\nspy = prices[\n    BENCHMARK\n]\n\nqqq = prices[\n    REGIME_BENCHMARK\n]\n\n\nsector_returns = (\n\n    sector_prices\n\n    .pct_change(\n        fill_method=None\n    )\n)\n\n\nspy_returns = (\n\n    spy\n\n    .pct_change(\n        fill_method=None\n    )\n)\n\n\n# ------------------------------------------------------------\n# 6-1. 6개월 SPY 대비 RS\n# ------------------------------------------------------------\n\nrelative_ratio = (\n\n    sector_prices\n\n    .div(\n        spy,\n        axis=0\n    )\n)\n\n\nrelative_momentum = (\n\n    relative_ratio\n\n    / relative_ratio.shift(\n        RS_LOOKBACK\n    )\n\n    - 1\n)\n\n\n# ------------------------------------------------------------\n# 6-2. 52주 신고가\n# 오늘 제외, 직전 252거래일 종가 최고치\n# ------------------------------------------------------------\n\nprevious_52w_high = (\n\n    sector_prices\n\n    .shift(1)\n\n    .rolling(\n        HIGH_LOOKBACK,\n        min_periods=HIGH_LOOKBACK\n    )\n\n    .max()\n)\n\n\nbreakout_signal = (\n\n    sector_prices\n\n    > previous_52w_high\n)\n\n\n# ------------------------------------------------------------\n# 6-3. 매도 이동평균 (SELL_MA_DAYS)\n# ------------------------------------------------------------\n\nsell_ma = (\n\n    sector_prices\n\n    .rolling(\n        SELL_MA_DAYS,\n        min_periods=SELL_MA_DAYS\n    )\n\n    .mean()\n)\n\n\nbelow_sell_ma = (\n\n    sector_prices\n\n    < sell_ma\n)\n\n\n# ============================================================\n# 7. Rotation_B 지표\n# ============================================================\n\n# ------------------------------------------------------------\n# 7-1. 5D SPY 대비 RS\n# ------------------------------------------------------------\n\nrot_ret_5d = (\n\n    sector_prices\n\n    / sector_prices.shift(\n        ROT_RS_SHORT\n    )\n\n    - 1\n)\n\n\nrot_spy_ret_5d = (\n\n    spy\n\n    / spy.shift(\n        ROT_RS_SHORT\n    )\n\n    - 1\n)\n\n\nrot_rs_5d = (\n\n    rot_ret_5d\n\n    .sub(\n        rot_spy_ret_5d,\n        axis=0\n    )\n)\n\n\n# ------------------------------------------------------------\n# 7-2. 20D SPY 대비 RS\n# ------------------------------------------------------------\n\nrot_ret_20d = (\n\n    sector_prices\n\n    / sector_prices.shift(\n        ROT_RS_MEDIUM\n    )\n\n    - 1\n)\n\n\nrot_spy_ret_20d = (\n\n    spy\n\n    / spy.shift(\n        ROT_RS_MEDIUM\n    )\n\n    - 1\n)\n\n\nrot_rs_20d = (\n\n    rot_ret_20d\n\n    .sub(\n        rot_spy_ret_20d,\n        axis=0\n    )\n)\n\n\n# 현재 20D RS 순위\nrot_rs20_rank = (\n\n    rot_rs_20d\n\n    .rank(\n        axis=1,\n        ascending=False,\n        method="min"\n    )\n)\n\n\n# 10거래일 전 순위 - 현재 순위\n# 양수일수록 순위가 개선됨\nrot_rank_improve_10d = (\n\n    rot_rs20_rank.shift(\n        ROT_RANK_LOOKBACK\n    )\n\n    - rot_rs20_rank\n)\n\n\n# ------------------------------------------------------------\n# 7-3. 직전 20거래일 종가 최고치\n# ------------------------------------------------------------\n\nrot_prev_high_20 = (\n\n    sector_prices\n\n    .shift(1)\n\n    .rolling(\n        ROT_BREAKOUT,\n        min_periods=ROT_BREAKOUT\n    )\n\n    .max()\n)\n\n\nrot_breakout_20 = (\n\n    sector_prices\n\n    > rot_prev_high_20\n)\n\n\n# ------------------------------------------------------------\n# 7-4. Rotation_B 최종 신호\n# ------------------------------------------------------------\n\nrotation_b_signal = (\n\n    (\n        rot_rs_5d\n        > 0\n    )\n\n    &\n\n    (\n        rot_rank_improve_10d\n        >= ROT_RANK_IMPROVE\n    )\n\n    &\n\n    rot_breakout_20\n)\n\n\n# ============================================================\n# 8. 공통 안전 함수\n# ============================================================\n\ndef check_exposure(\n    weights,\n    date,\n    label\n):\n\n\n    exposure = float(\n        weights.sum()\n    )\n\n\n    if (\n        exposure\n        > 1.0 + 1e-8\n    ):\n\n        raise RuntimeError(\n\n            f"[{label}] "\n            f"투자비중 100% 초과 | "\n            f"{pd.Timestamp(date).date()} | "\n            f"{exposure:.4%}"\n        )\n\n\n    return exposure\n\n\ndef get_available_cash(\n    weights\n):\n\n\n    return max(\n\n        0.0,\n\n        1.0\n\n        - float(\n            weights.sum()\n        )\n    )\n\n\n# ============================================================\n# 9. 순수 52W FIXED 백테스트\n#\n# 이 Equity가 Rotation_B의 Weak Regime 기준이 됨.\n# ============================================================\n\ndef run_52w_fixed():\n\n\n    equity = pd.Series(\n        1.0,\n        index=dates,\n        dtype=float\n    )\n\n\n    weights = pd.Series(\n        0.0,\n        index=sector_cols,\n        dtype=float\n    )\n\n\n    turnover_series = pd.Series(\n        0.0,\n        index=dates,\n        dtype=float\n    )\n\n\n    trade_rows = []\n\n    daily_rows = []\n\n\n    first_signal_position = max(\n\n        RS_LOOKBACK,\n\n        HIGH_LOOKBACK,\n\n        SELL_MA_DAYS\n    )\n\n\n    for i in range(\n        1,\n        len(dates)\n    ):\n\n\n        date = dates[i]\n\n        signal_date = dates[\n            i - 1\n        ]\n\n\n        previous_equity = (\n            equity.iloc[\n                i - 1\n            ]\n        )\n\n\n        if (\n            i - 1\n            >= first_signal_position\n        ):\n\n\n            old_weights = (\n                weights.copy()\n            )\n\n\n            # ========================================================\n            # SELL\n            # ========================================================\n\n            holdings = (\n\n                weights[\n                    weights > EPS\n                ]\n\n                .index\n\n                .tolist()\n            )\n\n\n            sell_tickers = [\n\n                ticker\n\n                for ticker\n                in holdings\n\n                if bool(\n\n                    below_sell_ma.loc[\n                        signal_date,\n                        ticker\n                    ]\n                )\n            ]\n\n\n            for ticker in sell_tickers:\n\n\n                old_weight = float(\n                    weights.loc[\n                        ticker\n                    ]\n                )\n\n\n                weights.loc[\n                    ticker\n                ] = 0.0\n\n\n                trade_rows.append({\n\n                    "Signal_Date":\n                        signal_date,\n\n                    "Execution_Date":\n                        date,\n\n                    "Ticker":\n                        ticker,\n\n                    "Industry":\n                        industry_etfs.get(\n                            ticker,\n                            ""\n                        ),\n\n                    "Strategy":\n                        "52W",\n\n                    "Action":\n                        "SELL",\n\n                    "Reason":\n                        f"Close below MA{SELL_MA_DAYS}",\n\n                    "Trade_Weight":\n                        -old_weight,\n\n                    "RS_Rank":\n                        np.nan,\n                })\n\n\n            remaining = (\n\n                weights[\n                    weights > EPS\n                ]\n\n                .index\n\n                .tolist()\n            )\n\n\n            # ========================================================\n            # RS Top20\n            # ========================================================\n\n            rs_today = (\n\n                relative_momentum\n\n                .loc[\n                    signal_date\n                ]\n\n                .dropna()\n\n                .sort_values(\n                    ascending=False\n                )\n            )\n\n\n            rs_top = (\n\n                rs_today\n\n                .head(\n                    RS_TOP_N\n                )\n            )\n\n\n            rank_map = {\n\n                ticker:\n                    rank\n\n                for rank, ticker\n\n                in enumerate(\n                    rs_today.index,\n                    start=1\n                )\n            }\n\n\n            candidates = [\n\n                ticker\n\n                for ticker\n                in rs_top.index\n\n                if (\n\n                    ticker\n                    not in remaining\n\n                    and\n\n                    ticker\n                    not in sell_tickers\n\n                    and\n\n                    bool(\n\n                        breakout_signal.loc[\n                            signal_date,\n                            ticker\n                        ]\n                    )\n                )\n            ]\n\n\n            candidates = sorted(\n\n                candidates,\n\n                key=lambda ticker:\n\n                    rank_map.get(\n                        ticker,\n                        999\n                    )\n            )\n\n\n            used_groups = {\n\n                GROUP_MAP[\n                    ticker\n                ]\n\n                for ticker\n                in remaining\n            }\n\n\n            available_slots = max(\n\n                0,\n\n                MAX_HOLDINGS\n\n                - len(\n                    remaining\n                )\n            )\n\n\n            buys = []\n\n\n            for ticker in candidates:\n\n\n                if (\n                    len(\n                        buys\n                    )\n                    >= available_slots\n                ):\n\n                    break\n\n\n                group = (\n                    GROUP_MAP[\n                        ticker\n                    ]\n                )\n\n\n                if (\n\n                    USE_GROUP_LIMIT\n\n                    and\n\n                    group\n                    in used_groups\n                ):\n\n                    continue\n\n\n                # ====================================================\n                # ★ BUG FIX\n                # 남은 현금까지만 매수\n                # ====================================================\n\n                available_cash = (\n                    get_available_cash(\n                        weights\n                    )\n                )\n\n\n                buy_weight = min(\n\n                    MAX_WEIGHT_PER_ETF,\n\n                    available_cash\n                )\n\n\n                if (\n                    buy_weight\n                    <= EPS\n                ):\n\n                    break\n\n\n                weights.loc[\n                    ticker\n                ] = buy_weight\n\n\n                buys.append(\n                    ticker\n                )\n\n\n                used_groups.add(\n                    group\n                )\n\n\n                trade_rows.append({\n\n                    "Signal_Date":\n                        signal_date,\n\n                    "Execution_Date":\n                        date,\n\n                    "Ticker":\n                        ticker,\n\n                    "Industry":\n                        industry_etfs.get(\n                            ticker,\n                            ""\n                        ),\n\n                    "Strategy":\n                        "52W",\n\n                    "Action":\n                        "BUY",\n\n                    "Reason":\n                        "RS Top20 + 52W breakout",\n\n                    "Trade_Weight":\n                        buy_weight,\n\n                    "RS_Rank":\n                        rank_map.get(\n                            ticker,\n                            np.nan\n                        ),\n                })\n\n\n            check_exposure(\n                weights,\n                signal_date,\n                "52W FIXED after signal"\n            )\n\n\n            # ========================================================\n            # 거래비용\n            # ========================================================\n\n            turnover = (\n\n                weights\n\n                - old_weights\n\n            ).abs().sum()\n\n\n            if (\n                turnover\n                > 0\n            ):\n\n\n                previous_equity *= max(\n\n                    0.0,\n\n                    1.0\n\n                    - TRANSACTION_COST\n                    * turnover\n                )\n\n\n                turnover_series.loc[\n                    date\n                ] = turnover\n\n\n        # ============================================================\n        # 오늘 수익률\n        # ============================================================\n\n        day_returns = (\n\n            sector_returns\n\n            .loc[\n                date\n            ]\n\n            .reindex(\n                sector_cols\n            )\n\n            .fillna(\n                0.0\n            )\n        )\n\n\n        exposure = (\n            check_exposure(\n                weights,\n                date,\n                "52W FIXED before return"\n            )\n        )\n\n\n        cash_weight = max(\n\n            0.0,\n\n            1.0\n\n            - exposure\n        )\n\n\n        portfolio_multiple = (\n\n            cash_weight\n\n            +\n\n            (\n                weights\n\n                * (\n                    1\n                    + day_returns\n                )\n\n            ).sum()\n        )\n\n\n        equity.loc[\n            date\n        ] = (\n\n            previous_equity\n\n            * portfolio_multiple\n        )\n\n\n        # ============================================================\n        # 비중 Drift\n        # ============================================================\n\n        if (\n            portfolio_multiple\n            > 0\n        ):\n\n\n            weights = (\n\n                weights\n\n                * (\n                    1\n                    + day_returns\n                )\n\n                / portfolio_multiple\n            )\n\n\n        check_exposure(\n            weights,\n            date,\n            "52W FIXED after drift"\n        )\n\n\n        held = (\n\n            weights[\n                weights > EPS\n            ]\n\n            .sort_values(\n                ascending=False\n            )\n        )\n\n\n        daily_rows.append({\n\n            "Date":\n                date,\n\n            "Regime":\n                "52W",\n\n            "Holding_Count":\n                len(held),\n\n            "Invested_Exposure":\n                float(\n                    held.sum()\n                ),\n\n            "Cash_Exposure":\n                max(\n                    0.0,\n                    1.0\n                    - float(\n                        held.sum()\n                    )\n                ),\n\n            "Holdings":\n                " | ".join(\n\n                    f"{t}:{w:.1%}"\n\n                    for t, w\n                    in held.items()\n                ),\n        })\n\n\n    # ------------------------------------------------------------\n    # 최신일 신호를 Final_Weights에만 즉시 반영\n    # 과거 Equity에는 소급하지 않음\n    # ------------------------------------------------------------\n\n    live_date = dates[-1]\n\n    live_weights = (\n        weights.copy()\n    )\n\n\n    live_rows = []\n\n\n    # 최신 SELL\n    live_holdings = (\n\n        live_weights[\n            live_weights > EPS\n        ]\n\n        .index\n\n        .tolist()\n    )\n\n\n    live_sells = [\n\n        ticker\n\n        for ticker\n        in live_holdings\n\n        if bool(\n\n            below_sell_ma.loc[\n                live_date,\n                ticker\n            ]\n        )\n    ]\n\n\n    for ticker in live_sells:\n\n\n        old_weight = float(\n            live_weights.loc[\n                ticker\n            ]\n        )\n\n\n        live_weights.loc[\n            ticker\n        ] = 0.0\n\n\n        live_rows.append({\n\n            "Signal_Date":\n                live_date,\n\n            "Execution_Date":\n                live_date,\n\n            "Ticker":\n                ticker,\n\n            "Industry":\n                industry_etfs.get(\n                    ticker,\n                    ""\n                ),\n\n            "Strategy":\n                "52W",\n\n            "Action":\n                "SELL",\n\n            "Reason":\n                f"Close below MA{SELL_MA_DAYS} (latest/live)",\n\n            "Trade_Weight":\n                -old_weight,\n\n            "RS_Rank":\n                np.nan,\n        })\n\n\n    remaining = (\n\n        live_weights[\n            live_weights > EPS\n        ]\n\n        .index\n\n        .tolist()\n    )\n\n\n    rs_today = (\n\n        relative_momentum\n\n        .loc[\n            live_date\n        ]\n\n        .dropna()\n\n        .sort_values(\n            ascending=False\n        )\n    )\n\n\n    rs_top = (\n\n        rs_today\n\n        .head(\n            RS_TOP_N\n        )\n    )\n\n\n    rank_map = {\n\n        ticker:\n            rank\n\n        for rank, ticker\n\n        in enumerate(\n            rs_today.index,\n            start=1\n        )\n    }\n\n\n    candidates = [\n\n        ticker\n\n        for ticker\n        in rs_top.index\n\n        if (\n\n            ticker\n            not in remaining\n\n            and\n\n            ticker\n            not in live_sells\n\n            and\n\n            bool(\n\n                breakout_signal.loc[\n                    live_date,\n                    ticker\n                ]\n            )\n        )\n    ]\n\n\n    candidates = sorted(\n\n        candidates,\n\n        key=lambda ticker:\n\n            rank_map.get(\n                ticker,\n                999\n            )\n    )\n\n\n    used_groups = {\n\n        GROUP_MAP[\n            ticker\n        ]\n\n        for ticker\n        in remaining\n    }\n\n\n    slots = max(\n\n        0,\n\n        MAX_HOLDINGS\n\n        - len(\n            remaining\n        )\n    )\n\n\n    live_buys = []\n\n\n    for ticker in candidates:\n\n\n        if (\n            len(\n                live_buys\n            )\n            >= slots\n        ):\n\n            break\n\n\n        group = (\n            GROUP_MAP[\n                ticker\n            ]\n        )\n\n\n        if (\n\n            USE_GROUP_LIMIT\n\n            and\n\n            group\n            in used_groups\n        ):\n\n            continue\n\n\n        available_cash = (\n            get_available_cash(\n                live_weights\n            )\n        )\n\n\n        buy_weight = min(\n\n            MAX_WEIGHT_PER_ETF,\n\n            available_cash\n        )\n\n\n        if (\n            buy_weight\n            <= EPS\n        ):\n\n            break\n\n\n        live_weights.loc[\n            ticker\n        ] = buy_weight\n\n\n        live_buys.append(\n            ticker\n        )\n\n\n        used_groups.add(\n            group\n        )\n\n\n        live_rows.append({\n\n            "Signal_Date":\n                live_date,\n\n            "Execution_Date":\n                live_date,\n\n            "Ticker":\n                ticker,\n\n            "Industry":\n                industry_etfs.get(\n                    ticker,\n                    ""\n                ),\n\n            "Strategy":\n                "52W",\n\n            "Action":\n                "BUY",\n\n            "Reason":\n                "RS Top20 + 52W breakout (latest/live)",\n\n            "Trade_Weight":\n                buy_weight,\n\n            "RS_Rank":\n                rank_map.get(\n                    ticker,\n                    np.nan\n                ),\n        })\n\n\n    check_exposure(\n        live_weights,\n        live_date,\n        "52W FIXED live"\n    )\n\n\n    all_trades = pd.DataFrame(\n        trade_rows\n        + live_rows\n    )\n\n\n    return {\n\n        "Equity":\n            equity,\n\n        "Trades":\n            all_trades,\n\n        "Turnover":\n            turnover_series,\n\n        "Daily_Holdings":\n            pd.DataFrame(\n                daily_rows\n            ).set_index(\n                "Date"\n            ),\n\n        "Final_Weights":\n            live_weights.copy(),\n\n        "Live_Date":\n            live_date,\n\n        "Live_SELL":\n            live_sells,\n\n        "Live_BUY":\n            live_buys,\n    }\n\n\n# ============================================================\n# 10. 순수 52W FIXED 실행\n# ============================================================\n\nbaseline_result = (\n    run_52w_fixed()\n)\n\n\nbaseline_equity = (\n    baseline_result[\n        "Equity"\n    ]\n)\n\n\n# ============================================================\n# 11. Weak Regime 계산\n#\n# 기준은 반드시 "버그 수정된 52W FIXED" Equity\n# SPY와 QQQ 대비 최근 20거래일 초과수익이 모두 -1% 이하일 때만\n# WEAK_ROTATION으로 전환한다.\n# ============================================================\n\nbaseline_20d = (\n\n    baseline_equity\n\n    / baseline_equity.shift(\n        WEAK_LOOKBACK\n    )\n\n    - 1\n)\n\n\nspy_20d = (\n\n    spy\n\n    / spy.shift(\n        WEAK_LOOKBACK\n    )\n\n    - 1\n)\n\n\nqqq_20d = (\n\n    qqq\n\n    / qqq.shift(\n        WEAK_LOOKBACK\n    )\n\n    - 1\n)\n\n\nbaseline_excess_20d_spy = (\n\n    baseline_20d\n\n    - spy_20d\n)\n\n\nbaseline_excess_20d_qqq = (\n\n    baseline_20d\n\n    - qqq_20d\n)\n\n\n# 호환용 별칭: 기존 출력/분석에서 SPY 초과수익을 가리킴\nbaseline_excess_20d = baseline_excess_20d_spy\n\n\nweak_regime = (\n\n    (baseline_excess_20d_spy <= WEAK_THRESHOLD)\n\n    &\n\n    (baseline_excess_20d_qqq <= WEAK_THRESHOLD)\n)\n\n\n# ============================================================\n# 12. Rotation_B 후보 정렬\n# ============================================================\n\ndef sort_rotation_candidates(\n    signal_date,\n    candidates\n):\n\n\n    def key(ticker):\n\n\n        improve = (\n            rot_rank_improve_10d.loc[\n                signal_date,\n                ticker\n            ]\n        )\n\n\n        rs5 = (\n            rot_rs_5d.loc[\n                signal_date,\n                ticker\n            ]\n        )\n\n\n        rank_now = (\n            rot_rs20_rank.loc[\n                signal_date,\n                ticker\n            ]\n        )\n\n\n        improve = (\n\n            float(\n                improve\n            )\n\n            if pd.notna(\n                improve\n            )\n\n            else -999.0\n        )\n\n\n        rs5 = (\n\n            float(\n                rs5\n            )\n\n            if pd.notna(\n                rs5\n            )\n\n            else -999.0\n        )\n\n\n        rank_now = (\n\n            float(\n                rank_now\n            )\n\n            if pd.notna(\n                rank_now\n            )\n\n            else 999.0\n        )\n\n\n        return (\n\n            -improve,\n\n            -rs5,\n\n            rank_now\n        )\n\n\n    return sorted(\n        candidates,\n        key=key\n    )\n\n\n# ============================================================\n# 13. Regime / 신규매수 후보 함수\n# ============================================================\n\ndef get_regime(\n    signal_date\n):\n\n\n    excess_spy = (\n\n        baseline_excess_20d_spy.loc[\n            signal_date\n        ]\n    )\n\n\n    excess_qqq = (\n\n        baseline_excess_20d_qqq.loc[\n            signal_date\n        ]\n    )\n\n\n    is_weak = bool(\n\n        pd.notna(\n            excess_spy\n        )\n\n        and\n\n        pd.notna(\n            excess_qqq\n        )\n\n        and\n\n        excess_spy\n        <= WEAK_THRESHOLD\n\n        and\n\n        excess_qqq\n        <= WEAK_THRESHOLD\n    )\n\n\n    regime_name = (\n\n        "WEAK_ROTATION"\n\n        if is_weak\n\n        else "NORMAL_52W"\n    )\n\n\n    # 세 번째 반환값은 기존 코드 호환을 위해 SPY 초과수익 유지\n    return (\n        is_weak,\n        regime_name,\n        excess_spy\n    )\n\n\ndef get_final_candidates(\n    signal_date,\n    remaining,\n    sold_today=None\n):\n\n\n    sold_today = set(\n        sold_today\n        or []\n    )\n\n\n    is_weak, regime_name, excess = (\n        get_regime(\n            signal_date\n        )\n    )\n\n\n    # ========================================================\n    # NORMAL = 52W\n    # ========================================================\n\n    if (\n        not is_weak\n    ):\n\n\n        rs_today = (\n\n            relative_momentum\n\n            .loc[\n                signal_date\n            ]\n\n            .dropna()\n\n            .sort_values(\n                ascending=False\n            )\n        )\n\n\n        rs_top = (\n\n            rs_today\n\n            .head(\n                RS_TOP_N\n            )\n        )\n\n\n        rank_map = {\n\n            ticker:\n                rank\n\n            for rank, ticker\n\n            in enumerate(\n                rs_today.index,\n                start=1\n            )\n        }\n\n\n        candidates = [\n\n            ticker\n\n            for ticker\n            in rs_top.index\n\n            if (\n\n                ticker\n                not in remaining\n\n                and\n\n                ticker\n                not in sold_today\n\n                and\n\n                bool(\n\n                    breakout_signal.loc[\n                        signal_date,\n                        ticker\n                    ]\n                )\n            )\n        ]\n\n\n        candidates = sorted(\n\n            candidates,\n\n            key=lambda ticker:\n\n                rank_map.get(\n                    ticker,\n                    999\n                )\n        )\n\n\n        origin = (\n            "52W"\n        )\n\n\n    # ========================================================\n    # WEAK = Rotation_B\n    # ========================================================\n\n    else:\n\n\n        candidates = [\n\n            ticker\n\n            for ticker\n            in sector_cols\n\n            if (\n\n                ticker\n                not in remaining\n\n                and\n\n                ticker\n                not in sold_today\n\n                and\n\n                bool(\n\n                    rotation_b_signal.loc[\n                        signal_date,\n                        ticker\n                    ]\n                )\n            )\n        ]\n\n\n        candidates = (\n            sort_rotation_candidates(\n                signal_date,\n                candidates\n            )\n        )\n\n\n        origin = (\n            "ROTATION_B"\n        )\n\n\n    return (\n\n        candidates,\n\n        origin,\n\n        regime_name,\n\n        excess\n    )\n\n\n# ============================================================\n# 14. 한 날짜 신호 적용\n#\n# 52W / Rotation_B 동일하게 BUG FIX 적용\n# ============================================================\n\ndef apply_final_signal(\n    signal_date,\n    weights,\n    origins,\n    execution_date,\n    record_trades=True\n):\n\n\n    target = (\n        weights.copy()\n    )\n\n\n    origins = (\n        origins.copy()\n    )\n\n\n    rows = []\n\n\n    # ========================================================\n    # 14-1. SELL\n    # Regime과 무관하게 설정된 매도 이동평균 이탈\n    # ========================================================\n\n    holdings = (\n\n        target[\n            target > EPS\n        ]\n\n        .index\n\n        .tolist()\n    )\n\n\n    sell_tickers = [\n\n        ticker\n\n        for ticker\n        in holdings\n\n        if (\n\n            pd.notna(\n\n                sell_ma.loc[\n                    signal_date,\n                    ticker\n                ]\n            )\n\n            and\n\n            sector_prices.loc[\n                signal_date,\n                ticker\n            ]\n\n            <\n\n            sell_ma.loc[\n                signal_date,\n                ticker\n            ]\n        )\n    ]\n\n\n    for ticker in sell_tickers:\n\n\n        old_origin = (\n            origins.pop(\n                ticker,\n                ""\n            )\n        )\n\n\n        old_weight = float(\n            target.loc[\n                ticker\n            ]\n        )\n\n\n        target.loc[\n            ticker\n        ] = 0.0\n\n\n        if record_trades:\n\n\n            rows.append({\n\n                "Signal_Date":\n                    signal_date,\n\n                "Execution_Date":\n                    execution_date,\n\n                "Ticker":\n                    ticker,\n\n                "Industry":\n                    industry_etfs.get(\n                        ticker,\n                        ""\n                    ),\n\n                "Strategy":\n                    old_origin,\n\n                "Action":\n                    "SELL",\n\n                "Reason":\n                    f"Close below MA{SELL_MA_DAYS}",\n\n                "Trade_Weight":\n                    -old_weight,\n\n                "Regime":\n                    None,\n            })\n\n\n    remaining = (\n\n        target[\n            target > EPS\n        ]\n\n        .index\n\n        .tolist()\n    )\n\n\n    slots = max(\n\n        0,\n\n        MAX_HOLDINGS\n\n        - len(\n            remaining\n        )\n    )\n\n\n    # ========================================================\n    # 14-2. Regime에 따른 신규매수 후보\n    # ========================================================\n\n    (\n        candidates,\n        origin,\n        regime_name,\n        excess\n    ) = get_final_candidates(\n\n        signal_date,\n        remaining,\n        sell_tickers\n    )\n\n\n    used_groups = {\n\n        GROUP_MAP[\n            ticker\n        ]\n\n        for ticker\n        in remaining\n    }\n\n\n    buys = []\n\n\n    for ticker in candidates:\n\n\n        if (\n            len(\n                buys\n            )\n            >= slots\n        ):\n\n            break\n\n\n        group = (\n            GROUP_MAP[\n                ticker\n            ]\n        )\n\n\n        if (\n\n            USE_GROUP_LIMIT\n\n            and\n\n            group\n            in used_groups\n        ):\n\n            continue\n\n\n        # ====================================================\n        # ★ BUG FIX\n        # 52W든 Rotation_B든 무조건 남은 현금까지만 매수\n        # ====================================================\n\n        available_cash = (\n            get_available_cash(\n                target\n            )\n        )\n\n\n        buy_weight = min(\n\n            MAX_WEIGHT_PER_ETF,\n\n            available_cash\n        )\n\n\n        if (\n            buy_weight\n            <= EPS\n        ):\n\n            break\n\n\n        target.loc[\n            ticker\n        ] = buy_weight\n\n\n        origins[\n            ticker\n        ] = origin\n\n\n        buys.append(\n            ticker\n        )\n\n\n        used_groups.add(\n            group\n        )\n\n\n        if record_trades:\n\n\n            rows.append({\n\n                "Signal_Date":\n                    signal_date,\n\n                "Execution_Date":\n                    execution_date,\n\n                "Ticker":\n                    ticker,\n\n                "Industry":\n                    industry_etfs.get(\n                        ticker,\n                        ""\n                    ),\n\n                "Strategy":\n                    origin,\n\n                "Action":\n                    "BUY",\n\n                "Reason":\n\n                    (\n                        "RS Top20 + 52W breakout"\n\n                        if origin\n                        == "52W"\n\n                        else\n                        (\n                            "20D breakout + "\n                            "RS5>SPY + "\n                            "RS rank improve 10D >=10"\n                        )\n                    ),\n\n                "Trade_Weight":\n                    buy_weight,\n\n                "Regime":\n                    regime_name,\n            })\n\n\n    check_exposure(\n        target,\n        signal_date,\n        "FINAL after signal"\n    )\n\n\n    return (\n\n        target,\n\n        origins,\n\n        rows,\n\n        sell_tickers,\n\n        buys,\n\n        regime_name,\n\n        excess,\n\n        origin\n    )\n\n\n# ============================================================\n# 15. FINAL 52W + Rotation_B FIXED 백테스트\n# ============================================================\n\ndef run_final_rotation_fixed():\n\n\n    equity = pd.Series(\n        1.0,\n        index=dates,\n        dtype=float\n    )\n\n\n    weights = pd.Series(\n        0.0,\n        index=sector_cols,\n        dtype=float\n    )\n\n\n    turnover_series = pd.Series(\n        0.0,\n        index=dates,\n        dtype=float\n    )\n\n\n    origins = {}\n\n\n    trade_rows = []\n\n    daily_rows = []\n\n\n    first_signal_position = max(\n\n        HIGH_LOOKBACK,\n\n        RS_LOOKBACK,\n\n        SELL_MA_DAYS,\n\n        WEAK_LOOKBACK,\n\n        ROT_RS_MEDIUM\n        + ROT_RANK_LOOKBACK,\n\n        ROT_BREAKOUT\n    )\n\n\n    for i in range(\n        1,\n        len(dates)\n    ):\n\n\n        date = dates[i]\n\n        signal_date = dates[\n            i - 1\n        ]\n\n\n        previous_equity = (\n            equity.iloc[\n                i - 1\n            ]\n        )\n\n\n        regime_name = (\n            "WARMUP"\n        )\n\n\n        excess = (\n            np.nan\n        )\n\n\n        # ========================================================\n        # 신호 적용\n        # ========================================================\n\n        if (\n            i - 1\n            >= first_signal_position\n        ):\n\n\n            old_weights = (\n                weights.copy()\n            )\n\n\n            (\n                weights,\n                origins,\n                rows,\n                _,\n                _,\n                regime_name,\n                excess,\n                _\n            ) = apply_final_signal(\n\n                signal_date,\n                weights,\n                origins,\n                execution_date=date,\n                record_trades=True\n            )\n\n\n            trade_rows.extend(\n                rows\n            )\n\n\n            turnover = (\n\n                weights\n\n                - old_weights\n\n            ).abs().sum()\n\n\n            if (\n                turnover\n                > 0\n            ):\n\n\n                previous_equity *= max(\n\n                    0.0,\n\n                    1.0\n\n                    - TRANSACTION_COST\n                    * turnover\n                )\n\n\n                turnover_series.loc[\n                    date\n                ] = turnover\n\n\n        # ========================================================\n        # 오늘 수익률\n        # ========================================================\n\n        day_returns = (\n\n            sector_returns\n\n            .loc[\n                date\n            ]\n\n            .reindex(\n                sector_cols\n            )\n\n            .fillna(\n                0.0\n            )\n        )\n\n\n        exposure = (\n            check_exposure(\n                weights,\n                date,\n                "FINAL before return"\n            )\n        )\n\n\n        cash_weight = max(\n\n            0.0,\n\n            1.0\n\n            - exposure\n        )\n\n\n        portfolio_multiple = (\n\n            cash_weight\n\n            +\n\n            (\n                weights\n\n                * (\n                    1\n                    + day_returns\n                )\n\n            ).sum()\n        )\n\n\n        equity.loc[\n            date\n        ] = (\n\n            previous_equity\n\n            * portfolio_multiple\n        )\n\n\n        # ========================================================\n        # 비중 drift\n        # ========================================================\n\n        if (\n            portfolio_multiple\n            > 0\n        ):\n\n\n            weights = (\n\n                weights\n\n                * (\n                    1\n                    + day_returns\n                )\n\n                / portfolio_multiple\n            )\n\n\n        check_exposure(\n            weights,\n            date,\n            "FINAL after drift"\n        )\n\n\n        held = (\n\n            weights[\n                weights > EPS\n            ]\n\n            .sort_values(\n                ascending=False\n            )\n        )\n\n\n        # ========================================================\n        # ★ 날짜 정렬 FIX\n        # Regime은 전일(signal_date) 종가 신호로 결정되어 오늘(date) 포지션에 적용됨.\n        # 따라서 Regime과 함께 표시하는 20D 초과수익도 반드시 signal_date 기준으로 맞춘다.\n        # Date        = 포지션/수익률 적용일\n        # Signal_Date = Regime 판단에 실제 사용한 신호일\n        # ========================================================\n\n        daily_rows.append({\n\n            "Date":\n                date,\n\n            "Signal_Date":\n                signal_date,\n\n            "Regime":\n                regime_name,\n\n            "52W_20D_Excess_vs_SPY":\n                baseline_excess_20d_spy.loc[\n                    signal_date\n                ],\n\n            "52W_20D_Excess_vs_QQQ":\n                baseline_excess_20d_qqq.loc[\n                    signal_date\n                ],\n\n            "Holding_Count":\n                len(\n                    held\n                ),\n\n            "Invested_Exposure":\n                float(\n                    held.sum()\n                ),\n\n            "Cash_Exposure":\n                max(\n                    0.0,\n                    1.0\n                    - float(\n                        held.sum()\n                    )\n                ),\n\n            "Holdings":\n                " | ".join(\n\n                    f"{ticker}:{weight:.1%}"\n                    f"[{origins.get(ticker, \'\')}]"\n\n                    for ticker, weight\n\n                    in held.items()\n                ),\n        })\n\n\n    # ========================================================\n    # 최신일 신호 즉시 반영\n    # Equity에는 소급하지 않고 Final_Weights만 갱신\n    # ========================================================\n\n    live_date = dates[-1]\n\n\n    (\n        live_weights,\n        live_origins,\n        live_rows,\n        live_sells,\n        live_buys,\n        live_regime,\n        live_excess,\n        live_origin\n    ) = apply_final_signal(\n\n        live_date,\n        weights,\n        origins,\n        execution_date=live_date,\n        record_trades=True\n    )\n\n\n    # 중복 최신일 거래 방지\n    existing_keys = {\n\n        (\n            row.get(\n                "Signal_Date"\n            ),\n\n            row.get(\n                "Execution_Date"\n            ),\n\n            row.get(\n                "Ticker"\n            ),\n\n            row.get(\n                "Action"\n            )\n        )\n\n        for row\n        in trade_rows\n    }\n\n\n    for row in live_rows:\n\n\n        key = (\n\n            row.get(\n                "Signal_Date"\n            ),\n\n            row.get(\n                "Execution_Date"\n            ),\n\n            row.get(\n                "Ticker"\n            ),\n\n            row.get(\n                "Action"\n            )\n        )\n\n\n        if (\n            key\n            not in existing_keys\n        ):\n\n\n            trade_rows.append(\n                row\n            )\n\n\n            existing_keys.add(\n                key\n            )\n\n\n    check_exposure(\n        live_weights,\n        live_date,\n        "FINAL live"\n    )\n\n\n    return {\n\n        "Equity":\n            equity,\n\n        "Trades":\n            pd.DataFrame(\n                trade_rows\n            ),\n\n        "Turnover":\n            turnover_series,\n\n        "Daily_Holdings":\n            pd.DataFrame(\n                daily_rows\n            ).set_index(\n                "Date"\n            ),\n\n        "Final_Weights":\n            live_weights.copy(),\n\n        "Origins":\n            live_origins.copy(),\n\n        "Live_Date":\n            live_date,\n\n        "Live_Regime":\n            live_regime,\n\n        # 기존 키는 하위호환을 위해 SPY 기준으로 유지\n        "Live_Excess_20D":\n            live_excess,\n\n        "Live_Excess_20D_SPY":\n            baseline_excess_20d_spy.loc[\n                live_date\n            ],\n\n        "Live_Excess_20D_QQQ":\n            baseline_excess_20d_qqq.loc[\n                live_date\n            ],\n\n        "Live_SELL":\n            live_sells,\n\n        "Live_BUY":\n            live_buys,\n\n        "Live_Origin":\n            live_origin,\n    }\n\n\n# ============================================================\n# 16. FINAL 실행\n# ============================================================\n\nfinal_result = (\n    run_final_rotation_fixed()\n)\n\n\nfinal_equity = (\n    final_result[\n        "Equity"\n    ]\n)\n\n\n# ============================================================\n# 17. 동일 시작일 비교\n# ============================================================\n\nbaseline_trades = (\n    baseline_result[\n        "Trades"\n    ]\n)\n\n\nfinal_trades = (\n    final_result[\n        "Trades"\n    ]\n)\n\n\nhistorical_baseline_trades = (\n\n    baseline_trades[\n        pd.to_datetime(\n            baseline_trades[\n                "Execution_Date"\n            ]\n        )\n\n        < pd.Timestamp(\n            dates[-1]\n        )\n    ]\n)\n\n\nhistorical_final_trades = (\n\n    final_trades[\n        pd.to_datetime(\n            final_trades[\n                "Execution_Date"\n            ]\n        )\n\n        < pd.Timestamp(\n            dates[-1]\n        )\n    ]\n)\n\n\ncandidate_starts = []\n\n\nif (\n    not historical_baseline_trades.empty\n):\n\n    candidate_starts.append(\n\n        pd.Timestamp(\n\n            historical_baseline_trades[\n                "Execution_Date"\n            ].min()\n        )\n    )\n\n\nif (\n    not historical_final_trades.empty\n):\n\n    candidate_starts.append(\n\n        pd.Timestamp(\n\n            historical_final_trades[\n                "Execution_Date"\n            ].min()\n        )\n    )\n\n\nif not candidate_starts:\n\n    raise RuntimeError(\n        "비교 가능한 거래가 없습니다."\n    )\n\n\ncomparison_start = max(\n    candidate_starts\n)\n\n\ndef normalize_from(\n    curve,\n    start_date\n):\n\n\n    pos = (\n        curve.index.get_loc(\n            start_date\n        )\n    )\n\n\n    base = (\n\n        curve.iloc[\n            pos - 1\n        ]\n\n        if (\n            pos > 0\n        )\n\n        else curve.iloc[\n            pos\n        ]\n    )\n\n\n    return (\n\n        curve.loc[\n            start_date:\n        ]\n\n        / base\n    )\n\n\nbaseline_live = (\n    normalize_from(\n        baseline_equity,\n        comparison_start\n    )\n)\n\n\nfinal_live = (\n    normalize_from(\n        final_equity,\n        comparison_start\n    )\n)\n\n\nspy_full = (\n\n    1\n\n    + spy_returns.fillna(\n        0.0\n    )\n\n).cumprod()\n\n\nspy_live = (\n    normalize_from(\n        spy_full,\n        comparison_start\n    )\n)\n\n\n# ============================================================\n# 18. 성과 계산\n# ============================================================\n\ndef calc_stats(\n    curve\n):\n\n\n    curve = (\n        curve\n        .dropna()\n    )\n\n\n    returns = (\n\n        curve\n\n        .pct_change()\n\n        .dropna()\n    )\n\n\n    years = (\n\n        (\n            curve.index[-1]\n\n            - curve.index[0]\n        ).days\n\n        / 365.25\n    )\n\n\n    cagr = (\n\n        curve.iloc[-1]\n\n        / curve.iloc[0]\n\n    ) ** (\n\n        1 / years\n\n    ) - 1\n\n\n    drawdown = (\n\n        curve\n\n        / curve.cummax()\n\n        - 1\n    )\n\n\n    mdd = (\n        drawdown.min()\n    )\n\n\n    sharpe = (\n\n        np.sqrt(\n            252\n        )\n\n        * returns.mean()\n\n        / returns.std()\n\n        if (\n            returns.std()\n            > 0\n        )\n\n        else np.nan\n    )\n\n\n    downside = (\n\n        returns[\n            returns < 0\n        ].std()\n    )\n\n\n    sortino = (\n\n        np.sqrt(\n            252\n        )\n\n        * returns.mean()\n\n        / downside\n\n        if (\n\n            pd.notna(\n                downside\n            )\n\n            and\n\n            downside > 0\n        )\n\n        else np.nan\n    )\n\n\n    calmar = (\n\n        cagr\n\n        / abs(\n            mdd\n        )\n\n        if (\n            mdd < 0\n        )\n\n        else np.nan\n    )\n\n\n    return {\n\n        "CAGR":\n            cagr,\n\n        "MDD":\n            mdd,\n\n        "Sharpe":\n            sharpe,\n\n        "Sortino":\n            sortino,\n\n        "Calmar":\n            calmar,\n\n        "Ending_Multiple":\n            curve.iloc[-1]\n\n            / curve.iloc[0],\n    }\n\n\nsummary = pd.DataFrame([\n\n    {\n        "Strategy":\n            "52W FIXED",\n\n        **calc_stats(\n            baseline_live\n        )\n    },\n\n    {\n        "Strategy":\n            "52W + Rotation_B FIXED",\n\n        **calc_stats(\n            final_live\n        )\n    },\n\n    {\n        "Strategy":\n            "SPY Buy & Hold",\n\n        **calc_stats(\n            spy_live\n        )\n    },\n])\n\n\nprint(\n    "\\n"\n    + "=" * 120\n)\n\nprint(\n    "★ BUG FIX 후 전략 성과 비교"\n)\n\nprint(\n    f"공통 비교 시작일: "\n    f"{comparison_start.date()}"\n)\n\nprint(\n    "=" * 120\n)\n\n\ndisplay(\n\n    summary.style.format({\n\n        "CAGR":\n            "{:.2%}",\n\n        "MDD":\n            "{:.2%}",\n\n        "Sharpe":\n            "{:.2f}",\n\n        "Sortino":\n            "{:.2f}",\n\n        "Calmar":\n            "{:.2f}",\n\n        "Ending_Multiple":\n            "{:.2f}x",\n    })\n)\n\n\n# ============================================================\n# 19. 연도별 수익률\n# ============================================================\n\ndef yearly_return(\n    curve\n):\n\n\n    returns = (\n\n        curve\n\n        .pct_change()\n\n        .fillna(\n            0.0\n        )\n    )\n\n\n    return (\n\n        (\n            1\n            + returns\n        )\n\n        .groupby(\n            returns.index.year\n        )\n\n        .prod()\n\n        - 1\n    )\n\n\nyearly = pd.concat(\n\n    [\n\n        yearly_return(\n            baseline_live\n        ),\n\n        yearly_return(\n            final_live\n        ),\n\n        yearly_return(\n            spy_live\n        ),\n    ],\n\n    axis=1\n)\n\n\nyearly.columns = [\n\n    "52W_FIXED",\n\n    "52W_ROTATION_B_FIXED",\n\n    "SPY"\n]\n\n\nprint(\n    "\\n연도별 수익률"\n)\n\n\ndisplay(\n\n    yearly.style.format(\n        "{:.2%}"\n    )\n)\n\n\n# ============================================================\n# 20. Exposure Audit\n# ============================================================\n\ndef exposure_audit(\n    name,\n    daily_df\n):\n\n\n    if (\n        daily_df.empty\n    ):\n\n        return\n\n\n    max_exposure = float(\n\n        daily_df[\n            "Invested_Exposure"\n        ].max()\n    )\n\n\n    min_cash = float(\n\n        daily_df[\n            "Cash_Exposure"\n        ].min()\n    )\n\n\n    over_count = int(\n\n        (\n            daily_df[\n                "Invested_Exposure"\n            ]\n\n            > 1.0 + 1e-8\n        ).sum()\n    )\n\n\n    print(\n        f"\\n[{name}]"\n    )\n\n\n    print(\n        f"최대 투자비중 : "\n        f"{max_exposure:.4%}"\n    )\n\n\n    print(\n        f"최소 현금비중 : "\n        f"{min_cash:.4%}"\n    )\n\n\n    print(\n        f"100% 초과 일수 : "\n        f"{over_count}일"\n    )\n\n\n    if (\n        over_count\n        == 0\n    ):\n\n        print(\n            "✅ 정상"\n        )\n\n    else:\n\n        print(\n            "❌ 오류"\n        )\n\n\nprint(\n    "\\n"\n    + "=" * 120\n)\n\nprint(\n    "★ EXPOSURE BUG AUDIT"\n)\n\nprint(\n    "=" * 120\n)\n\n\nexposure_audit(\n\n    "52W FIXED",\n\n    baseline_result[\n        "Daily_Holdings"\n    ].loc[\n        comparison_start:\n    ]\n)\n\n\nexposure_audit(\n\n    "52W + Rotation_B FIXED",\n\n    final_result[\n        "Daily_Holdings"\n    ].loc[\n        comparison_start:\n    ]\n)\n\n\n# ============================================================\n# 21. Rotation_B Regime 비중\n# ============================================================\n\nregime_df = (\n\n    final_result[\n        "Daily_Holdings"\n    ]\n\n    .loc[\n        comparison_start:\n    ]\n)\n\n\nregime_counts = (\n\n    regime_df[\n        "Regime"\n    ]\n\n    .value_counts()\n\n    .rename(\n        "Days"\n    )\n\n    .to_frame()\n)\n\n\nregime_counts[\n    "Pct"\n] = (\n\n    regime_counts[\n        "Days"\n    ]\n\n    / regime_counts[\n        "Days"\n    ].sum()\n)\n\n\nprint(\n    "\\n"\n    + "=" * 120\n)\n\nprint(\n    "Rotation_B Regime 비중"\n)\n\nprint(\n    "=" * 120\n)\n\n\ndisplay(\n\n    regime_counts.style.format({\n\n        "Pct":\n            "{:.2%}"\n    })\n)\n\n\n# ============================================================\n# 22. 현재 FINAL Regime\n# ============================================================\n\nprint(\n    "\\n"\n    + "=" * 120\n)\n\nprint(\n    "★ 현재 FINAL Regime"\n)\n\nprint(\n    "=" * 120\n)\n\n\nprint(\n    "Yahoo 최신 기준일 :",\n    final_result[\n        "Live_Date"\n    ].date()\n)\n\n\nprint(\n\n    "52W 최근 20일 SPY 대비 초과수익 :",\n\n    (\n        f"{final_result[\'Live_Excess_20D_SPY\']:+.2%}"\n\n        if pd.notna(\n            final_result[\n                "Live_Excess_20D_SPY"\n            ]\n        )\n\n        else "NaN"\n    )\n)\n\n\nprint(\n\n    "52W 최근 20일 QQQ 대비 초과수익 :",\n\n    (\n        f"{final_result[\'Live_Excess_20D_QQQ\']:+.2%}"\n\n        if pd.notna(\n            final_result[\n                "Live_Excess_20D_QQQ"\n            ]\n        )\n\n        else "NaN"\n    )\n)\n\n\nprint(\n    "Weak 조건 : SPY와 QQQ 대비 초과수익이 모두 "\n    f"{WEAK_THRESHOLD:.1%} 이하일 때만 WEAK_ROTATION"\n)\n\n\nprint(\n\n    "현재 Regime :",\n\n    final_result[\n        "Live_Regime"\n    ]\n)\n\n\nprint(\n\n    "현재 신규매수 방식 :",\n\n    final_result[\n        "Live_Origin"\n    ]\n)\n\n\nprint(\n\n    "SELL TODAY :",\n\n    (\n        ", ".join(\n            final_result[\n                "Live_SELL"\n            ]\n        )\n\n        if final_result[\n            "Live_SELL"\n        ]\n\n        else "없음"\n    )\n)\n\n\nprint(\n\n    "BUY TODAY :",\n\n    (\n        ", ".join(\n            final_result[\n                "Live_BUY"\n            ]\n        )\n\n        if final_result[\n            "Live_BUY"\n        ]\n\n        else "없음"\n    )\n)\n\n\n# ============================================================\n# 23. 현재 FINAL 포트\n# ============================================================\n\nfinal_weights = (\n\n    final_result[\n        "Final_Weights"\n    ]\n\n    .loc[\n        lambda x:\n            x > EPS\n    ]\n\n    .sort_values(\n        ascending=False\n    )\n)\n\n\norigins = (\n    final_result[\n        "Origins"\n    ]\n)\n\n\ncurrent_rows = []\n\n\nfor ticker, weight in final_weights.items():\n\n\n    current_rows.append({\n\n        "Ticker":\n            ticker,\n\n        "Industry":\n            industry_etfs.get(\n                ticker,\n                ""\n            ),\n\n        "Origin":\n            origins.get(\n                ticker,\n                ""\n            ),\n\n        "Weight":\n            weight,\n    })\n\n\ncurrent_df = pd.DataFrame(\n    current_rows\n)\n\n\nprint(\n    "\\n"\n    + "=" * 120\n)\n\nprint(\n    "★ 현재 FINAL 포트폴리오"\n)\n\nprint(\n    "=" * 120\n)\n\n\nif (\n    current_df.empty\n):\n\n    print(\n        "보유종목 없음"\n    )\n\nelse:\n\n    display(\n\n        current_df.style.format({\n\n            "Weight":\n                "{:.2%}"\n        })\n    )\n\n\nprint(\n\n    "투자비중 :",\n\n    f"{final_weights.sum():.2%}"\n)\n\n\nprint(\n\n    "현금비중 :",\n\n    f"{max(0.0, 1.0-final_weights.sum()):.2%}"\n)\n\n\nprint(\n    "※ Origin은 해당 종목의 최초 매수 방식입니다. "\n    "현재 Regime이 바뀌어도 기존 보유종목은 MA 이탈 전까지 유지됩니다."\n)\n\n\n# ============================================================\n# 24. 최근 거래 비교\n# ============================================================\n\nprint(\n    "\\n"\n    + "=" * 120\n)\n\nprint(\n    "최근 거래 - 52W FIXED"\n)\n\nprint(\n    "=" * 120\n)\n\n\ndisplay(\n\n    baseline_result[\n        "Trades"\n    ]\n\n    .tail(\n        30\n    )\n)\n\n\nprint(\n    "\\n"\n    + "=" * 120\n)\n\nprint(\n    "최근 거래 - 52W + Rotation_B FIXED"\n)\n\nprint(\n    "=" * 120\n)\n\n\ndisplay(\n\n    final_result[\n        "Trades"\n    ]\n\n    .tail(\n        40\n    )\n)\n\n\n# ============================================================\n# 25. 최근 FINAL 보유현황\n# ============================================================\n\nprint(\n    "\\n"\n    + "=" * 120\n)\n\nprint(\n    "최근 30거래일 FINAL 포지션 (Date=적용일 / Signal_Date=Regime 판단일)"\n)\n\nprint(\n    "=" * 120\n)\n\n\ndisplay(\n\n    final_result[\n        "Daily_Holdings"\n    ]\n\n    .loc[\n        comparison_start:\n    ]\n\n    .tail(\n        30\n    )\n\n    .style.format({\n\n        "52W_20D_Excess_vs_SPY":\n            "{:+.2%}",\n\n        "52W_20D_Excess_vs_QQQ":\n            "{:+.2%}",\n\n        "Invested_Exposure":\n            "{:.2%}",\n\n        "Cash_Exposure":\n            "{:.2%}",\n    })\n)\n\n\n# ============================================================\n# 26. Equity Curve\n# ============================================================\n\nplt.figure(\n    figsize=(\n        15,\n        7\n    )\n)\n\n\nplt.plot(\n\n    baseline_live.index,\n\n    baseline_live,\n\n    label="52W FIXED"\n)\n\n\nplt.plot(\n\n    final_live.index,\n\n    final_live,\n\n    label="52W + Rotation_B FIXED"\n)\n\n\nplt.plot(\n\n    spy_live.index,\n\n    spy_live,\n\n    label="SPY"\n)\n\n\nplt.title(\n    "52W Fixed vs Rotation_B Fixed"\n)\n\n\nplt.ylabel(\n    "Growth of $1"\n)\n\n\nplt.grid(\n    alpha=0.3\n)\n\n\nplt.legend()\n\n\nplt.show()\n\n\n# ============================================================\n# 27. Drawdown 비교\n# ============================================================\n\nbaseline_dd = (\n\n    baseline_live\n\n    / baseline_live.cummax()\n\n    - 1\n)\n\n\nfinal_dd = (\n\n    final_live\n\n    / final_live.cummax()\n\n    - 1\n)\n\n\nspy_dd = (\n\n    spy_live\n\n    / spy_live.cummax()\n\n    - 1\n)\n\n\nplt.figure(\n    figsize=(\n        15,\n        6\n    )\n)\n\n\nplt.plot(\n\n    baseline_dd.index,\n\n    baseline_dd,\n\n    label="52W FIXED"\n)\n\n\nplt.plot(\n\n    final_dd.index,\n\n    final_dd,\n\n    label="52W + Rotation_B FIXED"\n)\n\n\nplt.plot(\n\n    spy_dd.index,\n\n    spy_dd,\n\n    label="SPY"\n)\n\n\nplt.title(\n    "Drawdown Comparison"\n)\n\n\nplt.ylabel(\n    "Drawdown"\n)\n\n\nplt.grid(\n    alpha=0.3\n)\n\n\nplt.legend()\n\n\nplt.show()\n\n\nprint(\n    "\\n=== FINISHED ==="\n)\n'
def run_liquidity(): return run_source(LIQ_SRC)
def run_fg():
    """미국 F&G는 S&P500/NASDAQ 통합 F&G 차트 2개만 저장한다."""
    ok, _ns, txt, _shown, figs = run_source(FG_SRC)
    selected = []
    for fig in figs:
        try:
            titles = []
            for ax in getattr(fig, "axes", []):
                try:
                    titles.append(str(ax.get_title()))
                except Exception:
                    pass
            title_text = " ".join(titles).lower()
            if "fear & greed index + ema20 + oscillator" not in title_text:
                plt.close(fig)
                continue
            marker = _figure_png_marker(fig, dpi=105)
            if marker is not None:
                selected.append(marker)
            plt.close(fig)
        except Exception:
            try:
                plt.close(fig)
            except Exception:
                pass
    # 정상 계산이면 화면/저장에 필요 없는 print·display는 버린다.
    return ok, {}, (txt[-12000:] if not ok else ""), [], selected

def run_rotation(): return run_source(ROT_SRC)

@st.cache_data(ttl=3600,show_spinner=False)
def trend_backtest():
    tickers=["QQQ","SOXX","QLD","PSQ","GLD","SPMO","TIP"]
    today=datetime.today()
    first=today.replace(day=1)
    last_complete=first-timedelta(days=1)
    raw=yf.download(tickers,start="2010-01-01",end=last_complete.strftime("%Y-%m-%d"),
                    interval="1mo",auto_adjust=False,progress=False)
    p=raw["Close"].dropna(how="all")
    if isinstance(p.columns,pd.MultiIndex): p.columns=p.columns.droplevel(0)
    q=p["QQQ"].dropna(); tip=p["TIP"].dropna()
    qma=q.rolling(6).mean(); tma=tip.rolling(6).mean()
    up=(q>qma)&(tip>tma)
    d=up.dropna().index[-1]; is_up=bool(up.loc[d])
    alloc="QQQ 60% · QLD 15% · SOXX 25%" if is_up else "SPMO 50% · PSQ 50%"
    mr=p.pct_change().dropna()
    sig=up.shift(1).dropna()
    w=pd.DataFrame(0.0,index=mr.index,columns=mr.columns)
    for date in w.index:
        if date not in sig.index: continue
        if bool(sig.loc[date]):
            for t,x in [("QQQ",.60),("QLD",.15),("SOXX",.25)]:
                if t in w.columns:w.loc[date,t]=x
        else:
            for t,x in [("SPMO",.50),("PSQ",.50)]:
                if t in w.columns:w.loc[date,t]=x
    shifted=w.shift(1).dropna()
    pr=(shifted*mr).sum(axis=1)
    cum=(1+pr).cumprod()
    years=len(cum)/12
    cagr=float(cum.iloc[-1]**(1/years)-1)
    dd=cum/cum.cummax()-1; mdd=float(dd.min())
    qret=mr["QQQ"].reindex(cum.index).fillna(0)
    qcum=(1+qret).cumprod()
    return d,is_up,alloc,float(q.loc[d]),float(qma.loc[d]),float(tip.loc[d]),float(tma.loc[d]),cum,qcum,cagr,mdd


KR_SECTOR_SRC='# -*- coding: utf-8 -*-\n# ============================================================\n# ETF/섹터 분석 코드\n# - 6개월 Mansfield RS\n# - 6개월 변동성 조정 모멘텀\n# - 6개월 Sortino / ETR Comfort\n# - 업종 쏠림지수\n# - 최종 그래프: Sortino 10주선(50일선) 이상 섹터만\n#   30일 이격도 + 과거 247거래일 97% 초과 이격도 비교\n# ============================================================\n\n# ----------------------------\n# 1. 라이브러리 임포트\n# ----------------------------\nimport pandas as pd\nimport numpy as np\n\nimport io\n\nimport matplotlib.pyplot as plt\nimport matplotlib.ticker as mticker\nimport logging\n\n# Matplotlib 한글 폰트 경고 숨김: 그래프는 영문/숫자 중심으로 표기\nlogging.getLogger(\'matplotlib.font_manager\').setLevel(logging.ERROR)\nplt.rcParams[\'axes.unicode_minus\'] = False\n\n# ------------------------------------------------------------\n# 참고\n# 그래프에서 한글 폰트가 깨질 수 있으므로,\n# 최종 그래프의 제목/범례는 영어로 표시합니다.\n# 한글 설명은 DataFrame 표로 표시하므로 깨지지 않습니다.\n# ------------------------------------------------------------\n\n# ----------------------------\n# 2. 엑셀 업로드 및 불러오기\n# ----------------------------\ndf = pd.read_excel(io.BytesIO(EXCEL_BYTES), sheet_name="데이터")\n\n# ----------------------------\n# 3. 데이터 전처리\n# ----------------------------\ndf = df.dropna(subset=[\'DATE\'])\ndf[\'DATE\'] = pd.to_datetime(df[\'DATE\'])\ndf.set_index(\'DATE\', inplace=True)\n\nkospi = df[\'코스피\'].dropna()\netf_data = df.drop(columns=[\'코스피\'])\n\n# ----------------------------\n# 4. Mansfield RS 계산 함수\n# ----------------------------\ndef compute_mansfield_rs(etf, benchmark, ma_period=52):\n    """\n    etf와 benchmark(코스피)의 비율(relative)을 ma_period 이동평균으로 나눈 편차(%)를 Mansfield RS로 계산\n    Note: 일간 데이터 기준 ma_period=52면 52일 이동평균\n    """\n    relative = etf / benchmark\n    ma = relative.rolling(window=ma_period, min_periods=ma_period).mean()\n    rs = ((relative / ma) - 1) * 100\n    return rs\n\n\ndef normalize_to_100_scale(x, scale=12):\n    """\n    Mansfield RS(%)를 0~100 스케일로 변환 (시그모이드)\n    scale이 작을수록 민감도 증가\n    """\n    return 100 * (1 / (1 + np.exp(-x / scale)))\n\n# ----------------------------\n# 5. RS 계산 실행 (6개월 = 126거래일)\n# ----------------------------\nRS_WINDOWS = [126]\n\nmansfield_rows = []\n\nfor column in etf_data.columns:\n    series = etf_data[column].dropna()\n    common_idx = series.index.intersection(kospi.index)\n    etf_series = series.loc[common_idx]\n    kospi_series = kospi.loc[common_idx]\n\n    if len(etf_series) < min(RS_WINDOWS):\n        continue\n\n    latest = {}\n\n    for win in RS_WINDOWS:\n        if len(etf_series) >= win:\n            rs_series = compute_mansfield_rs(etf_series, kospi_series, ma_period=win).dropna()\n            if not rs_series.empty:\n                raw = float(rs_series.iloc[-1])\n                latest[f"RS_{win}d"] = round(raw, 2)\n                latest[f"Norm_RS_{win}d"] = round(normalize_to_100_scale(raw), 2)\n\n    raw_keys = [k for k in latest.keys() if k.startswith("RS_") and k.endswith("d")]\n    if len(raw_keys) == 0:\n        continue\n\n    raw_values = [latest[k] for k in raw_keys]\n    rs_avg = round(sum(raw_values) / len(raw_values), 2)\n    norm_rs_avg = round(normalize_to_100_scale(rs_avg), 2)\n\n    row = {\n        "ETF": column,\n        "RS_126d": np.nan,\n        "Norm_RS_126d": np.nan,\n        "RS_avg": rs_avg,\n        "Norm_RS_avg": norm_rs_avg,\n    }\n\n    for win in RS_WINDOWS:\n        if f"RS_{win}d" in latest:\n            row[f"RS_{win}d"] = latest[f"RS_{win}d"]\n            row[f"Norm_RS_{win}d"] = latest[f"Norm_RS_{win}d"]\n\n    mansfield_rows.append(row)\n\nmansfield_df = pd.DataFrame(mansfield_rows).sort_values(by="Norm_RS_avg", ascending=False)\n\n# ----------------------------\n# 6. 변동성 조정 모멘텀 계산 함수\n# ----------------------------\ndef calculate_risk_adjusted_momentum(data, last_n_days=10, ma_filter_days=None, top_n=20):\n    """\n    최근 6개월(126거래일) 누적수익률을\n    같은 기간의 일간수익률 표준편차로 나눈 6개월 위험조정 모멘텀 점수.\n\n    score = 6개월 누적수익률 / 6개월 일간수익률 표준편차\n\n    ma_filter_days가 주어지면 해당 이동평균 하회 종목 제외.\n    """\n    daily_top = {}\n    trading_days = data.dropna(how=\'all\').index[-last_n_days:]\n\n    for day in trading_days:\n        if day not in data.index:\n            continue\n\n        end_idx = data.index.get_indexer_for([day])[0]\n        start_6m = max(0, end_idx - 125)\n        window_6m = data.iloc[start_6m:end_idx + 1]\n\n        # 6개월 누적수익률\n        returns_6m = (\n            window_6m.iloc[-1] / window_6m.iloc[0] - 1\n        )\n\n        # 6개월 일간수익률 변동성\n        daily_returns_6m = window_6m.pct_change(fill_method=None)\n        vol_6m = daily_returns_6m.std(skipna=True)\n\n        valid = (\n            returns_6m.notna()\n            & vol_6m.notna()\n            & (vol_6m > 0)\n        )\n\n        if ma_filter_days is not None:\n            ma_ok = []\n            for col in data.columns:\n                series = data[col].iloc[:end_idx + 1].dropna()\n                if len(series) < ma_filter_days:\n                    ma_ok.append(False)\n                else:\n                    ma_value = series.rolling(\n                        window=ma_filter_days\n                    ).mean().iloc[-1]\n                    price_value = series.iloc[-1]\n                    ma_ok.append(price_value >= ma_value)\n\n            ma_ok = pd.Series(ma_ok, index=data.columns)\n            valid &= ma_ok\n\n        risk_adj = (\n            returns_6m[valid] / vol_6m[valid]\n        )\n\n        top_list = (\n            risk_adj\n            .sort_values(ascending=False)\n            .head(top_n)\n            .index\n            .tolist()\n        )\n\n        while len(top_list) < top_n:\n            top_list.append(None)\n\n        daily_top[day] = top_list\n\n    df_top = pd.DataFrame.from_dict(\n        daily_top,\n        orient="index",\n        columns=[f"Top {i+1}" for i in range(top_n)]\n    )\n    df_top.index.name = "Date"\n    return df_top\n\n# ============================================================\n# 7. Sortino / ETR Comfort 계산 함수\n# ============================================================\ndef _mdd_from_returns(ret: pd.Series) -> float:\n    cum = (1 + ret.fillna(0)).cumprod()\n    peak = cum.cummax()\n    dd = (cum - peak) / peak\n    return float(dd.min())\n\n\ndef _sortino_from_returns(ret: pd.Series, mar: float = 0.0, periods_per_year: int = 252) -> float:\n    ret = ret.dropna()\n    if len(ret) < 5:\n        return np.nan\n\n    mar_daily = (1 + mar) ** (1 / periods_per_year) - 1\n    excess = ret - mar_daily\n    downside = excess[excess < 0]\n\n    if len(downside) < 5:\n        return np.nan\n\n    downside_dev = downside.std(ddof=1) * np.sqrt(periods_per_year)\n    if downside_dev == 0 or np.isnan(downside_dev):\n        return np.nan\n\n    annual_excess = excess.mean() * periods_per_year\n    return float(annual_excess / downside_dev)\n\n\ndef _cagr_from_prices_window(prices: pd.Series, periods_per_year: int = 252) -> float:\n    prices = prices.dropna()\n    if len(prices) < 2:\n        return np.nan\n\n    n = len(prices)\n    return float((prices.iloc[-1] / prices.iloc[0]) ** (periods_per_year / (n - 1)) - 1)\n\n\ndef _etr_comfort_from_prices_window(prices: pd.Series, periods_per_year: int = 252) -> float:\n    prices = prices.dropna()\n    if len(prices) < 60:\n        return np.nan\n\n    ret = prices.pct_change(fill_method=None).dropna()\n    if len(ret) < 5:\n        return np.nan\n\n    cagr = _cagr_from_prices_window(prices, periods_per_year=periods_per_year)\n    vol = float(ret.std(ddof=1) * np.sqrt(periods_per_year))\n    mdd = _mdd_from_returns(ret)\n    denom = abs(mdd) * vol\n\n    if denom == 0 or np.isnan(denom) or np.isnan(cagr):\n        return np.nan\n\n    return float(cagr / denom)\n\n\ndef _ma_ok_mask(close_df: pd.DataFrame, end_idx: int, ma_days: int) -> pd.Series:\n    ok = {}\n    for col in close_df.columns:\n        s = close_df[col].iloc[:end_idx + 1].dropna()\n        if len(s) < ma_days:\n            ok[col] = False\n        else:\n            ma = s.rolling(ma_days).mean().iloc[-1]\n            ok[col] = bool(s.iloc[-1] >= ma)\n    return pd.Series(ok)\n\n\ndef rank_sortino_or_etr_like_momentum(\n    data: pd.DataFrame,\n    metric: str = "sortino",\n    last_n_days: int = 10,\n    ma_filter_days: int = 10,\n    top_n: int = 20,\n    mar: float = 0.0,\n    periods_per_year: int = 252,\n    period_6m: int = 126,\n) -> pd.DataFrame:\n    """\n    최근 6개월(126거래일)만 사용해 Sortino 또는 ETR Comfort 순위를 계산합니다.\n    """\n\n    daily_top = {}\n    trading_days = data.dropna(how="all").index[-last_n_days:]\n\n    for day in trading_days:\n        end_idx = data.index.get_indexer_for([day])[0]\n        ok = _ma_ok_mask(\n            data,\n            end_idx=end_idx,\n            ma_days=ma_filter_days\n        )\n\n        scores = {}\n\n        for col in data.columns:\n            if not ok.get(col, False):\n                continue\n\n            start_idx = max(\n                0,\n                end_idx - (period_6m - 1)\n            )\n\n            w_prices = (\n                data[col]\n                .iloc[start_idx:end_idx + 1]\n                .dropna()\n            )\n\n            if len(w_prices) < max(\n                20,\n                int(period_6m * 0.8)\n            ):\n                continue\n\n            if metric == "sortino":\n                r = (\n                    w_prices\n                    .pct_change(fill_method=None)\n                    .dropna()\n                )\n                score = _sortino_from_returns(\n                    r,\n                    mar=mar,\n                    periods_per_year=periods_per_year\n                )\n\n            elif metric == "etr":\n                score = _etr_comfort_from_prices_window(\n                    w_prices,\n                    periods_per_year=periods_per_year\n                )\n\n            else:\n                raise ValueError(\n                    "metric은 \'sortino\' 또는 \'etr\'만 지원합니다."\n                )\n\n            if pd.notna(score):\n                scores[col] = float(score)\n\n        if len(scores) == 0:\n            daily_top[day] = [None] * top_n\n            continue\n\n        ranked = (\n            pd.Series(scores)\n            .sort_values(ascending=False)\n            .head(top_n)\n            .index\n            .tolist()\n        )\n\n        while len(ranked) < top_n:\n            ranked.append(None)\n\n        daily_top[day] = ranked\n\n    out = pd.DataFrame.from_dict(\n        daily_top,\n        orient="index",\n        columns=[f"Top {i+1}" for i in range(top_n)]\n    )\n    out.index.name = "Date"\n    return out\n\n# ----------------------------\n# 8. 기본 출력 테이블\n# ----------------------------\nmomentum_df = calculate_risk_adjusted_momentum(etf_data, last_n_days=10, ma_filter_days=None, top_n=20)\nprint("\\n📌 최근 10일간 변동성 조정 모멘텀 Top 20 ETF (전체):")\ndisplay(momentum_df)\n\nsortino_ma10 = rank_sortino_or_etr_like_momentum(etf_data, metric="sortino", last_n_days=10, ma_filter_days=10, top_n=20)\nprint("\\n📌 최근 10일간 Sortino Top 20 ETF (10일선 이상 / 6M):")\ndisplay(sortino_ma10)\n\nsortino_ma20 = rank_sortino_or_etr_like_momentum(etf_data, metric="sortino", last_n_days=10, ma_filter_days=20, top_n=20)\nprint("\\n📌 최근 10일간 Sortino Top 20 ETF (20일선 이상 / 6M):")\ndisplay(sortino_ma20)\n\nsortino_ma10w = rank_sortino_or_etr_like_momentum(etf_data, metric="sortino", last_n_days=10, ma_filter_days=50, top_n=20)\nprint("\\n📌 최근 10일간 Sortino Top 20 ETF (10주선(50일) 이상 / 6M):")\ndisplay(sortino_ma10w)\n\netr_ma10 = rank_sortino_or_etr_like_momentum(etf_data, metric="etr", last_n_days=10, ma_filter_days=10, top_n=20)\nprint("\\n📌 최근 10일간 ETR Comfort Top 20 ETF (10일선 이상 / 6M):")\ndisplay(etr_ma10)\n\netr_ma20 = rank_sortino_or_etr_like_momentum(etf_data, metric="etr", last_n_days=10, ma_filter_days=20, top_n=20)\nprint("\\n📌 최근 10일간 ETR Comfort Top 20 ETF (20일선 이상 / 6M):")\ndisplay(etr_ma20)\n\netr_ma10w = rank_sortino_or_etr_like_momentum(etf_data, metric="etr", last_n_days=10, ma_filter_days=50, top_n=20)\nprint("\\n📌 최근 10일간 ETR Comfort Top 20 ETF (10주선(50일) 이상 / 6M):")\ndisplay(etr_ma10w)\n\nprint("\\n📌 Mansfield RS (126일(6개월)) 결과 (Norm_RS_avg 내림차순):")\ndisplay(mansfield_df)\n\n\n# ------------------------------------------------------------\n# 6개월 절대수익률 + 6개월 KOSPI 대비 상대수익률 표\n# ------------------------------------------------------------\nLOOKBACK_6M = 126\n\nreturn_6m = (\n    etf_data / etf_data.shift(LOOKBACK_6M) - 1\n)\n\nkospi_return_6m = (\n    kospi / kospi.shift(LOOKBACK_6M) - 1\n)\n\nrelative_return_6m = return_6m.sub(\n    kospi_return_6m,\n    axis=0\n)\n\nlatest_6m_date = return_6m.dropna(how="all").index[-1]\n\nsix_month_summary = pd.DataFrame({\n    "6M_Return": return_6m.loc[latest_6m_date],\n    "6M_RS_vs_KOSPI": relative_return_6m.loc[latest_6m_date],\n}).dropna()\n\nsix_month_summary = six_month_summary.sort_values(\n    "6M_RS_vs_KOSPI",\n    ascending=False\n)\n\nprint(\n    f"\\n📌 기준일 {latest_6m_date.date()} "\n    f"6개월 수익률 및 KOSPI 대비 RS"\n)\n\ndisplay(\n    six_month_summary.style.format({\n        "6M_Return": "{:.2%}",\n        "6M_RS_vs_KOSPI": "{:+.2%}",\n    })\n)\n\nmansfield_df_70 = mansfield_df[mansfield_df["Norm_RS_avg"] >= 70].copy()\nprint("\\n📌 Normalized RS 평균 ≥ 70 (필터링):")\ndisplay(mansfield_df_70)\n\n# ============================================================\n# 9. 업종(테마) 쏠림지수\n# ============================================================\ndef compute_crowding_index(\n    price_df: pd.DataFrame,\n    lookback_days: int = 126,\n    min_universe: int = 10,\n    score_mode: str = "linear",\n    scale: float = 100.0\n):\n    ret6m = price_df.pct_change(lookback_days, fill_method=None)\n\n    crowding_vals = []\n    valid_dates = ret6m.index\n\n    for dt in valid_dates:\n        r = ret6m.loc[dt].dropna()\n        n = len(r)\n        if n < min_universe:\n            crowding_vals.append(np.nan)\n            continue\n\n        rank = r.rank(ascending=False, method="average")\n\n        if score_mode == "linear":\n            score = (n - rank) / (n - 1)\n        elif score_mode == "centered":\n            score = ((n + 1) / 2 - rank) / ((n - 1) / 2)\n        else:\n            raise ValueError("score_mode는 \'linear\' 또는 \'centered\'만 지원합니다.")\n\n        weighted = score * r\n        crowd = float(weighted.std(ddof=1) * scale)\n        crowding_vals.append(crowd)\n\n    crowding_series = pd.Series(crowding_vals, index=valid_dates, name="CrowdingIndex").dropna()\n    return crowding_series, ret6m\n\n\ncrowding_series, ret6m = compute_crowding_index(\n    etf_data,\n    lookback_days=126,\n    min_universe=10,\n    score_mode="centered",\n    scale=100.0\n)\n\nprint("\\n📌 업종(테마) 쏠림지수(6개월 수익률 기반) 최신값:")\nlatest_dt = crowding_series.index[-1]\nlatest_crowd = crowding_series.iloc[-1]\nprint(f"- Date: {latest_dt.date()}  |  CrowdingIndex: {latest_crowd:.2f}")\nprint("  (참고: 35 이상을 과열/쏠림 신호로 참고)")\ndisplay(crowding_series.tail(20))\n\n\ndef show_leaders_laggards(ret6m: pd.DataFrame, date: pd.Timestamp, top_k: int = 10):\n    r = ret6m.loc[date].dropna().sort_values(ascending=False)\n\n    top = r.head(top_k)\n    bottom = r.tail(top_k).sort_values(ascending=True)\n\n    print(f"\\n📈 주도 업종 Top {top_k} (6개월 수익률)")\n    display(top.to_frame("6M Return"))\n\n    print(f"\\n📉 소외 업종 Bottom {top_k} (6개월 수익률)")\n    display(bottom.to_frame("6M Return"))\n\n\nprint("\\n📌 최신일 기준 6개월 수익률 주도/소외 업종:")\nshow_leaders_laggards(ret6m, latest_dt, top_k=10)\n\nthreshold = 35.0\nsignal = "🔥 과열/쏠림" if latest_crowd >= threshold else "✅ 비과열/확산"\nprint(f"\\n📌 쏠림 판정: {signal} (threshold={threshold}, value={latest_crowd:.2f})")\n# ============================================================\n# 10. ETF/섹터 Breadth\n#     전체 ETF 중 이동평균선 위에 있는 종목 비율\n#\n#     Above MA10  : 10일선 위 종목 비율\n#     Above MA20  : 20일선 위 종목 비율\n#     Above MA50  : 10주선(50일선) 위 종목 비율\n#     Above MA120 : 120일선 위 종목 비율  ★ 역추세 장중 체크용\n# ============================================================\n\ndef compute_ma_breadth(\n    price_df: pd.DataFrame,\n    ma_windows=(10, 20, 50, 120),\n    min_valid_assets=10,\n    smooth_days=3\n):\n    """\n    날짜별로 전체 ETF 중 각 이동평균선 위에 있는 종목 비율을 계산합니다.\n    """\n\n    price_df = price_df.sort_index().copy()\n    breadth_df = pd.DataFrame(index=price_df.index)\n\n    for window in ma_windows:\n\n        moving_average = price_df.rolling(\n            window=window,\n            min_periods=window\n        ).mean()\n\n        valid_mask = (\n            price_df.notna() &\n            moving_average.notna()\n        )\n\n        valid_count = valid_mask.sum(axis=1)\n\n        above_count = (\n            (price_df >= moving_average) &\n            valid_mask\n        ).sum(axis=1)\n\n        breadth_ratio = (\n            above_count /\n            valid_count.replace(0, np.nan) *\n            100\n        )\n\n        breadth_ratio = breadth_ratio.where(\n            valid_count >= min_valid_assets\n        )\n\n        breadth_df[f"Above_MA{window}"] = breadth_ratio\n        breadth_df[f"Count_Above_MA{window}"] = above_count\n        breadth_df[f"Valid_Count_MA{window}"] = valid_count\n\n        # 하루 단위 휩쏘 완화\n        breadth_df[f"Above_MA{window}_Smooth"] = (\n            breadth_ratio\n            .rolling(\n                smooth_days,\n                min_periods=1\n            )\n            .mean()\n        )\n\n    return breadth_df\n\n\n# ------------------------------------------------------------\n# Breadth 계산\n# ------------------------------------------------------------\nsector_breadth = compute_ma_breadth(\n    price_df=etf_data,\n    ma_windows=(10, 20, 50, 120),\n    min_valid_assets=10,\n    smooth_days=3\n)\n\n\n# ------------------------------------------------------------\n# 종합 Breadth Score\n#\n# 10일선 35%\n# 20일선 35%\n# 10주선 30%\n# ------------------------------------------------------------\nsector_breadth["Breadth_Score"] = (\n    sector_breadth["Above_MA10_Smooth"] * 0.35 +\n    sector_breadth["Above_MA20_Smooth"] * 0.35 +\n    sector_breadth["Above_MA50_Smooth"] * 0.30\n)\n\nsector_breadth["Breadth_Score_MA5"] = (\n    sector_breadth["Breadth_Score"]\n    .rolling(5, min_periods=1)\n    .mean()\n)\n\nsector_breadth["Breadth_Slope_5D"] = (\n    sector_breadth["Breadth_Score_MA5"] -\n    sector_breadth["Breadth_Score_MA5"].shift(5)\n)\n\nsector_breadth["Breadth_Slope_10D"] = (\n    sector_breadth["Breadth_Score_MA5"] -\n    sector_breadth["Breadth_Score_MA5"].shift(10)\n)\n\n\n# ------------------------------------------------------------\n# 최신 Breadth 요약표\n# ------------------------------------------------------------\nvalid_breadth = sector_breadth.dropna(\n    subset=["Breadth_Score_MA5"]\n)\n\nlatest_breadth = valid_breadth.iloc[-1]\nlatest_breadth_date = valid_breadth.index[-1]\n\nbreadth_summary = pd.DataFrame({\n    "현재값": {\n        "10일선 위 종목 비율": latest_breadth["Above_MA10"],\n        "20일선 위 종목 비율": latest_breadth["Above_MA20"],\n        "10주선(50일선) 위 종목 비율": latest_breadth["Above_MA50"],\n        "120일선 위 종목 비율": latest_breadth["Above_MA120"],\n        "종합 Breadth Score": latest_breadth["Breadth_Score_MA5"],\n        "Breadth 5일 변화": latest_breadth["Breadth_Slope_5D"],\n        "Breadth 10일 변화": latest_breadth["Breadth_Slope_10D"],\n    }\n})\n\nprint(f"\\n📌 ETF/섹터 Breadth 기준일: {latest_breadth_date.date()}")\n\ndisplay(\n    breadth_summary.style.format("{:.1f}")\n)\n\n\n# ------------------------------------------------------------\n# 최신 이동평균선 위 종목 수\n# ------------------------------------------------------------\nlatest_count_table = pd.DataFrame({\n    "이동평균": [\n        "MA10 (10일선)",\n        "MA20 (20일선)",\n        "MA50 (10주선)",\n        "MA120 (120일선) ★ 역추세용"\n    ],\n    "이평선 위 종목 수": [\n        int(latest_breadth["Count_Above_MA10"]),\n        int(latest_breadth["Count_Above_MA20"]),\n        int(latest_breadth["Count_Above_MA50"]),\n        int(latest_breadth["Count_Above_MA120"]),\n    ],\n    "분석 가능 종목 수": [\n        int(latest_breadth["Valid_Count_MA10"]),\n        int(latest_breadth["Valid_Count_MA20"]),\n        int(latest_breadth["Valid_Count_MA50"]),\n        int(latest_breadth["Valid_Count_MA120"]),\n    ],\n    "Breadth 비율": [\n        latest_breadth["Above_MA10"],\n        latest_breadth["Above_MA20"],\n        latest_breadth["Above_MA50"],\n        latest_breadth["Above_MA120"],\n    ]\n})\n\nprint("\\n📌 현재 이동평균선 위 ETF/섹터 수")\n\ndisplay(\n    latest_count_table.style.format({\n        "Breadth 비율": "{:.1f}%"\n    })\n)\n\n\n# ------------------------------------------------------------\n# 그래프 1: 10일선·20일선·10주선 Breadth\n# ------------------------------------------------------------\nplt.figure(figsize=(16, 6))\n\nplt.plot(\n    sector_breadth.index,\n    sector_breadth["Above_MA10_Smooth"],\n    linewidth=1.8,\n    label="Above MA10"\n)\n\nplt.plot(\n    sector_breadth.index,\n    sector_breadth["Above_MA20_Smooth"],\n    linewidth=2.0,\n    label="Above MA20"\n)\n\nplt.plot(\n    sector_breadth.index,\n    sector_breadth["Above_MA50_Smooth"],\n    linewidth=2.3,\n    label="Above MA50 (10 Weeks)"\n)\n\nplt.plot(\n    sector_breadth.index,\n    sector_breadth["Above_MA120_Smooth"],\n    linewidth=2.5,\n    label="Above MA120 (Reverse)"\n)\n\nplt.axhline(70, linestyle="--", alpha=0.5)\nplt.axhline(50, linestyle="--", alpha=0.5)\nplt.axhline(30, linestyle="--", alpha=0.5)\n\nplt.title("ETF Sector Moving Average Breadth")\nplt.ylabel("Sectors Above Moving Average (%)")\nplt.ylim(0, 100)\nplt.legend(loc="best")\nplt.grid(alpha=0.25)\n\nplt.tight_layout()\nplt.show()\n\n\n# ------------------------------------------------------------\n# 그래프 2: 종합 Breadth Score\n# ------------------------------------------------------------\nplt.figure(figsize=(16, 6))\n\nplt.plot(\n    sector_breadth.index,\n    sector_breadth["Breadth_Score"],\n    alpha=0.35,\n    linewidth=1.2,\n    label="Daily Breadth Score"\n)\n\nplt.plot(\n    sector_breadth.index,\n    sector_breadth["Breadth_Score_MA5"],\n    linewidth=2.4,\n    label="Breadth Score MA5"\n)\n\nplt.axhline(70, linestyle="--", alpha=0.5)\nplt.axhline(60, linestyle="--", alpha=0.5)\nplt.axhline(50, linestyle="--", alpha=0.5)\nplt.axhline(35, linestyle="--", alpha=0.5)\n\nplt.title("ETF Sector Breadth Score")\nplt.ylabel("Breadth Score")\nplt.ylim(0, 100)\nplt.legend(loc="best")\nplt.grid(alpha=0.25)\n\nplt.tight_layout()\nplt.show()\n\n\n# ------------------------------------------------------------\n# 그래프 3: Breadth 기울기\n# ------------------------------------------------------------\nplt.figure(figsize=(16, 5))\n\nplt.plot(\n    sector_breadth.index,\n    sector_breadth["Breadth_Slope_5D"],\n    linewidth=1.8,\n    label="5D Breadth Slope"\n)\n\nplt.plot(\n    sector_breadth.index,\n    sector_breadth["Breadth_Slope_10D"],\n    linewidth=1.8,\n    label="10D Breadth Slope"\n)\n\nplt.axhline(0, linewidth=1)\nplt.axhline(10, linestyle="--", alpha=0.5)\nplt.axhline(-10, linestyle="--", alpha=0.5)\n\nplt.title("ETF Sector Breadth Slope")\nplt.ylabel("Score Change")\nplt.legend(loc="best")\nplt.grid(alpha=0.25)\n\nplt.tight_layout()\nplt.show()\n\n\n# ------------------------------------------------------------\n# 최근 20거래일 Breadth 변화표\n# ------------------------------------------------------------\nrecent_breadth_cols = [\n    "Above_MA10",\n    "Above_MA20",\n    "Above_MA50",\n    "Above_MA120",\n    "Breadth_Score_MA5",\n    "Breadth_Slope_5D",\n    "Breadth_Slope_10D"\n]\n\nprint("\\n📌 최근 20거래일 ETF/섹터 Breadth")\n\ndisplay(\n    sector_breadth[recent_breadth_cols]\n    .tail(20)\n    .style\n    .format({\n        "Above_MA10": "{:.1f}",\n        "Above_MA20": "{:.1f}",\n        "Above_MA50": "{:.1f}",\n        "Above_MA120": "{:.1f}",\n        "Breadth_Score_MA5": "{:.1f}",\n        "Breadth_Slope_5D": "{:+.1f}",\n        "Breadth_Slope_10D": "{:+.1f}"\n    })\n)\n\n# ============================================================\n# 10-1. 역추세용 120일선 ETF Breadth 장중 모니터\n# ============================================================\n#\n# 최신 행이 장중 가격을 포함하고 있다면,\n# 아래 값도 장중 현재가격을 포함한 MA120 Breadth입니다.\n#\n# 역추세 기준 참고:\n# - Above_MA120 < 30% : 시장 내부가 매우 약한 구간\n# - 단독 매수 신호가 아니라 KOSPI 252일 DD 조건과 함께 확인\n# ============================================================\n\nlatest_ma120_breadth = float(latest_breadth["Above_MA120"])\nlatest_ma120_count = int(latest_breadth["Count_Above_MA120"])\nlatest_ma120_valid = int(latest_breadth["Valid_Count_MA120"])\n\nif latest_ma120_breadth < 30:\n    reverse_breadth_signal = "🔥 역추세 조건 충족 (MA120 Breadth < 30%)"\nelif latest_ma120_breadth < 40:\n    reverse_breadth_signal = "⚠️ 역추세 접근 구간 (30~40%)"\nelse:\n    reverse_breadth_signal = "대기"\n\nprint("\\n" + "=" * 90)\nprint("📌 역추세용 120일선 ETF Breadth 장중 모니터")\nprint("=" * 90)\nprint(f"기준일: {latest_breadth_date.date()}")\nprint(f"MA120 위 ETF: {latest_ma120_count}/{latest_ma120_valid}개")\nprint(f"MA120 Breadth: {latest_ma120_breadth:.1f}%")\nprint(f"판정: {reverse_breadth_signal}")\nprint("※ 실제 역추세 매수는 KOSPI 252일 DD 조건과 함께 확인")\n\n# ============================================================\n# 11. 최종 그래프\n#     Sortino 10주선(50일선) 이상 섹터만 출력\n#     30일 이격도 + 과거 247거래일 97% 초과 이격도 비교\n#\n#     구성:\n#     1) 먼저 전체 요약표 1개 출력\n#     2) 그 다음 섹터별 가로형 그래프 출력\n#     3) 그래프에는 한글을 최소화하여 폰트 깨짐 방지\n# ============================================================\n\nLOOKBACK_DAYS = 247    # 최근 247거래일 기준\nGAP_MA_DAYS = 30      # 30일 이격도\nGRAPH_YLIM = (90, 160)\nBAR_ALPHA = 0.15\n\n\ndef make_sortino_10w_gap30_summary(price_df: pd.DataFrame, sortino_top_df: pd.DataFrame) -> pd.DataFrame:\n    """\n    Sortino 10주선(50일선) 이상 섹터만 대상으로\n    30일 이격도와 과거 247거래일 97% 초과 이격도 수준을 계산합니다.\n\n    표시용 컬럼은 % 기호를 붙여 눈으로 보기 쉽게 만들고,\n    그래프 계산용 숫자 컬럼은 앞에 \'_\'를 붙여 내부용으로 보관합니다.\n    """\n    latest_sortino_list = sortino_top_df.iloc[-1].dropna().tolist()\n\n    summary_rows = []\n\n    for rank_no, sector in enumerate(latest_sortino_list, start=1):\n        if sector not in price_df.columns:\n            continue\n\n        price = price_df[sector].dropna()\n        if len(price) < GAP_MA_DAYS + 5:\n            continue\n\n        ma30 = price.rolling(GAP_MA_DAYS).mean()\n        gap30 = price / ma30 * 100\n        gap30 = gap30.dropna()\n\n        if gap30.empty:\n            continue\n\n        recent_gap = gap30.tail(LOOKBACK_DAYS)\n\n        current_price = float(price.loc[gap30.index[-1]])\n        current_ma30 = float(ma30.loc[gap30.index[-1]])\n        current_gap = float(gap30.iloc[-1])\n        current_gap_excess = current_gap - 100\n\n        gap97 = float(recent_gap.quantile(0.97))\n        gap97_excess = gap97 - 100\n\n        # 현재 위치: 30일선 초과분 기준으로 비교\n        # 예: 현재 초과분 12, 247거래일 97% 초과분 10이면 120%\n        excess_heat_ratio = (\n            current_gap_excess / gap97_excess * 100\n            if gap97_excess != 0\n            else np.nan\n        )\n\n        기준일 = gap30.index[-1].strftime("%Y-%m-%d")\n\n        summary_rows.append({\n            "Sortino순위": rank_no,\n            "섹터": sector,\n            "종가": f"{current_price:,.0f}",\n            "MA30": f"{current_ma30:,.0f}",\n            "현재30일선초과이격도": round(current_gap_excess, 2),\n            "247거래일97%초과이격도": round(gap97_excess, 2),\n            "97%구간대비현재위치": f"{excess_heat_ratio:.1f}%",\n            "기준일": 기준일,\n            # 그래프 제목용 내부 숫자 컬럼\n            "_현재30일선초과이격도": round(current_gap_excess, 2),\n            "_247거래일97%초과이격도": round(gap97_excess, 2),\n            "_97%구간대비현재위치": round(excess_heat_ratio, 1),\n        })\n\n    summary_df = pd.DataFrame(summary_rows)\n    return summary_df\n\n\ndef plot_gap30_charts_after_summary(price_df: pd.DataFrame, summary_df: pd.DataFrame):\n    """\n    표는 한글로 출력하고, 그래프 내부 텍스트는 영문/숫자 중심으로 표시합니다.\n    그래서 NanumGothic 폰트가 없어도 경고가 나오지 않습니다.\n    """\n    for _, row in summary_df.iterrows():\n        sector = row["섹터"]\n        rank_no = int(row["Sortino순위"])\n\n        if sector not in price_df.columns:\n            continue\n\n        price = price_df[sector].dropna()\n        ma30 = price.rolling(GAP_MA_DAYS).mean()\n        gap30 = price / ma30 * 100\n\n        plot_df = pd.DataFrame({\n            "Price": price,\n            "MA30": ma30,\n            "Gap30": gap30,\n        }).dropna()\n\n        if plot_df.empty:\n            continue\n\n        fig, ax1 = plt.subplots(figsize=(16, 4))\n        ax2 = ax1.twinx()\n\n        # 이격도 막대: 뒤쪽에 연하게 표시\n        ax2.bar(\n            plot_df.index,\n            plot_df["Gap30"],\n            color="#FFC000",\n            alpha=BAR_ALPHA,\n            width=1.5,\n            label="Gap30",\n            zorder=1,\n        )\n        ax2.set_ylim(GRAPH_YLIM)\n\n        # 왼쪽 축을 앞으로 가져오기\n        ax1.set_zorder(ax2.get_zorder() + 1)\n        ax1.patch.set_visible(False)\n\n        # 가격과 MA30\n        ax1.plot(\n            plot_df.index,\n            plot_df["Price"],\n            color="black",\n            linewidth=2.8,\n            label="Price",\n            zorder=10,\n        )\n\n        ax1.plot(\n            plot_df.index,\n            plot_df["MA30"],\n            color="#8FA3BD",\n            linewidth=3.0,\n            label="MA30",\n            zorder=9,\n        )\n\n        ax1.yaxis.set_major_formatter(mticker.StrMethodFormatter("{x:,.0f}"))\n        ax1.grid(True, axis="both", alpha=0.25, zorder=0)\n\n        # 그래프 제목은 영문/숫자 중심으로 표시해서 한글 폰트 깨짐 및 font warning 방지\n        ax1.set_title(\n            f"Sortino Rank #{rank_no} | Gap30 Excess={row[\'_현재30일선초과이격도\']:.1f} | P97 Excess={row[\'_247거래일97%초과이격도\']:.1f} | Heat={row[\'_97%구간대비현재위치\']:.1f}%",\n            fontsize=13,\n            fontweight="bold",\n        )\n\n        lines1, labels1 = ax1.get_legend_handles_labels()\n        lines2, labels2 = ax2.get_legend_handles_labels()\n\n        ax1.legend(\n            lines2 + lines1,\n            labels2 + labels1,\n            loc="upper center",\n            bbox_to_anchor=(0.5, 1.18),\n            ncol=3,\n            frameon=False,\n            fontsize=11,\n        )\n\n        plt.tight_layout()\n        plt.show()\n\n\n# ------------------------------------------------------------\n# 최종 실행\n# ------------------------------------------------------------\nsummary_df = make_sortino_10w_gap30_summary(\n    price_df=etf_data,\n    sortino_top_df=sortino_ma10w,\n)\n\nprint("\\n📌 Sortino 10주선(50일선) 이상 섹터: 30일선 초과 이격도 / 247거래일 97% 구간 비교")\ndisplay_cols = [c for c in summary_df.columns if not c.startswith("_")]\ndisplay(summary_df[display_cols])\n\nplot_gap30_charts_after_summary(\n    price_df=etf_data,\n    summary_df=summary_df,\n)\n\n# ============================================================\n# 12. 4주 / 13주 / 26주 / 52주 이동평균 정배열 종목군\n#\n# 일봉 데이터 기준:\n# 4주  = 20거래일\n# 13주 = 65거래일\n# 26주 = 130거래일\n# 52주 = 260거래일\n#\n# 완전 정배열:\n# 현재가 > MA20 > MA65 > MA130 > MA260\n#\n# 이평 정배열:\n# MA20 > MA65 > MA130 > MA260\n#\n# 추가:\n# - 정배열 시작일\n# - 현재까지 연속 유지 거래일\n# - 달력일 기준 유지기간\n# ============================================================\n\nMA_4W = 20\nMA_13W = 65\nMA_26W = 130\nMA_52W = 260\n\n\ndef _current_true_streak(mask: pd.Series):\n    """\n    최신일 기준 True가 연속으로 이어지는 거래일 수와 시작일 계산\n    """\n    mask = mask.dropna().astype(bool)\n\n    if mask.empty or not bool(mask.iloc[-1]):\n        return 0, pd.NaT\n\n    arr = mask.to_numpy()\n    false_positions = np.flatnonzero(~arr)\n\n    if len(false_positions) == 0:\n        start_pos = 0\n    else:\n        start_pos = false_positions[-1] + 1\n\n    streak_days = len(mask) - start_pos\n    start_date = mask.index[start_pos]\n\n    return int(streak_days), start_date\n\n\ndef get_weekly_ma_alignment(price_df: pd.DataFrame) -> pd.DataFrame:\n    """\n    각 ETF/섹터별 최신 유효 시점에서\n    4주(20일), 13주(65일), 26주(130일), 52주(260일)\n    이동평균 정배열 여부와 현재 연속 유지기간을 계산합니다.\n    """\n\n    price_df = price_df.sort_index().copy()\n\n    ma4 = price_df.rolling(\n        window=MA_4W,\n        min_periods=MA_4W\n    ).mean()\n\n    ma13 = price_df.rolling(\n        window=MA_13W,\n        min_periods=MA_13W\n    ).mean()\n\n    ma26 = price_df.rolling(\n        window=MA_26W,\n        min_periods=MA_26W\n    ).mean()\n\n    ma52 = price_df.rolling(\n        window=MA_52W,\n        min_periods=MA_52W\n    ).mean()\n\n    result_rows = []\n\n    for col in price_df.columns:\n\n        temp = pd.DataFrame({\n            "Price": price_df[col],\n            "MA4W": ma4[col],\n            "MA13W": ma13[col],\n            "MA26W": ma26[col],\n            "MA52W": ma52[col],\n        }).dropna()\n\n        if temp.empty:\n            continue\n\n        # 날짜별 이평 정배열\n        ma_mask = (\n            (temp["MA4W"] > temp["MA13W"])\n            & (temp["MA13W"] > temp["MA26W"])\n            & (temp["MA26W"] > temp["MA52W"])\n        )\n\n        # 날짜별 완전 정배열\n        full_mask = (\n            (temp["Price"] > temp["MA4W"])\n            & ma_mask\n        )\n\n        latest_date = temp.index[-1]\n        row = temp.iloc[-1]\n\n        ma_alignment = bool(ma_mask.iloc[-1])\n        full_alignment = bool(full_mask.iloc[-1])\n\n        ma_streak_days, ma_start_date = _current_true_streak(ma_mask)\n        full_streak_days, full_start_date = _current_true_streak(full_mask)\n\n        ma_calendar_days = (\n            (latest_date - ma_start_date).days + 1\n            if ma_alignment and pd.notna(ma_start_date)\n            else 0\n        )\n\n        full_calendar_days = (\n            (latest_date - full_start_date).days + 1\n            if full_alignment and pd.notna(full_start_date)\n            else 0\n        )\n\n        # 정배열 간격\n        gap_price_4w = (row["Price"] / row["MA4W"] - 1) * 100\n        gap_4w_13w = (row["MA4W"] / row["MA13W"] - 1) * 100\n        gap_13w_26w = (row["MA13W"] / row["MA26W"] - 1) * 100\n        gap_26w_52w = (row["MA26W"] / row["MA52W"] - 1) * 100\n\n        alignment_strength = (\n            gap_price_4w\n            + gap_4w_13w\n            + gap_13w_26w\n            + gap_26w_52w\n        )\n\n        result_rows.append({\n            "ETF": col,\n            "기준일": latest_date.date(),\n\n            "현재가": float(row["Price"]),\n            "MA4주": float(row["MA4W"]),\n            "MA13주": float(row["MA13W"]),\n            "MA26주": float(row["MA26W"]),\n            "MA52주": float(row["MA52W"]),\n\n            "현재가>4주": bool(row["Price"] > row["MA4W"]),\n            "4주>13주": bool(row["MA4W"] > row["MA13W"]),\n            "13주>26주": bool(row["MA13W"] > row["MA26W"]),\n            "26주>52주": bool(row["MA26W"] > row["MA52W"]),\n\n            "이평정배열": ma_alignment,\n            "완전정배열": full_alignment,\n\n            "이평정배열_시작일": (\n                ma_start_date.date()\n                if ma_alignment and pd.notna(ma_start_date)\n                else None\n            ),\n            "이평정배열_유지거래일": ma_streak_days,\n            "이평정배열_달력일": ma_calendar_days,\n\n            "완전정배열_시작일": (\n                full_start_date.date()\n                if full_alignment and pd.notna(full_start_date)\n                else None\n            ),\n            "완전정배열_유지거래일": full_streak_days,\n            "완전정배열_달력일": full_calendar_days,\n\n            "현재가_4주이격(%)": float(gap_price_4w),\n            "4주_13주이격(%)": float(gap_4w_13w),\n            "13주_26주이격(%)": float(gap_13w_26w),\n            "26주_52주이격(%)": float(gap_26w_52w),\n            "정배열강도": float(alignment_strength),\n        })\n\n    result_df = pd.DataFrame(result_rows)\n\n    if result_df.empty:\n        return result_df\n\n    return (\n        result_df\n        .sort_values(\n            by=[\n                "완전정배열",\n                "완전정배열_유지거래일",\n                "정배열강도"\n            ],\n            ascending=[False, False, False]\n        )\n        .reset_index(drop=True)\n    )\n\n\n# ------------------------------------------------------------\n# 정배열 계산\n# ------------------------------------------------------------\n\nweekly_alignment_df = get_weekly_ma_alignment(etf_data)\n\n\nif weekly_alignment_df.empty:\n\n    print(\n        "\\n⚠️ 4주·13주·26주·52주 정배열을 계산할 수 있는 "\n        "충분한 데이터가 없습니다."\n    )\n\nelse:\n\n    # --------------------------------------------------------\n    # ① 완전 정배열\n    # --------------------------------------------------------\n\n    full_alignment_df = (\n        weekly_alignment_df[\n            weekly_alignment_df["완전정배열"]\n        ]\n        .copy()\n        .sort_values(\n            by=[\n                "완전정배열_유지거래일",\n                "정배열강도"\n            ],\n            ascending=[False, False]\n        )\n        .reset_index(drop=True)\n    )\n\n    full_alignment_df.index += 1\n    full_alignment_df.index.name = "순위"\n\n    print(\n        "\\n📌 4주·13주·26주·52주 완전 정배열"\n        "\\n   현재가 > 4주선 > 13주선 > 26주선 > 52주선"\n        "\\n   ※ 정배열 시작일과 연속 유지기간 포함"\n    )\n\n    if full_alignment_df.empty:\n        print("해당 종목이 없습니다.")\n    else:\n        display(\n            full_alignment_df[\n                [\n                    "ETF",\n                    "기준일",\n                    "완전정배열_시작일",\n                    "완전정배열_유지거래일",\n                    "완전정배열_달력일",\n                    "현재가",\n                    "MA4주",\n                    "MA13주",\n                    "MA26주",\n                    "MA52주",\n                    "현재가_4주이격(%)",\n                    "4주_13주이격(%)",\n                    "13주_26주이격(%)",\n                    "26주_52주이격(%)",\n                    "정배열강도",\n                ]\n            ].style.format({\n                "현재가": "{:,.2f}",\n                "MA4주": "{:,.2f}",\n                "MA13주": "{:,.2f}",\n                "MA26주": "{:,.2f}",\n                "MA52주": "{:,.2f}",\n                "현재가_4주이격(%)": "{:+.2f}%",\n                "4주_13주이격(%)": "{:+.2f}%",\n                "13주_26주이격(%)": "{:+.2f}%",\n                "26주_52주이격(%)": "{:+.2f}%",\n                "정배열강도": "{:.2f}",\n            })\n        )\n\n\n    # --------------------------------------------------------\n    # ② 이동평균 정배열\n    # --------------------------------------------------------\n\n    ma_alignment_df = (\n        weekly_alignment_df[\n            weekly_alignment_df["이평정배열"]\n        ]\n        .copy()\n        .sort_values(\n            by=[\n                "이평정배열_유지거래일",\n                "정배열강도"\n            ],\n            ascending=[False, False]\n        )\n        .reset_index(drop=True)\n    )\n\n    ma_alignment_df.index += 1\n    ma_alignment_df.index.name = "순위"\n\n    print(\n        "\\n📌 이동평균 정배열 종목군"\n        "\\n   4주선 > 13주선 > 26주선 > 52주선"\n        "\\n   ※ 정배열 시작일과 연속 유지기간 포함"\n    )\n\n    if ma_alignment_df.empty:\n        print("해당 종목이 없습니다.")\n    else:\n        display(\n            ma_alignment_df[\n                [\n                    "ETF",\n                    "기준일",\n                    "이평정배열_시작일",\n                    "이평정배열_유지거래일",\n                    "이평정배열_달력일",\n                    "현재가",\n                    "MA4주",\n                    "MA13주",\n                    "MA26주",\n                    "MA52주",\n                    "현재가>4주",\n                    "정배열강도",\n                ]\n            ].style.format({\n                "현재가": "{:,.2f}",\n                "MA4주": "{:,.2f}",\n                "MA13주": "{:,.2f}",\n                "MA26주": "{:,.2f}",\n                "MA52주": "{:,.2f}",\n                "정배열강도": "{:.2f}",\n            })\n        )\n\n\n    # --------------------------------------------------------\n    # ③ 전체 ETF/섹터 정배열 상태\n    # --------------------------------------------------------\n\n    print("\\n📌 전체 ETF/섹터 정배열 상태")\n\n    display(\n        weekly_alignment_df[\n            [\n                "ETF",\n                "기준일",\n                "이평정배열",\n                "이평정배열_시작일",\n                "이평정배열_유지거래일",\n                "완전정배열",\n                "완전정배열_시작일",\n                "완전정배열_유지거래일",\n                "정배열강도",\n            ]\n        ].style.format({\n            "정배열강도": "{:.2f}",\n        })\n    )\n\n\n    # --------------------------------------------------------\n    # ④ 간단 출력\n    # --------------------------------------------------------\n\n    print(\n        "\\n🔥 완전 정배열 종목 "\n        "(현재가 > 4주 > 13주 > 26주 > 52주)"\n    )\n\n    if len(full_alignment_df) > 0:\n        for i, (_, row) in enumerate(\n            full_alignment_df.iterrows(),\n            start=1\n        ):\n            print(\n                f"{i}. {row[\'ETF\']} | "\n                f"{row[\'완전정배열_시작일\']}부터 | "\n                f"{int(row[\'완전정배열_유지거래일\'])}거래일 유지"\n            )\n    else:\n        print("없음")\n\n\n    print(\n        "\\n📈 이평 정배열 종목 "\n        "(4주 > 13주 > 26주 > 52주)"\n    )\n\n    if len(ma_alignment_df) > 0:\n        for i, (_, row) in enumerate(\n            ma_alignment_df.iterrows(),\n            start=1\n        ):\n            print(\n                f"{i}. {row[\'ETF\']} | "\n                f"{row[\'이평정배열_시작일\']}부터 | "\n                f"{int(row[\'이평정배열_유지거래일\'])}거래일 유지"\n            )\n    else:\n        print("없음")\n\n\n    print(\n        f"\\n📊 정배열 현황"\n        f"\\n- 완전 정배열: {len(full_alignment_df)}개"\n        f"\\n- 이평 정배열: {len(ma_alignment_df)}개"\n        f"\\n- 분석 가능 전체: {len(weekly_alignment_df)}개"\n    )\n\n# ============================================================\n# 13. 최종 52주 신고가 전략 백테스트\n# ============================================================\n#\n# 최종 전략\n# ------------------------------------------------------------\n# 1) 6개월(126거래일) KOSPI 대비 상대수익률 RS\n# 2) RS Top12만 후보\n# 3) 당일 종가가 직전 252거래일 최고가 돌파\n# 4) 신호 발생일 종가 매수\n#    -> 다음 거래일 수익률부터 반영\n# 5) 보유 종목 종가가 MA10 아래면 당일 종가 매도\n#    -> 다음 거래일부터 제외\n# 6) 최대 4종목\n# 7) 신규 종목 목표비중 25%\n# 8) 기존 보유 종목은 비중 drift 허용\n# 9) 빈 자리는 현금\n# 10) 편도 거래비용 0.10%\n#\n# 최종:\n# 6M RS Top12\n# ∩ 52주 신고가\n# → 최대 4종목 × 25%\n# → MA10 이탈 매도\n# ============================================================\n\n\n# ------------------------------------------------------------\n# 설정\n# ------------------------------------------------------------\n\nBT_RS_LOOKBACK = 126\nBT_HIGH_LOOKBACK = 252\nBT_MA_EXIT = 10\n\nBT_RS_TOP_N = 12\n\nBT_MAX_HOLDINGS = 4\nBT_WEIGHT_PER_ASSET = 0.25\n\nBT_TRANSACTION_COST = 0.001\n\n\n# ------------------------------------------------------------\n# 백테스트 입력 데이터\n# ------------------------------------------------------------\n\nbt_prices = etf_data.copy().sort_index()\nbt_kospi = kospi.copy().sort_index()\n\nbt_common_index = (\n    bt_prices.index\n    .intersection(bt_kospi.index)\n)\n\nbt_prices = bt_prices.loc[bt_common_index]\nbt_kospi = bt_kospi.loc[bt_common_index]\n\n# 완전히 비어 있는 열 제거\nbt_prices = bt_prices.dropna(\n    axis=1,\n    how="all"\n)\n\nbt_returns = bt_prices.pct_change(\n    fill_method=None\n)\n\nbt_kospi_returns = bt_kospi.pct_change(\n    fill_method=None\n)\n\n\n# ============================================================\n# 1. 6개월 KOSPI 대비 RS\n# ============================================================\n\nbt_return_6m = (\n    bt_prices\n    / bt_prices.shift(BT_RS_LOOKBACK)\n    - 1\n)\n\nbt_kospi_return_6m = (\n    bt_kospi\n    / bt_kospi.shift(BT_RS_LOOKBACK)\n    - 1\n)\n\nbt_rs_6m = bt_return_6m.sub(\n    bt_kospi_return_6m,\n    axis=0\n)\n\n\n# ============================================================\n# 2. 52주 신고가\n#\n# 중요:\n# 당일을 제외한 직전 252거래일 최고가와 비교\n# ============================================================\n\nbt_prev_52w_high = (\n    bt_prices\n    .shift(1)\n    .rolling(\n        BT_HIGH_LOOKBACK,\n        min_periods=BT_HIGH_LOOKBACK\n    )\n    .max()\n)\n\nbt_breakout = (\n    bt_prices > bt_prev_52w_high\n)\n\n\n# ============================================================\n# 3. MA10\n# ============================================================\n\nbt_ma10 = (\n    bt_prices\n    .rolling(\n        BT_MA_EXIT,\n        min_periods=BT_MA_EXIT\n    )\n    .mean()\n)\n\nbt_below_ma10 = (\n    bt_prices < bt_ma10\n)\n\n\n# ============================================================\n# 4. 백테스트 함수\n# ============================================================\n\ndef run_final_52w_backtest():\n\n    dates = bt_prices.index\n\n    equity = pd.Series(\n        1.0,\n        index=dates,\n        dtype=float\n    )\n\n    current_weights = pd.Series(\n        0.0,\n        index=bt_prices.columns,\n        dtype=float\n    )\n\n    turnover = pd.Series(\n        0.0,\n        index=dates,\n        dtype=float\n    )\n\n    holding_count = pd.Series(\n        0,\n        index=dates,\n        dtype=int\n    )\n\n    trade_rows = []\n    holding_rows = []\n\n    first_signal_pos = max(\n        BT_RS_LOOKBACK,\n        BT_HIGH_LOOKBACK,\n        BT_MA_EXIT\n    )\n\n\n    # --------------------------------------------------------\n    # 날짜별 진행\n    # --------------------------------------------------------\n\n    for i in range(1, len(dates)):\n\n        date = dates[i]\n\n        # 전 거래일 종가에서 신호 발생\n        signal_date = dates[i - 1]\n\n        previous_equity = equity.iloc[i - 1]\n\n\n        # ====================================================\n        # 신호일 종가 기준 포지션 결정\n        # ====================================================\n\n        if i - 1 >= first_signal_pos:\n\n            current_holdings = (\n                current_weights[\n                    current_weights > 0\n                ]\n                .index\n                .tolist()\n            )\n\n            target_weights = (\n                current_weights.copy()\n            )\n\n\n            # =================================================\n            # SELL\n            #\n            # 신호일 종가 < MA10\n            # → 신호일 종가 매도 효과\n            # → 다음 거래일부터 포지션 없음\n            # =================================================\n\n            sell_tickers = []\n\n            for ticker in current_holdings:\n\n                if ticker not in bt_below_ma10.columns:\n                    continue\n\n                signal = bt_below_ma10.loc[\n                    signal_date,\n                    ticker\n                ]\n\n                if pd.notna(signal) and bool(signal):\n\n                    sell_tickers.append(ticker)\n\n\n            for ticker in sell_tickers:\n\n                trade_rows.append({\n\n                    "Signal_Date":\n                        signal_date,\n\n                    "Execution_Date":\n                        signal_date,\n\n                    "Ticker":\n                        ticker,\n\n                    "Action":\n                        "SELL",\n\n                    "Reason":\n                        "Close below MA10",\n\n                    "Signal_Close":\n                        bt_prices.loc[\n                            signal_date,\n                            ticker\n                        ],\n\n                    "Signal_MA10":\n                        bt_ma10.loc[\n                            signal_date,\n                            ticker\n                        ],\n\n                    "Prev_52W_High":\n                        np.nan,\n\n                    "RS_Rank":\n                        np.nan,\n                })\n\n                target_weights.loc[\n                    ticker\n                ] = 0.0\n\n\n            remaining_holdings = (\n                target_weights[\n                    target_weights > 0\n                ]\n                .index\n                .tolist()\n            )\n\n\n            # =================================================\n            # RS 순위\n            # =================================================\n\n            rs_today = (\n                bt_rs_6m\n                .loc[signal_date]\n                .dropna()\n                .sort_values(\n                    ascending=False\n                )\n            )\n\n            rs_top12 = (\n                rs_today\n                .head(BT_RS_TOP_N)\n            )\n\n            rank_map = {\n\n                ticker: rank\n\n                for rank, ticker\n                in enumerate(\n                    rs_today.index,\n                    start=1\n                )\n            }\n\n\n            # =================================================\n            # BUY 후보\n            #\n            # RS Top12\n            # ∩\n            # 52주 신고가\n            # =================================================\n\n            candidates = []\n\n            for ticker in rs_top12.index:\n\n                # 이미 보유 중이면 신규매수 안 함\n                if ticker in remaining_holdings:\n                    continue\n\n                if ticker not in bt_breakout.columns:\n                    continue\n\n                breakout_signal = (\n                    bt_breakout.loc[\n                        signal_date,\n                        ticker\n                    ]\n                )\n\n                if (\n                    pd.notna(breakout_signal)\n                    and bool(breakout_signal)\n                ):\n\n                    candidates.append(\n                        ticker\n                    )\n\n\n            # RS 순위가 높은 종목부터\n            candidates = sorted(\n\n                candidates,\n\n                key=lambda x:\n                    rank_map.get(\n                        x,\n                        999\n                    )\n            )\n\n\n            # =================================================\n            # 최대 4종목\n            # =================================================\n\n            available_slots = max(\n\n                0,\n\n                BT_MAX_HOLDINGS\n                - len(remaining_holdings)\n            )\n\n\n            buy_tickers = candidates[\n                :available_slots\n            ]\n\n\n            # =================================================\n            # 신규 편입\n            #\n            # 신규 종목 목표비중 25%\n            # 기존 종목은 drift 유지\n            # =================================================\n\n            for ticker in buy_tickers:\n\n                target_weights.loc[\n                    ticker\n                ] = BT_WEIGHT_PER_ASSET\n\n\n                trade_rows.append({\n\n                    "Signal_Date":\n                        signal_date,\n\n                    "Execution_Date":\n                        signal_date,\n\n                    "Ticker":\n                        ticker,\n\n                    "Action":\n                        "BUY",\n\n                    "Reason":\n                        "6M RS Top12 + 52W breakout",\n\n                    "Signal_Close":\n                        bt_prices.loc[\n                            signal_date,\n                            ticker\n                        ],\n\n                    "Signal_MA10":\n                        bt_ma10.loc[\n                            signal_date,\n                            ticker\n                        ],\n\n                    "Prev_52W_High":\n                        bt_prev_52w_high.loc[\n                            signal_date,\n                            ticker\n                        ],\n\n                    "RS_Rank":\n                        rank_map.get(\n                            ticker,\n                            np.nan\n                        ),\n                })\n\n\n            # =================================================\n            # 거래비용\n            # =================================================\n\n            trade_turnover = (\n                target_weights\n                - current_weights\n            ).abs().sum()\n\n\n            if trade_turnover > 0:\n\n                previous_equity *= max(\n\n                    0.0,\n\n                    1.0\n                    - BT_TRANSACTION_COST\n                    * trade_turnover\n                )\n\n                turnover.loc[\n                    date\n                ] = trade_turnover\n\n                current_weights = (\n                    target_weights.copy()\n                )\n\n\n        # ====================================================\n        # 수익률 계산\n        #\n        # signal_date 종가\n        #       ↓\n        # date 종가\n        #\n        # 신호 발생일 종가에서 매수했다고 간주하기 때문에\n        # 다음 거래일 수익률부터 반영\n        # ====================================================\n\n        day_returns = (\n            bt_returns\n            .loc[date]\n            .reindex(\n                bt_prices.columns\n            )\n            .fillna(0.0)\n        )\n\n\n        cash_weight = max(\n\n            0.0,\n\n            1.0\n            - current_weights.sum()\n        )\n\n\n        portfolio_multiple = (\n\n            cash_weight\n\n            + (\n\n                current_weights\n                * (1 + day_returns)\n\n            ).sum()\n        )\n\n\n        equity.loc[date] = (\n\n            previous_equity\n            * portfolio_multiple\n        )\n\n\n        # ====================================================\n        # 종가 기준 비중 drift\n        # ====================================================\n\n        if portfolio_multiple > 0:\n\n            current_weights = (\n\n                current_weights\n                * (1 + day_returns)\n                / portfolio_multiple\n            )\n\n\n        held = (\n\n            current_weights[\n                current_weights > 0\n            ]\n\n            .sort_values(\n                ascending=False\n            )\n        )\n\n\n        holding_count.loc[\n            date\n        ] = len(held)\n\n\n        holding_rows.append({\n\n            "Date":\n                date,\n\n            "Holding_Count":\n                len(held),\n\n            "Invested_Exposure":\n                held.sum(),\n\n            "Cash_Exposure":\n                max(\n                    0.0,\n                    1.0 - held.sum()\n                ),\n\n            "Holdings":\n                " | ".join(\n\n                    f"{ticker}:{weight:.1%}"\n\n                    for ticker, weight\n                    in held.items()\n                ),\n        })\n\n\n    trades = pd.DataFrame(\n        trade_rows\n    )\n\n\n    holdings_df = (\n\n        pd.DataFrame(\n            holding_rows\n        )\n        .set_index("Date")\n\n        if len(holding_rows) > 0\n\n        else pd.DataFrame()\n    )\n\n\n    return {\n\n        "Equity":\n            equity,\n\n        "Turnover":\n            turnover,\n\n        "Holding_Count":\n            holding_count,\n\n        "Trades":\n            trades,\n\n        "Daily_Holdings":\n            holdings_df,\n    }\n\n\n# ============================================================\n# 5. 성과 계산\n# ============================================================\n\ndef bt_performance_stats(\n    name,\n    equity_curve,\n    turnover=None\n):\n\n    equity_curve = (\n        equity_curve\n        .dropna()\n        .copy()\n    )\n\n    if len(equity_curve) < 2:\n\n        return {\n\n            "Strategy": name,\n            "CAGR": np.nan,\n            "MDD": np.nan,\n            "Sharpe": np.nan,\n            "Sortino": np.nan,\n            "Annual_Turnover": np.nan,\n            "Ending_Multiple": np.nan,\n        }\n\n\n    years = (\n\n        equity_curve.index[-1]\n        - equity_curve.index[0]\n\n    ).days / 365.25\n\n\n    if years <= 0:\n\n        years = (\n            len(equity_curve)\n            / 252\n        )\n\n\n    cagr = (\n\n        equity_curve.iloc[-1]\n        / equity_curve.iloc[0]\n\n    ) ** (1 / years) - 1\n\n\n    drawdown = (\n\n        equity_curve\n        / equity_curve.cummax()\n        - 1\n    )\n\n\n    daily_ret = (\n\n        equity_curve\n        .pct_change()\n        .dropna()\n    )\n\n\n    ret_std = daily_ret.std(\n        ddof=1\n    )\n\n\n    sharpe = (\n\n        daily_ret.mean()\n        / ret_std\n        * np.sqrt(252)\n\n        if pd.notna(ret_std)\n        and ret_std > 0\n\n        else np.nan\n    )\n\n\n    downside = daily_ret[\n        daily_ret < 0\n    ]\n\n\n    downside_std = downside.std(\n        ddof=1\n    )\n\n\n    sortino = (\n\n        daily_ret.mean()\n        / downside_std\n        * np.sqrt(252)\n\n        if pd.notna(downside_std)\n        and downside_std > 0\n\n        else np.nan\n    )\n\n\n    annual_turnover = np.nan\n\n\n    if (\n        turnover is not None\n        and years > 0\n    ):\n\n        annual_turnover = (\n\n            turnover\n            .reindex(\n                equity_curve.index\n            )\n            .fillna(0)\n            .sum()\n\n            / years\n        )\n\n\n    return {\n\n        "Strategy":\n            name,\n\n        "CAGR":\n            cagr,\n\n        "MDD":\n            drawdown.min(),\n\n        "Sharpe":\n            sharpe,\n\n        "Sortino":\n            sortino,\n\n        "Annual_Turnover":\n            annual_turnover,\n\n        "Ending_Multiple":\n            (\n                equity_curve.iloc[-1]\n                / equity_curve.iloc[0]\n            ),\n    }\n\n\n# ============================================================\n# 6. 최종 전략 실행\n# ============================================================\n\nprint(\n    "\\n"\n    + "=" * 110\n)\n\nprint(\n    "🚀 최종 전략 백테스트"\n)\n\nprint(\n    "6M RS Top12 ∩ 52주 신고가 "\n    "→ 최대 4종목 × 25% "\n    "→ MA10 이탈 매도"\n)\n\nprint(\n    "=" * 110\n)\n\n\nbt_result = (\n    run_final_52w_backtest()\n)\n\n\nbt_trades = (\n    bt_result["Trades"]\n)\n\nbt_holdings = (\n    bt_result["Daily_Holdings"]\n)\n\nbt_equity = (\n    bt_result["Equity"]\n)\n\nbt_turnover = (\n    bt_result["Turnover"]\n)\n\n\n# ============================================================\n# 7. 실제 전략 시작일\n# ============================================================\n\nif (\n    bt_trades is None\n    or bt_trades.empty\n):\n\n    print(\n        "\\n⚠️ 매매 신호가 없습니다."\n    )\n\nelse:\n\n    bt_start = pd.Timestamp(\n        bt_trades[\n            "Signal_Date"\n        ].min()\n    )\n\n\n    print(\n        f"\\n실제 백테스트 시작일: "\n        f"{bt_start.date()}"\n    )\n\n\n    # --------------------------------------------------------\n    # 전략 Normalize\n    # --------------------------------------------------------\n\n    start_pos = (\n        bt_equity.index\n        .get_loc(bt_start)\n    )\n\n\n    strategy_base = (\n\n        bt_equity.iloc[\n            start_pos - 1\n        ]\n\n        if start_pos > 0\n\n        else bt_equity.iloc[\n            start_pos\n        ]\n    )\n\n\n    strategy_live = (\n\n        bt_equity.loc[\n            bt_start:\n        ]\n\n        / strategy_base\n    )\n\n\n    # --------------------------------------------------------\n    # KOSPI Buy & Hold\n    # --------------------------------------------------------\n\n    kospi_full = (\n\n        1\n        + bt_kospi_returns.fillna(0)\n\n    ).cumprod()\n\n\n    kospi_pos = (\n        kospi_full.index\n        .get_loc(bt_start)\n    )\n\n\n    kospi_base = (\n\n        kospi_full.iloc[\n            kospi_pos - 1\n        ]\n\n        if kospi_pos > 0\n\n        else kospi_full.iloc[\n            kospi_pos\n        ]\n    )\n\n\n    kospi_live = (\n\n        kospi_full.loc[\n            bt_start:\n        ]\n\n        / kospi_base\n    )\n\n\n    # ========================================================\n    # 8. 성과 비교\n    # ========================================================\n\n    strategy_stats = (\n        bt_performance_stats(\n\n            name=(\n                "6M RS Top12 + "\n                "52W High + "\n                "MA10 + "\n                "25% x max4"\n            ),\n\n            equity_curve=\n                strategy_live,\n\n            turnover=\n                bt_turnover\n        )\n    )\n\n\n    kospi_stats = (\n        bt_performance_stats(\n\n            name=\n                "KOSPI Buy & Hold",\n\n            equity_curve=\n                kospi_live\n        )\n    )\n\n\n    summary = pd.DataFrame(\n        [\n            strategy_stats,\n            kospi_stats\n        ]\n    )\n\n\n    print(\n        "\\n"\n        + "=" * 110\n    )\n\n    print(\n        "📊 최종 전략 성과"\n    )\n\n    print(\n        "=" * 110\n    )\n\n\n    display(\n\n        summary.style.format({\n\n            "CAGR":\n                "{:.2%}",\n\n            "MDD":\n                "{:.2%}",\n\n            "Sharpe":\n                "{:.2f}",\n\n            "Sortino":\n                "{:.2f}",\n\n            "Annual_Turnover":\n                "{:.2f}x",\n\n            "Ending_Multiple":\n                "{:.2f}x",\n        })\n    )\n\n\n    # ========================================================\n    # 9. 연도별 수익률\n    # ========================================================\n\n    strategy_ret = (\n\n        strategy_live\n        .pct_change()\n        .fillna(0)\n    )\n\n\n    kospi_ret = (\n\n        kospi_live\n        .pct_change()\n        .fillna(0)\n    )\n\n\n    strategy_yearly = (\n\n        (1 + strategy_ret)\n\n        .groupby(\n            strategy_ret.index.year\n        )\n\n        .prod()\n\n        - 1\n    )\n\n\n    kospi_yearly = (\n\n        (1 + kospi_ret)\n\n        .groupby(\n            kospi_ret.index.year\n        )\n\n        .prod()\n\n        - 1\n    )\n\n\n    yearly = pd.concat(\n\n        [\n            strategy_yearly,\n            kospi_yearly\n        ],\n\n        axis=1\n    )\n\n\n    yearly.columns = [\n\n        "Strategy",\n        "KOSPI"\n    ]\n\n\n    yearly[\n        "Excess_Return"\n    ] = (\n\n        yearly["Strategy"]\n        - yearly["KOSPI"]\n    )\n\n\n    print(\n        "\\n"\n        + "=" * 110\n    )\n\n    print(\n        "📅 연도별 수익률"\n    )\n\n    print(\n        "=" * 110\n    )\n\n\n    display(\n\n        yearly.style.format(\n            "{:.2%}"\n        )\n    )\n\n\n    # ========================================================\n    # 10. 거래 통계\n    # ========================================================\n\n    buy_count = int(\n\n        (\n            bt_trades["Action"]\n            == "BUY"\n        ).sum()\n    )\n\n\n    sell_count = int(\n\n        (\n            bt_trades["Action"]\n            == "SELL"\n        ).sum()\n    )\n\n\n    live_holdings = (\n\n        bt_holdings\n        .loc[\n            bt_start:\n        ]\n    )\n\n\n    stats_table = pd.DataFrame({\n\n        "Metric": [\n\n            "Total Buys",\n            "Total Sells",\n            "Average Holdings",\n            "Maximum Holdings",\n            "Average Invested Exposure",\n            "Latest Holdings",\n        ],\n\n        "Value": [\n\n            buy_count,\n\n            sell_count,\n\n            live_holdings[\n                "Holding_Count"\n            ].mean(),\n\n            live_holdings[\n                "Holding_Count"\n            ].max(),\n\n            live_holdings[\n                "Invested_Exposure"\n            ].mean(),\n\n            live_holdings[\n                "Holdings"\n            ].iloc[-1],\n        ]\n    })\n\n\n    print(\n        "\\n"\n        + "=" * 110\n    )\n\n    print(\n        "📊 거래 및 보유 통계"\n    )\n\n    print(\n        "=" * 110\n    )\n\n\n    display(\n        stats_table\n    )\n\n\n    # ========================================================\n    # 11. 최근 거래 30건\n    # ========================================================\n\n    print(\n        "\\n"\n        + "=" * 110\n    )\n\n    print(\n        "📌 최근 거래 30건"\n    )\n\n    print(\n        "=" * 110\n    )\n\n\n    display(\n        bt_trades.tail(30)\n    )\n\n\n    # ========================================================\n    # 12. 최근 보유 현황\n    # ========================================================\n\n    print(\n        "\\n"\n        + "=" * 110\n    )\n\n    print(\n        "📌 최근 보유 현황"\n    )\n\n    print(\n        "=" * 110\n    )\n\n\n    display(\n\n        live_holdings\n        .tail(30)\n        .style\n        .format({\n\n            "Invested_Exposure":\n                "{:.2%}",\n\n            "Cash_Exposure":\n                "{:.2%}",\n        })\n    )\n\n\n    # ========================================================\n    # 13. 최신 RS Top12\n    # ========================================================\n\n    latest_date = (\n\n        bt_prices\n        .dropna(\n            how="all"\n        )\n        .index[-1]\n    )\n\n\n    latest_rs = (\n\n        bt_rs_6m\n        .loc[\n            latest_date\n        ]\n\n        .dropna()\n\n        .sort_values(\n            ascending=False\n        )\n    )\n\n\n    latest_top12 = (\n        latest_rs\n        .head(BT_RS_TOP_N)\n    )\n\n\n    top12_rows = []\n\n\n    for rank_no, ticker in enumerate(\n        latest_top12.index,\n        start=1\n    ):\n\n        close = (\n            bt_prices.loc[\n                latest_date,\n                ticker\n            ]\n        )\n\n        high52 = (\n            bt_prev_52w_high.loc[\n                latest_date,\n                ticker\n            ]\n        )\n\n        breakout = False\n\n        if pd.notna(\n            bt_breakout.loc[\n                latest_date,\n                ticker\n            ]\n        ):\n\n            breakout = bool(\n                bt_breakout.loc[\n                    latest_date,\n                    ticker\n                ]\n            )\n\n\n        top12_rows.append({\n\n            "RS_Rank":\n                rank_no,\n\n            "Ticker":\n                ticker,\n\n            "Close":\n                close,\n\n            "Prev_52W_High":\n                high52,\n\n            "52W_Breakout":\n                breakout,\n\n            "RS_6M_vs_KOSPI":\n                latest_rs.loc[\n                    ticker\n                ],\n        })\n\n\n    top12_df = pd.DataFrame(\n        top12_rows\n    )\n\n\n    print(\n        "\\n"\n        + "=" * 110\n    )\n\n    print(\n        f"📈 최신 6M RS Top12 "\n        f"| {latest_date.date()}"\n    )\n\n    print(\n        "=" * 110\n    )\n\n\n    display(\n\n        top12_df.style.format({\n\n            "Close":\n                "{:,.2f}",\n\n            "Prev_52W_High":\n                "{:,.2f}",\n\n            "RS_6M_vs_KOSPI":\n                "{:+.2%}",\n        })\n    )\n\n\n    # ========================================================\n    # 14. 오늘 신규 52주 신고가 후보\n    # ========================================================\n\n    latest_candidates = (\n\n        top12_df[\n            top12_df[\n                "52W_Breakout"\n            ]\n        ]\n\n        .copy()\n    )\n\n\n    print(\n        "\\n"\n        + "=" * 110\n    )\n\n    print(\n        f"🚀 오늘 신규 매수 신호 "\n        f"| {latest_date.date()}"\n    )\n\n    print(\n        "조건: "\n        "6M RS Top12 ∩ 52주 신고가"\n    )\n\n    print(\n        "=" * 110\n    )\n\n\n    if latest_candidates.empty:\n\n        print(\n            "오늘 신규 52주 신고가 "\n            "후보가 없습니다."\n        )\n\n    else:\n\n        display(\n\n            latest_candidates\n            .style\n            .format({\n\n                "Close":\n                    "{:,.2f}",\n\n                "Prev_52W_High":\n                    "{:,.2f}",\n\n                "RS_6M_vs_KOSPI":\n                    "{:+.2%}",\n            })\n        )\n\n\n    # ========================================================\n    # 15. Equity Curve\n    # ========================================================\n\n    plt.figure(\n        figsize=(15, 6)\n    )\n\n\n    plt.plot(\n\n        strategy_live.index,\n        strategy_live,\n\n        linewidth=2.4,\n\n        label=(\n            "RS Top12 + "\n            "52W Breakout"\n        )\n    )\n\n\n    plt.plot(\n\n        kospi_live.index,\n        kospi_live,\n\n        linewidth=1.8,\n\n        label="KOSPI"\n    )\n\n\n    plt.title(\n        "52W Breakout Strategy vs KOSPI"\n    )\n\n    plt.ylabel(\n        "Growth of 1"\n    )\n\n    plt.grid(\n        alpha=0.25\n    )\n\n    plt.legend()\n\n    plt.tight_layout()\n\n    plt.show()\n\n\n    # ========================================================\n    # 16. Drawdown\n    # ========================================================\n\n    strategy_dd = (\n\n        strategy_live\n        / strategy_live.cummax()\n        - 1\n    )\n\n\n    kospi_dd = (\n\n        kospi_live\n        / kospi_live.cummax()\n        - 1\n    )\n\n\n    plt.figure(\n        figsize=(15, 5)\n    )\n\n\n    plt.plot(\n\n        strategy_dd.index,\n        strategy_dd,\n\n        linewidth=2.2,\n\n        label="RS Top12 + 52W"\n    )\n\n\n    plt.plot(\n\n        kospi_dd.index,\n        kospi_dd,\n\n        linewidth=1.6,\n\n        label="KOSPI"\n    )\n\n\n    plt.title(\n        "Drawdown Comparison"\n    )\n\n    plt.ylabel(\n        "Drawdown"\n    )\n\n    plt.grid(\n        alpha=0.25\n    )\n\n    plt.legend()\n\n    plt.tight_layout()\n\n    plt.show()\n\n\n    print(\n        "\\n"\n        + "=" * 110\n    )\n\n    print(\n        "✅ 최종 52주 신고가 전략 완료"\n    )\n\n    print(\n        "=" * 110\n    )\n\n    print(\n        "6M KOSPI 대비 RS Top12"\n    )\n\n    print(\n        "∩ 52주 신고가"\n    )\n\n    print(\n        "→ 최대 4종목 × 25%"\n    )\n\n    print(\n        "→ MA10 종가 이탈 매도"\n    )\n\n    print(\n        "→ 신호일 종가 체결"\n    )\n\n    print(\n        "→ 편도 거래비용 0.10%"\n    )\n\n'
US_SECTOR_SRC='# ----------------------------\n# 1. 라이브러리 설치 (Google Colab 전용)\n# ----------------------------\n\n# ----------------------------\n# 2. 라이브러리 임포트\n# ----------------------------\nimport yfinance as yf\nimport pandas as pd\nimport numpy as np\nimport matplotlib.pyplot as plt\n\n# ----------------------------\n# 3. 산업별 ETF 정의\n# ----------------------------\nindustry_etfs = {\n\n    # ------------------------------------------------\n    # 1. 벤치마크\n    # ------------------------------------------------\n    "SPY": "S&P 500",\n\n    # ------------------------------------------------\n    # 2. 미국 기본 11개 섹터 (대표 ETF)\n    # ------------------------------------------------\n    "XLK": "Technology",\n    "VOX": "Communication Services",\n    "XLY": "Consumer Discretionary",\n    "XLP": "Consumer Staples",\n    "XLI": "Industrials",\n    "XLB": "Materials",\n    "XLE": "Energy",\n    "XLF": "Financials",\n    "XLV": "Health Care",\n    "XLU": "Utilities",\n\n    # ------------------------------------------------\n    # 3. 테크 / 반도체 / 인터넷 / 클라우드\n    # ------------------------------------------------\n    "IGV": "Software",\n    "SOXX": "Semiconductors",\n    "XSD": "Semiconductors - Equal Weight",\n    "PSI": "Semiconductors - Dynamic",\n    "SKYY": "Cloud Computing",\n    "FDN": "Internet",\n    "PNQI": "Internet NASDAQ",\n    "SOCL": "Social Media",\n    "QTEC": "Tech - NASDAQ Equal Weight",\n    "TDIV": "Tech Dividend",\n\n    # ------------------------------------------------\n    # 4. 에너지 / 오일·가스 / MLP / 우라늄\n    # ------------------------------------------------\n    "XOP": "Oil & Gas Exploration",\n    "OIH": "Oil Services",\n    "IEZ": "Oil Equipment & Services",\n    "XES": "Oil & Gas Services",\n    "FCG": "Natural Gas",\n    "AMLP": "MLP Energy Infrastructure",\n    "MLPX": "MLP & Energy Infra",\n    "EMLP": "North American Energy Infra",\n    "ENFR": "Energy Infrastructure",\n    "URA": "Uranium",\n    "NLR": "Nuclear Energy",\n\n    # ------------------------------------------------\n    # 5. 금융 / 은행 / 보험 / 브로커 / BDC / PE\n    # ------------------------------------------------\n    "KBE": "Banks",\n    "KRE": "Regional Banks",\n    "IAI": "Broker-Dealers & Exchanges",\n    "KIE": "Insurance",\n    "IXG": "Global Financials",\n    "BIZD": "Business Development Companies",\n    "PSP": "Listed Private Equity",\n\n    # ------------------------------------------------\n    # 6. 헬스케어 / 의료기기 / 바이오\n    # ------------------------------------------------\n    "XBI": "Biotech Equal Weight",\n    "IBB": "Biotechnology",\n    "IHI": "Medical Devices",\n    "XHE": "Health Care Equipment",\n    "IHF": "Health Care Providers",\n    "XHS": "Health Care Services",\n    "IHE": "Pharmaceuticals",\n    "PJP": "Pharma Dynamic",\n    "ARKG": "Genomic Revolution",\n    "GNOM": "Genomics & Biotechnology",\n\n    # ------------------------------------------------\n    # 7. 소비 / 리테일 / 주택 / 레저\n    # ------------------------------------------------\n    "XRT": "Retail",\n    "XHB": "Homebuilders",\n    "ITB": "Home Construction",\n    "PEJ": "Leisure & Entertainment",\n    "PBJ": "Food & Beverage",\n    "RXI": "Global Consumer Discretionary",\n    "CHIQ": "China Consumer",\n    "ECON": "Emerging Markets Consumer",\n    "INCO": "India Consumer",\n\n    # ------------------------------------------------\n    # 8. 산업 / 방산 / 운송 / 인프라 / 워터\n    # ------------------------------------------------\n    "ITA": "Aerospace & Defense",\n    "PPA": "Defense & Aerospace",\n    "XAR": "Aerospace & Defense Equal Weight",\n    "IYT": "Transportation",\n    "XTN": "Transportation Equal Weight",\n    "TOLZ": "Global Infrastructure",\n    "GII": "Global Infrastructure SPDR",\n    "EMIF": "Emerging Markets Infrastructure",\n    "CGW": "Global Water",\n    "FIW": "Water Resources",\n    "AIRR": "American Industrial Renaissance",\n\n    # ------------------------------------------------\n    # 9. 소재 / 자원 / 광물 / 금·은 / 농업\n    # ------------------------------------------------\n    "GNR": "Natural Resources",\n    "GUNR": "Global Upstream Natural Resources",\n    "HAP": "Natural Resources Producers",\n    "GDX": "Gold Miners",\n    "GDXJ": "Junior Gold Miners",\n    "SGDM": "Gold Miners - Sprott",\n    "SIL": "Silver Miners",\n    "SILJ": "Junior Silver Miners",\n    "SLVP": "Global Silver Miners",\n    "SLX": "Steel",\n    "COPX": "Copper Miners",\n    "REMX": "Rare Earth & Strategic Metals",\n    "PICK": "Global Metal & Mining",\n    "MOO": "Agribusiness",\n    "VEGI": "Agriculture Producers",\n    "WOOD": "Global Timber Forestry",\n    "CUT": "Timber & Forestry",\n\n    # ------------------------------------------------\n    # 10. 클린에너지 / 재생 / 그리드\n    # ------------------------------------------------\n    "ICLN": "Global Clean Energy",\n    "PBW": "Clean Energy - WilderHill",\n    "PBD": "Global Clean Energy",\n    "TAN": "Solar Energy",\n    "FAN": "Wind Energy",\n    "QCLN": "Clean Energy NASDAQ",\n    "GRID": "Smart Grid",\n\n    # ------------------------------------------------\n    # 11. 커뮤니케이션 / 글로벌 통신\n    # ------------------------------------------------\n    "IYZ": "Telecom",\n    "XTL": "Telecom SPDR",\n    "IXP": "Global Communication Services",\n\n    # ------------------------------------------------\n    # 12. 기타 테마\n    # ------------------------------------------------\n    "LIT": "Lithium & Battery Tech",\n    "SEA": "Shipping & Cargo",\n    "CARZ": "Global Auto",\n    "UFO": "Space & Satellite",\n    "ROBO" : "Robotics&Automation ETF"\n}\n\netf_list = list(industry_etfs.keys())\n\n# ----------------------------\n# 4. 데이터 다운로드 (250일 계산 안정화 위해 3년 권장)\n# ----------------------------\ndata = yf.download(etf_list, period="3y")[\'Close\'].sort_index()\n\nif \'SPY\' not in data.columns:\n    raise ValueError("SPY 데이터가 없습니다. 네트워크/티커 문제를 확인하세요.")\nspy = data[\'SPY\']\n\n# ----------------------------\n# 5. Mansfield RS 계산 함수 (6개월 = 126거래일)\n# ----------------------------\ndef compute_mansfield_rs(price_series, benchmark_series, ma_period):\n    relative = price_series / benchmark_series\n    ma = relative.rolling(window=ma_period, min_periods=ma_period).mean()\n    return ((relative / ma) - 1) * 100\n\ndef normalize_to_100_scale(x, scale=12):\n    return 100 * (1 / (1 + np.exp(-x / scale)))\n\n# ----------------------------\n# 6. RS 계산 실행 (6개월 = 126거래일)\n# ----------------------------\nRS_WINDOWS = [126]\nmansfield_rows = []\n\nfor ticker in etf_list:\n    if ticker == "SPY":\n        continue\n    if ticker not in data.columns:\n        continue\n\n    try:\n        price = data[ticker].dropna()\n        aligned = pd.concat([price, spy], axis=1, join=\'inner\')\n        aligned.columns = [\'etf\', \'spy\']\n\n        latest = {}\n        for win in RS_WINDOWS:\n            if len(aligned) >= win:\n                rs_series = compute_mansfield_rs(aligned[\'etf\'], aligned[\'spy\'], ma_period=win).dropna()\n                if not rs_series.empty:\n                    raw = float(rs_series.iloc[-1])\n                    latest[f"RS_{win}d"] = round(raw, 2)\n                    latest[f"Norm_RS_{win}d"] = round(normalize_to_100_scale(raw), 2)\n\n        raw_keys = [k for k in latest if k.startswith("RS_") and k.endswith("d")]\n        if not raw_keys:\n            continue\n\n        raw_values = [latest[k] for k in raw_keys]\n        rs_avg = round(sum(raw_values) / len(raw_values), 2)\n        norm_rs_avg = round(normalize_to_100_scale(rs_avg), 2)\n\n        row = {\n            "Ticker": ticker,\n            "Industry": industry_etfs.get(ticker, ""),\n            "RS_126d": np.nan,\n            "Norm_RS_126d": np.nan,\n            "RS_avg": rs_avg,\n            "Norm_RS_avg": norm_rs_avg,\n        }\n        for win in RS_WINDOWS:\n            if f"RS_{win}d" in latest:\n                row[f"RS_{win}d"] = latest[f"RS_{win}d"]\n                row[f"Norm_RS_{win}d"] = latest[f"Norm_RS_{win}d"]\n\n        mansfield_rows.append(row)\n\n    except Exception:\n        continue\n\nmansfield_df = pd.DataFrame(mansfield_rows).sort_values(by="Norm_RS_avg", ascending=False)\n\nprint("\\n📌 Mansfield RS 6개월(126거래일) 결과 (Norm_RS_avg 내림차순):")\ndisplay(mansfield_df)\n\nmansfield_df_70 = mansfield_df[mansfield_df["Norm_RS_avg"] >= 70].copy()\nif mansfield_df_70.empty:\n    print("\\n🚫 Normalized 6개월 RS ≥ 70 조건을 만족하는 ETF가 없습니다. 상위 10개를 보여드립니다:")\n    display(mansfield_df.head(10))\nelse:\n    print("\\n📌 Normalized 6개월 RS ≥ 70 (필터링):")\ndisplay(mansfield_df_70)\n\n# ------------------------------------------------------------\n# 6개월 절대수익률 + SPY 대비 6개월 상대수익률\n# ------------------------------------------------------------\nLOOKBACK_6M = 126\n\nreturn_6m = (\n    data / data.shift(LOOKBACK_6M) - 1\n)\n\nspy_return_6m = return_6m["SPY"]\n\nrelative_return_6m = return_6m.sub(\n    spy_return_6m,\n    axis=0\n)\n\nlatest_6m_date = return_6m.dropna(how="all").index[-1]\n\nsix_month_summary = pd.DataFrame({\n    "Ticker": [t for t in data.columns if t != "SPY"],\n})\n\nsix_month_summary["Industry"] = six_month_summary["Ticker"].map(\n    industry_etfs\n)\n\nsix_month_summary["6M_Return"] = six_month_summary["Ticker"].map(\n    return_6m.loc[latest_6m_date]\n)\n\nsix_month_summary["6M_RS_vs_SPY"] = six_month_summary["Ticker"].map(\n    relative_return_6m.loc[latest_6m_date]\n)\n\nsix_month_summary = (\n    six_month_summary\n    .dropna(subset=["6M_Return", "6M_RS_vs_SPY"])\n    .sort_values("6M_RS_vs_SPY", ascending=False)\n    .reset_index(drop=True)\n)\n\nsix_month_summary.index = six_month_summary.index + 1\nsix_month_summary.index.name = "Rank"\n\nprint(\n    f"\\n📌 기준일 {latest_6m_date.date()} "\n    f"미국 ETF 6개월 수익률 및 SPY 대비 RS"\n)\n\ndisplay(\n    six_month_summary.style.format({\n        "6M_Return": "{:.2%}",\n        "6M_RS_vs_SPY": "{:+.2%}",\n    })\n)\n\n# ----------------------------\n# 7. 변동성 조정 모멘텀 계산 함수 (+ 이동평균선 이탈 필터)\n#    ✅ FutureWarning 제거: pct_change(fill_method=None)\n#    ✅ vol=0 안전장치\n# ----------------------------\ndef calculate_risk_adjusted_momentum(\n    data,\n    period_6m=126,\n    last_n_days=10,\n    ma_filter_days=None,\n    top_n=20\n):\n    """\n    최근 6개월(126거래일) 누적수익률을\n    같은 기간 일간수익률 표준편차로 나눈 위험조정 모멘텀 점수.\n\n    score = 6개월 누적수익률 / 6개월 일간수익률 표준편차\n\n    ma_filter_days가 주어지면 해당 이동평균 하회 종목 제외.\n    """\n    daily_top_industries = {}\n    trading_days = data.index[-last_n_days:]\n\n    for day in trading_days:\n        end_idx = data.index.get_loc(day)\n        start_6m = max(0, end_idx - period_6m + 1)\n\n        window_6m = data.iloc[\n            start_6m:end_idx + 1\n        ]\n\n        if len(window_6m) < int(period_6m * 0.8):\n            daily_top_industries[day] = [None] * top_n\n            continue\n\n        # 6개월 누적수익률\n        returns_6m = (\n            window_6m.iloc[-1]\n            / window_6m.iloc[0]\n            - 1\n        )\n\n        # 6개월 일간수익률 변동성\n        daily_returns_6m = (\n            window_6m\n            .pct_change(fill_method=None)\n        )\n\n        vol_6m = (\n            daily_returns_6m\n            .std()\n            .replace(0, np.nan)\n        )\n\n        risk_adjusted_6m = (\n            returns_6m / vol_6m\n        )\n\n        # SPY는 벤치마크이므로 랭킹에서 제외\n        risk_adjusted_6m = risk_adjusted_6m.drop(\n            labels=["SPY"],\n            errors="ignore"\n        )\n\n        # 이동평균선 필터\n        if ma_filter_days is not None:\n            ma_ok = {}\n\n            for ticker in data.columns:\n                if ticker == "SPY":\n                    continue\n\n                series = (\n                    data[ticker]\n                    .iloc[:end_idx + 1]\n                    .dropna()\n                )\n\n                if len(series) < ma_filter_days:\n                    ma_ok[ticker] = False\n                else:\n                    ma_value = (\n                        series\n                        .rolling(ma_filter_days)\n                        .mean()\n                        .iloc[-1]\n                    )\n\n                    ma_ok[ticker] = bool(\n                        series.iloc[-1] >= ma_value\n                    )\n\n            ma_ok = pd.Series(ma_ok)\n\n            risk_adjusted_6m = risk_adjusted_6m[\n                ma_ok.reindex(\n                    risk_adjusted_6m.index\n                ).fillna(False)\n            ]\n\n        risk_adjusted_6m = (\n            risk_adjusted_6m\n            .dropna()\n            .sort_values(ascending=False)\n        )\n\n        top_list = (\n            risk_adjusted_6m\n            .head(top_n)\n            .index\n            .tolist()\n        )\n\n        top_names = [\n            f"{ticker} ({industry_etfs.get(ticker, \'\')})"\n            for ticker in top_list\n        ]\n\n        top_names += [None] * max(\n            0,\n            top_n - len(top_names)\n        )\n\n        daily_top_industries[day] = top_names\n\n    df = pd.DataFrame.from_dict(\n        daily_top_industries,\n        orient="index",\n        columns=[\n            f"Top {i+1}"\n            for i in range(top_n)\n        ]\n    )\n\n    df.index.name = "Date"\n    return df\n\n# ----------------------------\n# 8. 모멘텀 결과 출력 (Top 20 기준)\n# ----------------------------\nprint("\\n📌 6개월 변동성 조정 모멘텀 기준 상위 20 ETF (최근 10일 기준, 전체):")\nmomentum_df = calculate_risk_adjusted_momentum(data, last_n_days=10, top_n=20)\ndisplay(momentum_df)\n\nprint("\\n📌 6개월 변동성 조정 모멘텀 상위 20 ETF (10일선 이상):")\nmomentum_df_ma10 = calculate_risk_adjusted_momentum(data, last_n_days=10, ma_filter_days=10, top_n=20)\ndisplay(momentum_df_ma10)\n\nprint("\\n📌 6개월 변동성 조정 모멘텀 상위 20 ETF (20일선 이상):")\nmomentum_df_ma20 = calculate_risk_adjusted_momentum(data, last_n_days=10, ma_filter_days=20, top_n=20)\ndisplay(momentum_df_ma20)\n\nprint("\\n📌 6개월 변동성 조정 모멘텀 상위 20 ETF (60일선 이상):")\nmomentum_df_ma60 = calculate_risk_adjusted_momentum(data, last_n_days=10, ma_filter_days=60, top_n=20)\ndisplay(momentum_df_ma60)\n\n# ============================================================\n# 9. Sortino: 10일선 이상 기준만 계산\n#    - ETR Comfort 출력/기존 11~12번 추가 분석은 삭제\n#    - 최종 30일 초과 이격도 분석은 6개월 Sortino 10일선 이상 리스트 기준\n# ============================================================\n\nimport logging\nlogging.getLogger(\'matplotlib.font_manager\').setLevel(logging.ERROR)\nplt.rcParams[\'axes.unicode_minus\'] = False\n\n\ndef sortino_from_returns(ret: pd.Series, mar: float = 0.0, periods_per_year: int = 252) -> float:\n    """Sortino Ratio, annualized."""\n    ret = ret.dropna()\n    if len(ret) < 5:\n        return np.nan\n\n    mar_daily = (1 + mar) ** (1 / periods_per_year) - 1\n    excess = ret - mar_daily\n    downside = excess[excess < 0]\n\n    if len(downside) < 5:\n        return np.nan\n\n    downside_dev = downside.std(ddof=1) * np.sqrt(periods_per_year)\n    if downside_dev == 0 or np.isnan(downside_dev):\n        return np.nan\n\n    annual_excess = excess.mean() * periods_per_year\n    return float(annual_excess / downside_dev)\n\n\ndef ma_ok_mask(close_df: pd.DataFrame, end_idx: int, ma_days: int) -> pd.Series:\n    """end_idx 시점에서 종가 >= MA(ma_days)이면 True."""\n    ok = {}\n    for t in close_df.columns:\n        s = close_df[t].iloc[:end_idx + 1].dropna()\n        if len(s) < ma_days:\n            ok[t] = False\n        else:\n            ma = s.rolling(ma_days).mean().iloc[-1]\n            ok[t] = bool(s.iloc[-1] >= ma)\n    return pd.Series(ok)\n\n\ndef rank_sortino_ma_filter(\n    close_df: pd.DataFrame,\n    period_6m: int = 126,\n    last_n_days: int = 10,\n    ma_filter_days: int = 10,\n    top_n: int = 20,\n    periods_per_year: int = 252,\n    mar: float = 0.0,\n):\n    """\n    최근 6개월(126거래일) Sortino를 계산해 순위를 매깁니다.\n    ma_filter_days가 주어지면 해당 날짜 기준\n    종가 >= 이동평균선인 ETF만 통과합니다.\n    """\n    daily_top = {}\n    trading_days = (\n        close_df\n        .dropna(how="all")\n        .index[-last_n_days:]\n    )\n\n    for day in trading_days:\n        end_idx = close_df.index.get_loc(day)\n\n        ok = ma_ok_mask(\n            close_df,\n            end_idx=end_idx,\n            ma_days=ma_filter_days\n        )\n\n        scores = {}\n\n        for ticker in close_df.columns:\n            if not ok.get(ticker, False):\n                continue\n\n            start_idx = max(\n                0,\n                end_idx - period_6m + 1\n            )\n\n            prices_6m = (\n                close_df[ticker]\n                .iloc[start_idx:end_idx + 1]\n                .dropna()\n            )\n\n            if len(prices_6m) < max(\n                20,\n                int(period_6m * 0.8)\n            ):\n                continue\n\n            returns_6m = (\n                prices_6m\n                .pct_change(fill_method=None)\n                .dropna()\n            )\n\n            score = sortino_from_returns(\n                returns_6m,\n                mar=mar,\n                periods_per_year=periods_per_year\n            )\n\n            if pd.notna(score):\n                scores[ticker] = float(score)\n\n        if len(scores) == 0:\n            daily_top[day] = [None] * top_n\n            continue\n\n        ranked = (\n            pd.Series(scores)\n            .sort_values(ascending=False)\n            .head(top_n)\n            .index\n            .tolist()\n        )\n\n        row = [\n            f"{ticker} ({industry_etfs.get(ticker, \'\')})"\n            for ticker in ranked\n        ]\n\n        row += [None] * max(\n            0,\n            top_n - len(row)\n        )\n\n        daily_top[day] = row\n\n    out = pd.DataFrame.from_dict(\n        daily_top,\n        orient="index",\n        columns=[\n            f"Top {i+1}"\n            for i in range(top_n)\n        ]\n    )\n\n    out.index.name = "Date"\n    return out\n\n\n# SPY는 벤치마크이므로 업종 랭킹에서는 제외\nsector_data = data.drop(columns=["SPY"], errors="ignore").copy()\n\nprint("\\n📌 6개월 Sortino 상위 20 ETF (최근 10일, 10일선 이상):")\nsortino_ma10 = rank_sortino_ma_filter(\n    sector_data,\n    last_n_days=10,\n    ma_filter_days=10,\n    top_n=20\n)\ndisplay(sortino_ma10)\n\nprint("\\n📌 6개월 Sortino 상위 20 ETF (최근 10일, 20일선 이상):")\nsortino_ma20 = rank_sortino_ma_filter(\n    sector_data,\n    last_n_days=10,\n    ma_filter_days=20,\n    top_n=20\n)\ndisplay(sortino_ma20)\n\nprint("\\n📌 6개월 Sortino 상위 20 ETF (최근 10일, 10주(50일선) 이상):")\nsortino_ma50 = rank_sortino_ma_filter(\n    sector_data,\n    last_n_days=10,\n    ma_filter_days=50,\n    top_n=20\n)\ndisplay(sortino_ma50)\n\n\n# ============================================================\n# 10. 최종 분석\n#     6개월 Sortino 10일선 이상 ETF 기준\n#     30일 초과 이격도 + 최근 247거래일 97% 초과 이격도\n#\n# 계산 기준:\n# - 30일 초과 이격도 = (현재가 / MA30 - 1) * 100\n# - 최근247거래일97구간초과이격도 = 최근 247거래일 30일 초과 이격도의 97% 분위수\n# - 97구간대비현재위치 = 현재30일초과이격도 / 최근247거래일97구간초과이격도 * 100\n#\n# 표는 한글, 그래프는 영문 제목만 사용해서 Matplotlib 한글 폰트 경고를 방지\n# ============================================================\n\n\ndef _extract_ticker_from_label(x):\n    """\'SOXX (Semiconductors)\' 형태에서 SOXX만 추출."""\n    if pd.isna(x):\n        return None\n    return str(x).split(" ")[0].strip()\n\n\ndef build_sortino_ma10_gap247_p97_summary(\n    close_df: pd.DataFrame,\n    sortino_table: pd.DataFrame,\n    industry_map: dict,\n    ma_days: int = 30,\n    lookback_days: int = 247,\n    percentile: float = 0.97,\n    top_n: int = 20,\n):\n    latest_row = sortino_table.iloc[-1].dropna().tolist()\n    tickers = [_extract_ticker_from_label(x) for x in latest_row]\n    tickers = [x for x in tickers if x in close_df.columns]\n\n    if top_n is not None:\n        tickers = tickers[:top_n]\n\n    rows = []\n\n    for rank_no, ticker in enumerate(tickers, start=1):\n        price = close_df[ticker].dropna()\n        if len(price) < ma_days + 20:\n            continue\n\n        ma30 = price.rolling(ma_days).mean()\n        gap_excess = (price / ma30 - 1) * 100\n        gap_excess = gap_excess.dropna()\n\n        if len(gap_excess) < 20:\n            continue\n\n        hist = gap_excess.tail(lookback_days)\n        current_excess = float(gap_excess.iloc[-1])\n        p97_excess = float(hist.quantile(percentile))\n\n        if pd.notna(p97_excess) and p97_excess != 0:\n            heat_ratio = current_excess / p97_excess * 100\n        else:\n            heat_ratio = np.nan\n\n        rows.append({\n            "Sortino순위": rank_no,\n            "Ticker": ticker,\n            "Industry": industry_map.get(ticker, ""),\n            "Date": gap_excess.index[-1].date(),\n            "현재30일초과이격도": round(current_excess, 2),\n            "최근247거래일97구간초과이격도": round(p97_excess, 2),\n            "97구간대비현재위치": round(heat_ratio, 1) if pd.notna(heat_ratio) else np.nan,\n            "사용거래일수": len(hist),\n        })\n\n    out = pd.DataFrame(rows)\n\n    if not out.empty:\n        out = out[[\n            "Sortino순위",\n            "Ticker",\n            "Industry",\n            "Date",\n            "현재30일초과이격도",\n            "최근247거래일97구간초과이격도",\n            "97구간대비현재위치",\n            "사용거래일수",\n        ]]\n\n    return out\n\n\ndef plot_sortino_ma10_gap247_p97_graphs(\n    close_df: pd.DataFrame,\n    summary_df: pd.DataFrame,\n    ma_days: int = 30,\n    lookback_days: int = 247,\n    figsize=(16, 4),\n    bar_alpha: float = 0.15,\n):\n    if summary_df.empty:\n        print("그래프로 출력할 ETF가 없습니다.")\n        return\n\n    for _, row in summary_df.iterrows():\n        ticker = row["Ticker"]\n        industry = row["Industry"]\n\n        price = close_df[ticker].dropna()\n        ma30 = price.rolling(ma_days).mean()\n        gap_excess = (price / ma30 - 1) * 100\n\n        plot_df = pd.DataFrame({\n            "Price": price,\n            "MA30": ma30,\n            "GapExcess30": gap_excess,\n        }).dropna()\n\n        if plot_df.empty:\n            continue\n\n        fig, ax1 = plt.subplots(figsize=figsize)\n        ax2 = ax1.twinx()\n\n        # 오른쪽 축: 30일 초과 이격도 막대\n        ax2.bar(\n            plot_df.index,\n            plot_df["GapExcess30"],\n            alpha=bar_alpha,\n            width=1.5,\n            label="GapExcess30",\n            zorder=1,\n        )\n\n        # 97% 구간 기준선\n        p97 = row["최근247거래일97구간초과이격도"]\n        if pd.notna(p97):\n            ax2.axhline(\n                p97,\n                linestyle="--",\n                linewidth=1.2,\n                label="P97_247D",\n                zorder=2,\n            )\n\n        # 왼쪽 축을 앞으로 가져오기\n        ax1.set_zorder(ax2.get_zorder() + 1)\n        ax1.patch.set_visible(False)\n\n        # 왼쪽 축: 가격 + MA30\n        ax1.plot(\n            plot_df.index,\n            plot_df["Price"],\n            linewidth=2.8,\n            label=ticker,\n            zorder=10,\n        )\n\n        ax1.plot(\n            plot_df.index,\n            plot_df["MA30"],\n            linewidth=2.4,\n            label="MA30",\n            zorder=9,\n        )\n\n        ax1.grid(True, alpha=0.25, zorder=0)\n\n        # ------------------------------------------------------------\n        # 제목/수치 정보는 그래프 안쪽 좌측 상단에 표시\n        # - 범례와 제목이 겹치지 않도록 set_title은 사용하지 않음\n        # - 그래프 텍스트는 영문만 사용해서 Matplotlib 한글 폰트 경고 방지\n        # ------------------------------------------------------------\n        info_text_1 = f"#{int(row[\'Sortino순위\'])} {ticker} | {industry}"\n        info_text_2 = (\n            f"GapExcess30={row[\'현재30일초과이격도\']:.2f} | "\n            f"P97_247D={row[\'최근247거래일97구간초과이격도\']:.2f} | "\n            f"Heat={row[\'97구간대비현재위치\']:.1f}"\n        )\n\n        ax1.text(\n            0.01,\n            0.96,\n            info_text_1,\n            transform=ax1.transAxes,\n            fontsize=12,\n            fontweight="bold",\n            va="top",\n            ha="left",\n            bbox=dict(facecolor="white", alpha=0.75, edgecolor="none"),\n            zorder=20,\n        )\n\n        ax1.text(\n            0.01,\n            0.88,\n            info_text_2,\n            transform=ax1.transAxes,\n            fontsize=10.5,\n            fontweight="bold",\n            va="top",\n            ha="left",\n            bbox=dict(facecolor="white", alpha=0.75, edgecolor="none"),\n            zorder=20,\n        )\n\n        ax1.set_ylabel("Price")\n        ax2.set_ylabel("Gap excess")\n\n        lines1, labels1 = ax1.get_legend_handles_labels()\n        lines2, labels2 = ax2.get_legend_handles_labels()\n\n        # 범례는 그래프 위쪽에 한 줄로 배치하되, 제목을 없앴기 때문에 겹치지 않음\n        ax1.legend(\n            lines2 + lines1,\n            labels2 + labels1,\n            loc="upper center",\n            bbox_to_anchor=(0.5, 1.10),\n            ncol=4,\n            frameon=False,\n            fontsize=10,\n        )\n\n        plt.tight_layout()\n        plt.show()\n\n\nsortino_ma10_gap247_p97_summary = build_sortino_ma10_gap247_p97_summary(\n    close_df=sector_data,\n    sortino_table=sortino_ma10,\n    industry_map=industry_etfs,\n    ma_days=30,\n    lookback_days=247,\n    percentile=0.97,\n    top_n=20,\n)\n\nprint("\\n📌 최종 분석: 미국 업종 ETF / 6개월 Sortino 10일선 이상 기준")\nprint(" - 현재30일초과이격도: (현재가 / MA30 - 1) * 100")\nprint(" - 최근247거래일97구간초과이격도: 최근 247거래일 기준 97% 분위수")\nprint(" - 97구간대비현재위치: 100 이상이면 최근 247거래일 97% 구간 초과")\ndisplay(sortino_ma10_gap247_p97_summary)\n\nplot_sortino_ma10_gap247_p97_graphs(\n    close_df=sector_data,\n    summary_df=sortino_ma10_gap247_p97_summary,\n    ma_days=30,\n    lookback_days=247,\n    figsize=(16, 4),\n    bar_alpha=0.15,\n)\n\n# ============================================================\n# 11. 4주 / 13주 / 26주 / 52주 이동평균 정배열 ETF\n#\n# 일봉 데이터 기준:\n# 4주  = 20거래일\n# 13주 = 65거래일\n# 26주 = 130거래일\n# 52주 = 260거래일\n#\n# 완전 정배열:\n# Price > MA20 > MA65 > MA130 > MA260\n#\n# 이평 정배열:\n# MA20 > MA65 > MA130 > MA260\n#\n# 추가:\n# - 정배열 시작일\n# - 현재까지 연속 유지 거래일\n# - 달력일 기준 유지기간\n# ============================================================\n\nMA_4W = 20\nMA_13W = 65\nMA_26W = 130\nMA_52W = 260\n\n\ndef _current_true_streak(mask: pd.Series):\n    """\n    최신일 기준 True가 연속으로 이어지는 거래일 수와 시작일 계산\n    """\n    mask = mask.dropna().astype(bool)\n\n    if mask.empty or not bool(mask.iloc[-1]):\n        return 0, pd.NaT\n\n    arr = mask.to_numpy()\n    false_positions = np.flatnonzero(~arr)\n\n    if len(false_positions) == 0:\n        start_pos = 0\n    else:\n        start_pos = false_positions[-1] + 1\n\n    streak_days = len(mask) - start_pos\n    start_date = mask.index[start_pos]\n\n    return int(streak_days), start_date\n\n\ndef get_us_etf_weekly_ma_alignment(\n    price_df: pd.DataFrame,\n    industry_map: dict\n) -> pd.DataFrame:\n    """\n    미국 ETF별 최신 유효 시점에서\n    4주(20일), 13주(65일), 26주(130일), 52주(260일)\n    이동평균 정배열 여부와 현재 연속 유지기간을 계산합니다.\n    """\n\n    price_df = price_df.sort_index().copy()\n\n    ma4 = price_df.rolling(\n        window=MA_4W,\n        min_periods=MA_4W\n    ).mean()\n\n    ma13 = price_df.rolling(\n        window=MA_13W,\n        min_periods=MA_13W\n    ).mean()\n\n    ma26 = price_df.rolling(\n        window=MA_26W,\n        min_periods=MA_26W\n    ).mean()\n\n    ma52 = price_df.rolling(\n        window=MA_52W,\n        min_periods=MA_52W\n    ).mean()\n\n    rows = []\n\n    for ticker in price_df.columns:\n\n        # SPY는 벤치마크이므로 정배열 업종 리스트에서 제외\n        if ticker == "SPY":\n            continue\n\n        temp = pd.DataFrame({\n            "Price": price_df[ticker],\n            "MA4W": ma4[ticker],\n            "MA13W": ma13[ticker],\n            "MA26W": ma26[ticker],\n            "MA52W": ma52[ticker],\n        }).dropna()\n\n        if temp.empty:\n            continue\n\n        # 날짜별 이평 정배열 상태\n        ma_mask = (\n            (temp["MA4W"] > temp["MA13W"])\n            & (temp["MA13W"] > temp["MA26W"])\n            & (temp["MA26W"] > temp["MA52W"])\n        )\n\n        # 날짜별 완전 정배열 상태\n        full_mask = (\n            (temp["Price"] > temp["MA4W"])\n            & ma_mask\n        )\n\n        latest_date = temp.index[-1]\n        row = temp.iloc[-1]\n\n        ma_alignment = bool(ma_mask.iloc[-1])\n        full_alignment = bool(full_mask.iloc[-1])\n\n        ma_streak_days, ma_start_date = _current_true_streak(ma_mask)\n        full_streak_days, full_start_date = _current_true_streak(full_mask)\n\n        ma_calendar_days = (\n            (latest_date - ma_start_date).days + 1\n            if ma_alignment and pd.notna(ma_start_date)\n            else 0\n        )\n\n        full_calendar_days = (\n            (latest_date - full_start_date).days + 1\n            if full_alignment and pd.notna(full_start_date)\n            else 0\n        )\n\n        gap_price_4w = (\n            row["Price"] / row["MA4W"] - 1\n        ) * 100\n\n        gap_4w_13w = (\n            row["MA4W"] / row["MA13W"] - 1\n        ) * 100\n\n        gap_13w_26w = (\n            row["MA13W"] / row["MA26W"] - 1\n        ) * 100\n\n        gap_26w_52w = (\n            row["MA26W"] / row["MA52W"] - 1\n        ) * 100\n\n        alignment_strength = (\n            gap_price_4w\n            + gap_4w_13w\n            + gap_13w_26w\n            + gap_26w_52w\n        )\n\n        rows.append({\n            "Ticker": ticker,\n            "Industry": industry_map.get(ticker, ""),\n            "Date": latest_date.date(),\n\n            "Price": float(row["Price"]),\n            "MA4W": float(row["MA4W"]),\n            "MA13W": float(row["MA13W"]),\n            "MA26W": float(row["MA26W"]),\n            "MA52W": float(row["MA52W"]),\n\n            "Price>4W": bool(row["Price"] > row["MA4W"]),\n            "4W>13W": bool(row["MA4W"] > row["MA13W"]),\n            "13W>26W": bool(row["MA13W"] > row["MA26W"]),\n            "26W>52W": bool(row["MA26W"] > row["MA52W"]),\n\n            "MA_Alignment": ma_alignment,\n            "Full_Alignment": full_alignment,\n\n            "MA_Alignment_Start": (\n                ma_start_date.date()\n                if ma_alignment and pd.notna(ma_start_date)\n                else None\n            ),\n            "MA_Alignment_TradingDays": ma_streak_days,\n            "MA_Alignment_CalendarDays": ma_calendar_days,\n\n            "Full_Alignment_Start": (\n                full_start_date.date()\n                if full_alignment and pd.notna(full_start_date)\n                else None\n            ),\n            "Full_Alignment_TradingDays": full_streak_days,\n            "Full_Alignment_CalendarDays": full_calendar_days,\n\n            "Price_4W_Gap(%)": float(gap_price_4w),\n            "4W_13W_Gap(%)": float(gap_4w_13w),\n            "13W_26W_Gap(%)": float(gap_13w_26w),\n            "26W_52W_Gap(%)": float(gap_26w_52w),\n            "Alignment_Strength": float(alignment_strength),\n        })\n\n    out = pd.DataFrame(rows)\n\n    if out.empty:\n        return out\n\n    return (\n        out\n        .sort_values(\n            by=[\n                "Full_Alignment",\n                "Full_Alignment_TradingDays",\n                "Alignment_Strength"\n            ],\n            ascending=[False, False, False]\n        )\n        .reset_index(drop=True)\n    )\n\n\n# ------------------------------------------------------------\n# 정배열 계산\n# ------------------------------------------------------------\n\nus_weekly_alignment_df = get_us_etf_weekly_ma_alignment(\n    price_df=data,\n    industry_map=industry_etfs\n)\n\n\nif us_weekly_alignment_df.empty:\n\n    print(\n        "\\n⚠️ 4주·13주·26주·52주 정배열을 계산할 수 있는 "\n        "충분한 ETF 데이터가 없습니다."\n    )\n\nelse:\n\n    # --------------------------------------------------------\n    # ① 완전 정배열\n    # Price > 4W > 13W > 26W > 52W\n    # --------------------------------------------------------\n\n    us_full_alignment_df = (\n        us_weekly_alignment_df[\n            us_weekly_alignment_df["Full_Alignment"]\n        ]\n        .copy()\n        .sort_values(\n            by=[\n                "Full_Alignment_TradingDays",\n                "Alignment_Strength"\n            ],\n            ascending=[False, False]\n        )\n        .reset_index(drop=True)\n    )\n\n    us_full_alignment_df.index += 1\n    us_full_alignment_df.index.name = "Rank"\n\n    print(\n        "\\n📌 미국 ETF 4주·13주·26주·52주 완전 정배열"\n        "\\n   Price > 4W > 13W > 26W > 52W"\n        "\\n   ※ 정배열 시작일과 연속 유지기간 포함"\n    )\n\n    if us_full_alignment_df.empty:\n        print("해당 ETF가 없습니다.")\n    else:\n        display(\n            us_full_alignment_df[\n                [\n                    "Ticker",\n                    "Industry",\n                    "Date",\n                    "Full_Alignment_Start",\n                    "Full_Alignment_TradingDays",\n                    "Full_Alignment_CalendarDays",\n                    "Price",\n                    "MA4W",\n                    "MA13W",\n                    "MA26W",\n                    "MA52W",\n                    "Price_4W_Gap(%)",\n                    "4W_13W_Gap(%)",\n                    "13W_26W_Gap(%)",\n                    "26W_52W_Gap(%)",\n                    "Alignment_Strength",\n                ]\n            ].style.format({\n                "Price": "{:,.2f}",\n                "MA4W": "{:,.2f}",\n                "MA13W": "{:,.2f}",\n                "MA26W": "{:,.2f}",\n                "MA52W": "{:,.2f}",\n                "Price_4W_Gap(%)": "{:+.2f}%",\n                "4W_13W_Gap(%)": "{:+.2f}%",\n                "13W_26W_Gap(%)": "{:+.2f}%",\n                "26W_52W_Gap(%)": "{:+.2f}%",\n                "Alignment_Strength": "{:.2f}",\n            })\n        )\n\n\n    # --------------------------------------------------------\n    # ② 이평 정배열\n    # 4W > 13W > 26W > 52W\n    # --------------------------------------------------------\n\n    us_ma_alignment_df = (\n        us_weekly_alignment_df[\n            us_weekly_alignment_df["MA_Alignment"]\n        ]\n        .copy()\n        .sort_values(\n            by=[\n                "MA_Alignment_TradingDays",\n                "Alignment_Strength"\n            ],\n            ascending=[False, False]\n        )\n        .reset_index(drop=True)\n    )\n\n    us_ma_alignment_df.index += 1\n    us_ma_alignment_df.index.name = "Rank"\n\n    print(\n        "\\n📌 미국 ETF 이동평균 정배열"\n        "\\n   4W > 13W > 26W > 52W"\n        "\\n   ※ 정배열 시작일과 연속 유지기간 포함"\n    )\n\n    if us_ma_alignment_df.empty:\n        print("해당 ETF가 없습니다.")\n    else:\n        display(\n            us_ma_alignment_df[\n                [\n                    "Ticker",\n                    "Industry",\n                    "Date",\n                    "MA_Alignment_Start",\n                    "MA_Alignment_TradingDays",\n                    "MA_Alignment_CalendarDays",\n                    "Price",\n                    "MA4W",\n                    "MA13W",\n                    "MA26W",\n                    "MA52W",\n                    "Price>4W",\n                    "Alignment_Strength",\n                ]\n            ].style.format({\n                "Price": "{:,.2f}",\n                "MA4W": "{:,.2f}",\n                "MA13W": "{:,.2f}",\n                "MA26W": "{:,.2f}",\n                "MA52W": "{:,.2f}",\n                "Alignment_Strength": "{:.2f}",\n            })\n        )\n\n\n    # --------------------------------------------------------\n    # ③ 전체 ETF 정배열 상태표\n    # --------------------------------------------------------\n\n    print("\\n📌 전체 미국 ETF 정배열 상태")\n\n    display(\n        us_weekly_alignment_df[\n            [\n                "Ticker",\n                "Industry",\n                "Date",\n                "MA_Alignment",\n                "MA_Alignment_Start",\n                "MA_Alignment_TradingDays",\n                "Full_Alignment",\n                "Full_Alignment_Start",\n                "Full_Alignment_TradingDays",\n                "Alignment_Strength",\n            ]\n        ].style.format({\n            "Alignment_Strength": "{:.2f}",\n        })\n    )\n\n\n    # --------------------------------------------------------\n    # ④ ETF 이름 + 유지기간 간단 출력\n    # --------------------------------------------------------\n\n    print(\n        "\\n🔥 완전 정배열 ETF "\n        "(Price > 4W > 13W > 26W > 52W)"\n    )\n\n    if len(us_full_alignment_df) > 0:\n\n        for i, (_, row) in enumerate(\n            us_full_alignment_df.iterrows(),\n            start=1\n        ):\n            print(\n                f"{i}. {row[\'Ticker\']} "\n                f"({row[\'Industry\']}) | "\n                f"{row[\'Full_Alignment_Start\']}부터 | "\n                f"{int(row[\'Full_Alignment_TradingDays\'])}거래일 유지"\n            )\n\n    else:\n        print("없음")\n\n\n    print(\n        "\\n📈 이평 정배열 ETF "\n        "(4W > 13W > 26W > 52W)"\n    )\n\n    if len(us_ma_alignment_df) > 0:\n\n        for i, (_, row) in enumerate(\n            us_ma_alignment_df.iterrows(),\n            start=1\n        ):\n            print(\n                f"{i}. {row[\'Ticker\']} "\n                f"({row[\'Industry\']}) | "\n                f"{row[\'MA_Alignment_Start\']}부터 | "\n                f"{int(row[\'MA_Alignment_TradingDays\'])}거래일 유지"\n            )\n\n    else:\n        print("없음")\n\n\n    # --------------------------------------------------------\n    # ⑤ 정배열 현황 요약\n    # --------------------------------------------------------\n\n    print(\n        f"\\n📊 미국 ETF 정배열 현황"\n        f"\\n- 완전 정배열: {len(us_full_alignment_df)}개"\n        f"\\n- 이평 정배열: {len(us_ma_alignment_df)}개"\n        f"\\n- 분석 가능 전체 ETF: {len(us_weekly_alignment_df)}개"\n    )\n'

def _tail_df(obj, n=None):
    if isinstance(obj, pd.DataFrame):
        return obj.tail(n).copy() if n else obj.copy()
    if isinstance(obj, pd.Series):
        return obj.tail(n).copy() if n else obj.copy()
    return obj


def _build_kr_gap_chart_data(ns):
    """Sortino 10주 조건의 과열도 차트를 숫자만 저장하도록 축약."""
    out = {}
    price_df = ns.get("etf_data")
    summary_df = ns.get("summary_df")
    if not isinstance(price_df, pd.DataFrame) or not isinstance(summary_df, pd.DataFrame):
        return out
    for _, row in summary_df.iterrows():
        sector = row.get("섹터")
        if sector not in price_df.columns:
            continue
        p = pd.to_numeric(price_df[sector], errors="coerce").dropna()
        if p.empty:
            continue
        ma30 = p.rolling(30).mean()
        gap30 = p / ma30 * 100
        z = pd.DataFrame({"Price": p, "MA30": ma30, "Gap30": gap30}).dropna().tail(320)
        if not z.empty:
            out[str(sector)] = z
    return out


def _compact_korea_sector_namespace(ns):
    """전체 원본 계산은 유지하되 GitHub에는 화면 재현에 필요한 숫자만 저장."""
    keep = [
        "mansfield_df", "mansfield_df_70", "momentum_df",
        "sortino_ma10", "sortino_ma20", "sortino_ma10w",
        "etr_ma10", "etr_ma20", "etr_ma10w",
        "six_month_summary", "breadth_summary", "latest_count_table",
        "weekly_alignment_df", "full_alignment_df", "ma_alignment_df",
        "summary_df", "summary", "yearly", "stats_table", "top12_df",
        "latest_candidates", "latest_date", "signal",
        "latest_crowd", "latest_ma120_breadth", "latest_ma120_count",
        "latest_ma120_valid", "reverse_breadth_signal",
    ]
    out = {}
    for k in keep:
        if k in ns:
            out[k] = ns[k]

    # 시계열은 필요한 컬럼/최근 표시 구간 중심으로 축약
    if isinstance(ns.get("crowding_series"), pd.Series):
        out["crowding_series"] = ns["crowding_series"].tail(520).copy()
    if isinstance(ns.get("sector_breadth"), pd.DataFrame):
        cols = [c for c in [
            "Above_MA10", "Above_MA20", "Above_MA50", "Above_MA120",
            "Above_MA10_Smooth", "Above_MA20_Smooth", "Above_MA50_Smooth", "Above_MA120_Smooth",
            "Breadth_Score", "Breadth_Score_MA5", "Breadth_Slope_5D", "Breadth_Slope_10D",
        ] if c in ns["sector_breadth"].columns]
        out["sector_breadth"] = ns["sector_breadth"][cols].tail(520).copy()

    # 52주 전략 시계열/거래기록
    for k in ["strategy_live", "kospi_live", "strategy_dd", "kospi_dd"]:
        if isinstance(ns.get(k), pd.Series):
            out[k] = ns[k].copy()
    if isinstance(ns.get("bt_trades"), pd.DataFrame):
        out["bt_trades"] = ns["bt_trades"].tail(100).copy()
    if isinstance(ns.get("live_holdings"), pd.DataFrame):
        out["live_holdings"] = ns["live_holdings"].tail(120).copy()

    # 6개월 리더/래거드 표는 원본 ret6m 전체 대신 최신 행만 저장
    if isinstance(ns.get("ret6m"), pd.DataFrame) and len(ns["ret6m"]):
        try:
            latest = ns["ret6m"].dropna(how="all").iloc[-1].dropna().sort_values(ascending=False)
            out["leaders_6m"] = latest.head(10).rename("6M Return").to_frame()
            out["laggards_6m"] = latest.tail(10).sort_values().rename("6M Return").to_frame()
        except Exception:
            pass

    out["gap_chart_data"] = _build_kr_gap_chart_data(ns)
    return out


def _kr_display_event(obj):
    """Convert a Colab display() object into a compact serializable event."""
    try:
        if obj.__class__.__name__ == "Styler" and hasattr(obj, "to_html"):
            return {"type": "html", "html": obj.to_html()}
    except Exception:
        pass
    if isinstance(obj, pd.Series):
        return {"type": "table", "data": obj.to_frame()}
    if isinstance(obj, pd.DataFrame):
        return {"type": "table", "data": obj.copy()}
    try:
        return {"type": "text", "text": str(obj) + "\n"}
    except Exception:
        return None


def run_korea_sector(excel_bytes):
    """
    User's Colab source runs almost verbatim.
    No IPython/Colab dependency: display(), print(), plt.show() are captured as ordered events.
    GitHub stores text/tables/chart coordinates only, not screenshot images in normal cases.
    """
    src = KR_SECTOR_SRC
    events = []
    diagnostics = io.StringIO()

    def _append_text(txt):
        if not txt:
            return
        if events and events[-1].get("type") == "text":
            events[-1]["text"] += txt
        else:
            events.append({"type": "text", "text": txt})

    def _print(*args, sep=" ", end="\n", file=None, flush=False):
        try:
            txt = sep.join(str(x) for x in args) + end
        except Exception:
            txt = " ".join(repr(x) for x in args) + end
        _append_text(txt)

    def _display(obj):
        ev = _kr_display_event(obj)
        if ev is not None:
            events.append(ev)

    old_show = plt.show
    def _show(*args, **kwargs):
        try:
            fig = plt.gcf()
            marker = _figure_marker(fig)
            if marker is not None:
                events.append({"type": "figure", "figure": marker})
            plt.close(fig)
        except Exception:
            pass

    plt.show = _show
    ns = {"display": _display, "print": _print, "EXCEL_BYTES": excel_bytes}
    try:
        with contextlib.redirect_stderr(diagnostics):
            exec(src, ns, ns)
        payload = {"colab_events": events, "event_count": len(events)}
        return True, payload, diagnostics.getvalue()[-12000:], [], []
    except Exception:
        tb = traceback.format_exc()
        diagnostics.write("\n" + tb)
        _append_text("\n❌ 계산 오류\n" + tb)
        payload = {"colab_events": events}
        return False, payload, diagnostics.getvalue()[-20000:], [], []
    finally:
        plt.show = old_show
        plt.close("all")


def _render_static_df(df):
    if not isinstance(df, pd.DataFrame):
        return
    # Similar to notebook display: static HTML table, not an interactive spreadsheet grid.
    try:
        html_table = df.to_html(max_rows=80, max_cols=30, border=0, classes="colab-static-table")
        st.markdown(f'<div class="colab-table-wrap">{html_table}</div>', unsafe_allow_html=True)
    except Exception:
        st.write(df)


def render_korea_sector_colab(payload):
    if not isinstance(payload, dict):
        return
    events = payload.get("colab_events") or []
    st.markdown("""
    <style>
    .colab-output{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;white-space:pre-wrap;line-height:1.48;
      background:transparent;border:0;padding:2px 0 8px 0;margin:0;color:inherit;font-size:.92rem}
    .colab-table-wrap{overflow-x:auto;margin:4px 0 18px 0}
    table.colab-static-table{border-collapse:collapse;font-size:.88rem;white-space:nowrap;background:transparent}
    table.colab-static-table th,table.colab-static-table td{border:1px solid rgba(128,128,128,.28);padding:5px 8px;text-align:right}
    table.colab-static-table th{font-weight:700;background:rgba(128,128,128,.08)}
    </style>
    """, unsafe_allow_html=True)
    for ev in events:
        typ = ev.get("type") if isinstance(ev, dict) else None
        if typ == "text":
            txt = ev.get("text", "")
            if txt.strip():
                import html as _html
                st.markdown(f'<pre class="colab-output">{_html.escape(txt)}</pre>', unsafe_allow_html=True)
        elif typ == "table":
            _render_static_df(ev.get("data"))
        elif typ == "html":
            h = ev.get("html", "")
            if h:
                st.markdown(f'<div class="colab-table-wrap">{h}</div>', unsafe_allow_html=True)
        elif typ == "figure":
            _render_saved_fig(ev.get("figure"))


def render_korea_sector_compact(ns):
    # Backward compatibility: new result = Colab-style events. Old compact result still opens if present.
    if isinstance(ns, dict) and ns.get("colab_events") is not None:
        render_korea_sector_colab(ns)
        return
    if not isinstance(ns, dict):
        return
    st.info("이 결과는 이전 버전 저장본입니다. 관리자에서 엑셀을 한 번 다시 계산하면 구글 코랩형 출력으로 바뀝니다.")
    for key, title in [
        ("mansfield_df_70","Mansfield RS ≥ 70"), ("six_month_summary","6개월 수익률 · KOSPI 대비 상대수익률"),
        ("momentum_df","6개월 변동성 조정 모멘텀 Top 20"), ("sortino_ma10","Sortino · 10일선 이상"),
        ("sortino_ma20","Sortino · 20일선 이상"), ("sortino_ma10w","Sortino · 10주선 이상")]:
        df=ns.get(key)
        if isinstance(df,pd.DataFrame) and not df.empty:
            st.markdown(f"**{title}**")
            _render_static_df(df)


JP_TW_MARKET_SRC = '# ================================================================\n# JAPAN + TAIWAN SECTOR / THEME MONITOR - v6.1 DAILY-FIRST + PEER GROUP EXPANSION\n# Google Colab: paste the entire text into ONE code cell and run.\n# Core: Yahoo 1d RAW Close for BOTH current quote and previous-session close.\n# Only stocks with a missing daily quote/previous-close use TWSE MIS (Taiwan)\n# and Yahoo 5m -> 15m (on-demand fallback), never mandatory for daily success.\n# Current-day Yahoo 1d is an UNFINISHED candle until the session ends; mark provisional.\n# All stocks stay visible in Excel; unverifiable observations are excluded from rankings.\n# ================================================================\n\nimport time\nimport math\nfrom datetime import datetime, timedelta, date\nfrom zoneinfo import ZoneInfo\nimport numpy as np\nimport pandas as pd\nimport matplotlib.pyplot as plt\nimport requests\nimport yfinance as yf\n\nLOOKBACK_PERIOD = "4mo"\nEXPORT_EXCEL = False\nEXCEL_FILENAME = "japan_taiwan_market_monitor_v6_daily_first.xlsx"\nBATCH_SIZE = 10\nMAX_LAG_MIN = 60   # applies ONLY to intraday fallback, not to Yahoo daily prices\nMAX_SINGLE_RETRIES = 18  # maximum individual retries per data type\nMAX_TOTAL_SINGLE_CALLS = 55  # bound retries to avoid prolonged Yahoo-wide outage\nSINGLE_FETCH_CALLS = 0\nSINGLE_RETRY_SLEEP_SEC = 0.35\nDAILY_ANCHOR_REPAIR_LIMIT = 35\nALLOW_FINISHED_DAILY_REFERENCE = True  # history-only rows are labeled, not used as current live quote\nMIN_THEME_COVERAGE = 0.80   # high-confidence rank/signals only. The overview charts show all themes with observations.\nSHOW_CHARTS = True\nRUN_NOW_UTC = datetime.now(ZoneInfo("UTC"))\nRETRY_LOG = []\nW_DAILY, W_5D, W_20D, W_BREADTH = 0.4, 0.3, 0.2, 0.1\n\nSTOCKS = {\'Japan - MLCC / Components\': {\'Murata\': \'6981.T\',\n                               \'TDK\': \'6762.T\',\n                               \'Taiyo Yuden\': \'6976.T\',\n                               \'Kyocera\': \'6971.T\'},\n \'Japan - Semiconductor Equipment\': {\'Tokyo Electron\': \'8035.T\',\n                                     \'SCREEN Holdings\': \'7735.T\',\n                                     \'Kokusai Electric\': \'6525.T\',\n                                     \'Shibaura Mechatronics\': \'6590.T\',\n                                     \'Lasertec\': \'6920.T\'},\n \'Japan - Semiconductor Test\': {\'Advantest\': \'6857.T\', \'Micronics Japan\': \'6871.T\'},\n \'Japan - Advanced Packaging / Back-End\': {\'DISCO\': \'6146.T\', \'TOWA\': \'6315.T\', \'Tokyo Seimitsu\': \'7729.T\'},\n \'Japan - Optical / Cable\': {\'Fujikura\': \'5803.T\',\n                             \'Furukawa Electric\': \'5801.T\',\n                             \'Sumitomo Electric\': \'5802.T\',\n                             \'SEIKOH GIKEN\': \'6834.T\',\n                             \'Kohoku Kogyo\': \'6524.T\'},\n \'Japan - Semiconductor Materials\': {\'Shin-Etsu Chemical\': \'4063.T\',\n                                     \'SUMCO\': \'3436.T\',\n                                     \'Resonac\': \'4004.T\',\n                                     \'Mitsui Mining & Smelting\': \'5706.T\',\n                                     \'Tokyo Ohka Kogyo\': \'4186.T\',\n                                     \'JX Advanced Metals\': \'5016.T\',\n                                     \'MEC\': \'4971.T\',\n                                     \'MARUWA\': \'5344.T\',\n                                     \'Sumitomo Bakelite\': \'4203.T\',\n                                     \'Tri Chemical Laboratories\': \'4369.T\',\n                                     \'Central Glass\': \'4044.T\'},\n \'Japan - AI Substrate / PCB\': {\'Ibiden\': \'4062.T\',\n                                \'Ajinomoto\': \'2802.T\',\n                                \'Meiko Electronics\': \'6787.T\',\n                                \'Mitsubishi Gas Chemical\': \'4182.T\',\n                                \'Nitto Boseki\': \'3110.T\'},\n \'Japan - Memory\': {\'Kioxia\': \'285A.T\'},\n \'Japan - ASIC / SoC\': {\'Socionext\': \'6526.T\'},\n \'Japan - Power Semiconductor\': {\'ROHM\': \'6963.T\',\n                                 \'Mitsubishi Electric\': \'6503.T\',\n                                 \'Fuji Electric\': \'6504.T\',\n                                 \'Renesas\': \'6723.T\'},\n \'Japan - Data Center Power / Cooling\': {\'Hitachi\': \'6501.T\', \'Daikin\': \'6367.T\', \'Nidec\': \'6594.T\'},\n \'Taiwan - Foundry / IC\': {\'TSMC\': \'2330.TW\', \'UMC\': \'2303.TW\', \'MediaTek\': \'2454.TW\', \'PSMC\': \'6770.TW\'},\n \'Taiwan - Memory\': {\'Nanya Technology\': \'2408.TW\', \'Winbond\': \'2344.TW\', \'Macronix\': \'2337.TW\'},\n \'Taiwan - OSAT / Packaging\': {\'ASE Technology\': \'3711.TW\', \'ChipMOS\': \'8150.TW\', \'Powertech\': \'6239.TW\'},\n \'Taiwan - AI Server ODM\': {\'Quanta\': \'2382.TW\',\n                            \'Wiwynn\': \'6669.TW\',\n                            \'Wistron\': \'3231.TW\',\n                            \'Hon Hai\': \'2317.TW\',\n                            \'Inventec\': \'2356.TW\',\n                            \'Gigabyte\': \'2376.TW\'},\n \'Taiwan - PCB / Substrate\': {\'Unimicron\': \'3037.TW\',\n                              \'Kinsus\': \'3189.TW\',\n                              \'Zhen Ding\': \'4958.TW\',\n                              \'Compeq\': \'2313.TW\',\n                              \'Tripod\': \'3044.TW\',\n                              \'Elite Material\': \'2383.TW\',\n                              \'Gold Circuit Electronics\': \'2368.TW\',\n                              \'Nan Ya PCB\': \'8046.TW\'},\n \'Taiwan - Network\': {\'Accton\': \'2345.TW\', \'Wistron NeWeb\': \'6285.TW\', \'Sercomm\': \'5388.TW\'},\n \'Taiwan - Optical / CPO\': {\'LandMark Optoelectronics\': \'3081.TWO\',\n                            \'LuxNet\': \'4979.TWO\',\n                            \'FOCI\': \'3363.TWO\',\n                            \'Browave\': \'3163.TWO\',\n                            \'EZconn\': \'6442.TW\'},\n \'Taiwan - Server Power\': {\'Delta Electronics\': \'2308.TW\',\n                           \'Lite-On\': \'2301.TW\',\n                           \'Chicony Power\': \'6412.TW\',\n                           \'AcBel\': \'6282.TW\'},\n \'Taiwan - Advanced Cooling\': {\'Auras Technology\': \'3324.TWO\',\n                               \'Asia Vital Components\': \'3017.TW\',\n                               \'Jentech Precision\': \'3653.TW\',\n                               \'Fositek\': \'6805.TW\',\n                               \'Sunon\': \'2421.TW\',\n                               \'Kaori\': \'8996.TW\',\n                               \'Kenmec\': \'6125.TWO\'},\n \'Taiwan - Semiconductor Equipment\': {\'Gudeng Precision\': \'3680.TWO\',\n                                      \'Scientech\': \'3583.TW\',\n                                      \'Grand Process\': \'3131.TWO\',\n                                      \'GPM\': \'5443.TWO\'},\n \'Taiwan - Semiconductor Test\': {\'WinWay\': \'6515.TW\',\n                                 \'MPI\': \'6223.TWO\',\n                                 \'CHPT\': \'6510.TWO\',\n                                 \'CCP Contact Probes\': \'6217.TWO\',\n                                 \'KYEC\': \'2449.TW\'},\n \'Taiwan - ASIC / Custom Silicon\': {\'Global Unichip\': \'3443.TW\',\n                                    \'Alchip\': \'3661.TW\',\n                                    \'Faraday Technology\': \'3035.TW\',\n                                    \'ASPEED\': \'5274.TWO\',\n                                    \'Realtek\': \'2379.TW\',\n                                    \'Novatek\': \'3034.TW\'},\n \'Taiwan - MLCC / Components\': {\'Yageo\': \'2327.TW\', \'Walsin Technology\': \'2492.TW\', \'Holy Stone\': \'3026.TW\'},\n \'Taiwan - Server Components\': {\'Lotes\': \'3533.TW\', \'King Slide\': \'2059.TW\'},\n \'Japan - BBU / Battery\': {\'Panasonic Holdings\': \'6752.T\'},\n \'Japan - AI Power\': {\'Shindengen Electric\': \'6844.T\'},\n \'Japan - Inspection / Measurement\': {\'Keyence\': \'6861.T\'},\n \'Taiwan - BBU / Battery\': {\'Dynapack\': \'3211.TWO\'},\n \'Taiwan - Inspection / Measurement\': {\'Chroma ATE\': \'2360.TW\'}}\n\nGLOBAL_THEMES = {\'MLCC / Electronic Components\': [\'Murata\',\n                                  \'TDK\',\n                                  \'Taiyo Yuden\',\n                                  \'Kyocera\',\n                                  \'Yageo\',\n                                  \'Walsin Technology\',\n                                  \'Holy Stone\'],\n \'Wafer Fab Equipment\': [\'Tokyo Electron\',\n                         \'SCREEN Holdings\',\n                         \'Kokusai Electric\',\n                         \'Shibaura Mechatronics\',\n                         \'Lasertec\',\n                         \'Gudeng Precision\',\n                         \'Scientech\',\n                         \'Grand Process\'],\n \'AI Semiconductor Test\': [\'Advantest\',\n                           \'Micronics Japan\',\n                           \'WinWay\',\n                           \'MPI\',\n                           \'CHPT\',\n                           \'CCP Contact Probes\',\n                           \'KYEC\'],\n \'Advanced Packaging / Back-End\': [\'DISCO\',\n                                   \'TOWA\',\n                                   \'Tokyo Seimitsu\',\n                                   \'ASE Technology\',\n                                   \'ChipMOS\',\n                                   \'Powertech\',\n                                   \'Shibaura Mechatronics\',\n                                   \'KYEC\',\n                                   \'Scientech\',\n                                   \'GPM\',\n                                   \'Grand Process\'],\n \'Memory\': [\'Kioxia\', \'Nanya Technology\', \'Winbond\', \'Macronix\'],\n \'Custom ASIC / SoC\': [\'Socionext\',\n                       \'Global Unichip\',\n                       \'Alchip\',\n                       \'Faraday Technology\',\n                       \'ASPEED\',\n                       \'MediaTek\',\n                       \'Realtek\',\n                       \'Novatek\'],\n \'AI Server\': [\'Quanta\', \'Wiwynn\', \'Wistron\', \'Hon Hai\', \'Inventec\', \'Gigabyte\'],\n \'PCB / Substrate\': [\'Ibiden\',\n                     \'Ajinomoto\',\n                     \'Meiko Electronics\',\n                     \'Unimicron\',\n                     \'Kinsus\',\n                     \'Zhen Ding\',\n                     \'Compeq\',\n                     \'Tripod\',\n                     \'Elite Material\',\n                     \'Gold Circuit Electronics\',\n                     \'Nan Ya PCB\',\n                     \'Mitsubishi Gas Chemical\',\n                     \'Nitto Boseki\'],\n \'Optical / CPO\': [\'Fujikura\',\n                   \'Furukawa Electric\',\n                   \'Sumitomo Electric\',\n                   \'SEIKOH GIKEN\',\n                   \'Kohoku Kogyo\',\n                   \'LandMark Optoelectronics\',\n                   \'LuxNet\',\n                   \'FOCI\',\n                   \'Browave\',\n                   \'EZconn\'],\n \'Network\': [\'Accton\', \'Wistron NeWeb\', \'Sercomm\'],\n \'Power Semiconductor\': [\'ROHM\', \'Mitsubishi Electric\', \'Fuji Electric\', \'Renesas\'],\n \'Data Center Power\': [\'Hitachi\',\n                       \'Nidec\',\n                       \'Delta Electronics\',\n                       \'Lite-On\',\n                       \'Chicony Power\',\n                       \'AcBel\',\n                       \'Shindengen Electric\'],\n \'Data Center Cooling\': [\'Daikin\',\n                         \'Auras Technology\',\n                         \'Asia Vital Components\',\n                         \'Jentech Precision\',\n                         \'Fositek\',\n                         \'Sunon\',\n                         \'Kaori\',\n                         \'Kenmec\'],\n \'Foundry / IC\': [\'TSMC\', \'UMC\', \'MediaTek\', \'PSMC\'],\n \'Semiconductor Materials\': [\'Shin-Etsu Chemical\',\n                             \'SUMCO\',\n                             \'Resonac\',\n                             \'Mitsui Mining & Smelting\',\n                             \'Tokyo Ohka Kogyo\',\n                             \'JX Advanced Metals\',\n                             \'MEC\',\n                             \'MARUWA\',\n                             \'Sumitomo Bakelite\',\n                             \'Tri Chemical Laboratories\',\n                             \'Central Glass\'],\n \'Server Components\': [\'Lotes\', \'King Slide\'],\n \'BBU / AI Server Battery\': [\'Panasonic Holdings\', \'Murata\', \'TDK\', \'Dynapack\', \'Delta Electronics\'],\n \'Inspection / Measurement\': [\'Lasertec\', \'Keyence\', \'Chroma ATE\']}\n\nKOREA_WATCHLIST = {\'MLCC / Electronic Components\': \'Samsung Electro-Mechanics, Samwha Capacitor\',\n \'Wafer Fab Equipment\': \'TES, PSK, Jusung Engineering, Eugene Technology, HPSP, Wonik IPS, EO Technics\',\n \'AI Semiconductor Test\': \'ISC, MegaTouch, TFE, Leeno Industrial, Micro Contact Solution, OKins Electronics\',\n \'Advanced Packaging / Back-End\': \'Hanmi Semiconductor, HanYang Digitech, Hana Micron, Nepes Ark, TFE\',\n \'Memory\': \'Samsung Electronics, SK hynix\',\n \'Custom ASIC / SoC\': \'ISC, TFE, Samsung Electronics\',\n \'AI Server\': \'Samsung Electronics, SK hynix, Samsung Electro-Mechanics, Isu Petasys\',\n \'PCB / Substrate\': \'Korea Circuit, Daeduck Electronics, Isu Petasys, Samsung Electro-Mechanics\',\n \'Optical / CPO\': \'RF Materials, OE Solutions, Wooriro, TFE\',\n \'Network\': \'Isu Petasys, Daeduck Electronics, RF Materials, OE Solutions\',\n \'Power Semiconductor\': \'DB HiTek, KEC, RFHIC-related names\',\n \'Data Center Power\': \'HD Hyundai Electric, Hyosung Heavy Industries, LS ELECTRIC, LS, Iljin Electric, Gaon \'\n                      \'Cable\',\n \'Data Center Cooling\': \'GST, HVAC / liquid-cooling related Korea names\',\n \'Foundry / IC\': \'Samsung Electronics, DB HiTek\',\n \'Semiconductor Materials\': \'ENF Technology, Soulbrain, Hansol Chemical, Dongjin Semichem\',\n \'Server Components\': \'Samsung Electro-Mechanics, Daeduck Electronics, Isu Petasys\',\n \'BBU / AI Server Battery\': \'Samsung SDI, LG Energy Solution, SoluM, Sangsin EDP, Shinheung SEC, Powernet, \'\n                            \'LS Materials, Vinatech\',\n \'Inspection / Measurement\': \'Park Systems, Koh Young, Nextin\'}\n\nSPECIAL_WATCH = {\'AI_TEST_CHAIN\': [\'Advantest\',\n                   \'Micronics Japan\',\n                   \'WinWay\',\n                   \'MPI\',\n                   \'CHPT\',\n                   \'CCP Contact Probes\',\n                   \'KYEC\'],\n \'CUSTOM_ASIC_CHAIN\': [\'Socionext\',\n                       \'Global Unichip\',\n                       \'Alchip\',\n                       \'Faraday Technology\',\n                       \'ASPEED\',\n                       \'MediaTek\'],\n \'OPTICAL_CPO_CHAIN\': [\'Fujikura\',\n                       \'Furukawa Electric\',\n                       \'Sumitomo Electric\',\n                       \'SEIKOH GIKEN\',\n                       \'Kohoku Kogyo\',\n                       \'LandMark Optoelectronics\',\n                       \'LuxNet\',\n                       \'FOCI\',\n                       \'Browave\',\n                       \'EZconn\'],\n \'AI_COOLING_CHAIN\': [\'Daikin\',\n                      \'Auras Technology\',\n                      \'Asia Vital Components\',\n                      \'Jentech Precision\',\n                      \'Fositek\',\n                      \'Sunon\',\n                      \'Kaori\'],\n \'MLCC_CHAIN\': [\'Murata\', \'TDK\', \'Taiyo Yuden\', \'Kyocera\', \'Yageo\', \'Walsin Technology\'],\n \'PCB_SUBSTRATE_CHAIN\': [\'Ibiden\',\n                         \'Ajinomoto\',\n                         \'Meiko Electronics\',\n                         \'Unimicron\',\n                         \'Kinsus\',\n                         \'Zhen Ding\',\n                         \'Compeq\',\n                         \'Tripod\',\n                         \'Elite Material\',\n                         \'Gold Circuit Electronics\',\n                         \'Nan Ya PCB\']}\n\n\n# ========== 1) METADATA ===========\ninfo = {}\ncompany_to_ticker = {}\nfor sector, companies in STOCKS.items():\n    for company, ticker in companies.items():\n        country = \'Japan\' if ticker.endswith(\'.T\') else \'Taiwan\'\n        info[ticker] = dict(Country=country, Sector=sector, Company=company)\n        company_to_ticker[company] = ticker\nall_tickers = list(info)\nprint(\'Selected universe:\', len(all_tickers), \'stocks\')\n\n\ndef slices(xs, k):\n    for i in range(0, len(xs), k):\n        yield xs[i:i+k]\n\n\ndef unpack_field(raw, field, requested):\n    """yfinance MultiIndex orientation differs by version; normalize either one."""\n    if raw is None or raw.empty:\n        return pd.DataFrame()\n    if isinstance(raw.columns, pd.MultiIndex):\n        if field in raw.columns.get_level_values(0):\n            out = raw[field].copy()\n        elif field in raw.columns.get_level_values(1):\n            out = raw.xs(field, axis=1, level=1).copy()\n        else:\n            return pd.DataFrame()\n        if isinstance(out, pd.Series):\n            out = out.to_frame()\n    elif field in raw.columns and len(requested) == 1:\n        out = raw[[field]].rename(columns={field: requested[0]})\n    else:\n        return pd.DataFrame()\n    return out.apply(pd.to_numeric, errors=\'coerce\').reindex(columns=requested)\n\n\ndef _fetch_single_yahoo(ticker, period, interval, ignore_tz):\n    """Retry a single symbol via Ticker.history; no adjusted-price mixing."""\n    global SINGLE_FETCH_CALLS\n    if SINGLE_FETCH_CALLS >= MAX_TOTAL_SINGLE_CALLS:\n        return pd.Series(dtype=float)\n    SINGLE_FETCH_CALLS += 1\n    try:\n        raw = yf.Ticker(ticker).history(\n            period=period, interval=interval, auto_adjust=False,\n            actions=False, timeout=12,\n        )\n        if raw is None or raw.empty or \'Close\' not in raw.columns:\n            return pd.Series(dtype=float)\n        out = pd.to_numeric(raw[\'Close\'], errors=\'coerce\').dropna()\n        if out.empty:\n            return out\n        out = out.loc[np.isfinite(out) & (out > 0)]\n        if ignore_tz and isinstance(out.index, pd.DatetimeIndex) and out.index.tz is not None:\n            out.index = out.index.tz_localize(None)\n        return out.loc[~out.index.duplicated(keep=\'last\')].sort_index()\n    except Exception as exc:\n        RETRY_LOG.append((ticker, interval, \'RETRY_EXCEPTION\', str(exc)[:110]))\n        return pd.Series(dtype=float)\n\n\ndef yahoo_prices(tickers, *, period, interval, ignore_tz, retry_missing=True):\n    """Batch Yahoo CLOSE download + bounded individual retry for wholly empty symbols."""\n    chunks = []\n    for batch in slices(tickers, BATCH_SIZE):\n        try:\n            raw = yf.download(\n                tickers=batch, period=period, interval=interval,\n                auto_adjust=False, actions=False, progress=False,\n                threads=False, group_by=\'column\', ignore_tz=ignore_tz,\n                timeout=15,\n            )\n            q = unpack_field(raw, \'Close\', batch)\n            if not q.empty:\n                chunks.append(q)\n        except Exception as exc:\n            print(f\' Yahoo batch failed [{interval}] ({batch[0]}...): {str(exc)[:120]}\')\n        time.sleep(0.15)\n    if chunks:\n        result = pd.concat(chunks, axis=1).sort_index()\n        result = result.loc[:, ~result.columns.duplicated()]\n    else:\n        result = pd.DataFrame()\n    missing = [t for t in tickers\n               if t not in result.columns or not result[t].notna().any()]\n    if retry_missing and missing:\n        budget = max(0, MAX_TOTAL_SINGLE_CALLS - SINGLE_FETCH_CALLS)\n        run_list = missing[:min(MAX_SINGLE_RETRIES, budget)]\n        print(f\' Yahoo {interval}: missing {len(missing)} -> individual retry {len(run_list)}\')\n        for ticker in run_list:\n            series = _fetch_single_yahoo(ticker, period, interval, ignore_tz)\n            if not series.empty:\n                if result.empty:\n                    result = pd.DataFrame({ticker: series})\n                else:\n                    result = result.reindex(result.index.union(series.index))\n                    result[ticker] = series.reindex(result.index)\n                RETRY_LOG.append((ticker, interval, \'RECOVERED\', f\'{len(series)} rows\'))\n            else:\n                RETRY_LOG.append((ticker, interval, \'STILL_MISSING\', \'\'))\n            time.sleep(SINGLE_RETRY_SLEEP_SEC)\n        if len(missing) > len(run_list):\n            print(f\' [INFO] {len(missing)-len(run_list)} additional misses not individually retried (rate-limit guard).\')\n    return result.reindex(columns=tickers).sort_index()\n\n# Historical price: daily RAW Close only. Data may include today\'s unfinished bar.\nprint(\'Downloading Yahoo daily history...\')\nhistory = yahoo_prices(all_tickers, period=LOOKBACK_PERIOD, interval=\'1d\', ignore_tz=True)\nif history.empty:\n    print(\'[WARNING] Yahoo daily history unavailable. Exchange quotes may still be shown; rankings need validated history.\')\n    history = pd.DataFrame(index=pd.DatetimeIndex([]), columns=all_tickers, dtype=float)\nelse:\n    history.index = pd.DatetimeIndex(history.index).tz_localize(None).normalize()\n    history = history.loc[~history.index.duplicated(keep=\'last\')].sort_index()\n\n# Streamlit dashboard: infer actual exchange sessions from observed Yahoo daily rows.\n# Country-wide union is used, so one symbol\'s missing bar does not erase a real session.\ndef _country_tickers(country):\n    return [t for t in all_tickers if info[t][\'Country\'] == country]\n\nCOUNTRY_SESSIONS = {}\nfor _country in (\'Japan\', \'Taiwan\'):\n    _cols = [t for t in _country_tickers(_country) if t in history.columns]\n    if _cols and not history.empty:\n        _mask = history[_cols].notna().any(axis=1)\n        COUNTRY_SESSIONS[_country] = pd.DatetimeIndex(history.index[_mask]).normalize().unique().sort_values()\n    else:\n        COUNTRY_SESSIONS[_country] = pd.DatetimeIndex([])\n\ndef _country_for_ticker(ticker):\n    return \'Japan\' if ticker.endswith(\'.T\') else \'Taiwan\'\n\ndef _is_observed_session(country, day):\n    key = pd.Timestamp(day).normalize()\n    return key in COUNTRY_SESSIONS.get(country, pd.DatetimeIndex([]))\n\ndef _previous_observed_session(country, day):\n    key = pd.Timestamp(day).normalize()\n    sessions = COUNTRY_SESSIONS.get(country, pd.DatetimeIndex([]))\n    prev = sessions[sessions < key]\n    return prev[-1].date() if len(prev) else None\n\ndef _session_on_or_before(country, day):\n    key = pd.Timestamp(day).normalize()\n    sessions = COUNTRY_SESSIONS.get(country, pd.DatetimeIndex([]))\n    prev = sessions[sessions <= key]\n    return prev[-1].date() if len(prev) else None\n\n# ========== 2) TAIWAN EXCHANGE QUOTES (TWSE MIS) ===========\n# TWSE MIS serves both tse (TW listing) and otc (TWO listing).\n# Fields: d=YYYYMMDD, t=HH:MM:SS, z=last traded, y=previous close.\n# Access may be blocked/limited in Colab; Yahoo 5-minute bars are fallback.\ndef twse_realtime(tickers):\n    result = {}\n    if not tickers:\n        return result\n    ses = requests.Session()\n    ses.headers.update({\n        \'User-Agent\':\'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/124 Safari/537.36\',\n        \'Referer\':\'https://mis.twse.com.tw/stock/fibest.jsp?stock=2330\',\n        \'Accept\':\'application/json, text/javascript, */*; q=0.01\',\n    })\n    try:\n        ses.get(\'https://mis.twse.com.tw/stock/fibest.jsp?stock=2330\', timeout=10)\n    except requests.RequestException:\n        pass\n    for batch in slices(tickers, 12):\n        channels = \'|\'.join((\'tse_\' if t.endswith(\'.TW\') else \'otc_\')\n                            + t.split(\'.\')[0] + \'.tw\' for t in batch)\n        try:\n            r = ses.get(\'https://mis.twse.com.tw/stock/api/getStockInfo.jsp\',\n                        params={\'ex_ch\': channels, \'json\':\'1\', \'delay\':\'0\',\n                                \'_\':str(int(time.time()*1000))}, timeout=12)\n            r.raise_for_status()\n            messages = r.json().get(\'msgArray\', [])\n            for row in messages:\n                suffix = \'.TW\' if row.get(\'ex\') == \'tse\' else \'.TWO\' if row.get(\'ex\') == \'otc\' else \'\'\n                ticker = str(row.get(\'c\',\'\')) + suffix\n                if ticker not in batch:\n                    continue  # NEVER relabel a different security as the desired ticker\n                try:\n                    last = float(str(row.get(\'z\',\'\')).replace(\',\',\'\'))\n                    prior = float(str(row.get(\'y\',\'\')).replace(\',\',\'\'))\n                    stamp = datetime.strptime(str(row[\'d\'])+\' \'+str(row[\'t\']), \'%Y%m%d %H:%M:%S\')\n                    stamp = stamp.replace(tzinfo=ZoneInfo(\'Asia/Taipei\'))\n                    if last <= 0 or prior <= 0: continue\n                    result[ticker] = dict(Price=last, PrevClose=prior, At=stamp, Source=\'TWSE MIS\')\n                except (ValueError, KeyError, TypeError):\n                    pass  # \'-\' means no valid trade, not a price\n        except Exception as exc:\n            print(\'  TWSE MIS quote access failed for a batch:\', str(exc)[:110])\n        time.sleep(0.15)\n    return result\n\n\ndef _parse_intraday_series(series, ticker, label):\n    """Convert market-local intraday bars into current quote and completed previous close."""\n    if series is None or series.empty:\n        return None\n    s = pd.to_numeric(series, errors=\'coerce\').dropna()\n    if s.empty:\n        return None\n    try:\n        idx = pd.DatetimeIndex(s.index)\n    except (ValueError, TypeError):\n        return None\n    # yfinance ignore_tz=False guarantees aware intraday indices.\n    # Never guess timezone for naive mixed-market timestamps.\n    if idx.tz is None:\n        RETRY_LOG.append((ticker, label, \'NAIVE_TIMESTAMP\', \'not date-verified\'))\n        return None\n    tz = ZoneInfo(\'Asia/Tokyo\') if ticker.endswith(\'.T\') else ZoneInfo(\'Asia/Taipei\')\n    s = s.copy()\n    s.index = idx.tz_convert(tz)\n    s = s.sort_index()\n    s = s.loc[np.isfinite(s) & (s > 0)]\n    if s.empty:\n        return None\n    last_at = s.index[-1].to_pydatetime()\n    asof_date = last_at.date()\n    last_price = float(s.iloc[-1])\n    dates = pd.Index(s.index.date)\n    prior_dates = sorted(set(d for d in dates if d < asof_date))\n    prev_price, prev_date, prev_at, complete = np.nan, None, None, False\n    if prior_dates:\n        prev_date = prior_dates[-1]\n        previous_bars = s[dates == prev_date]\n        prev_at = previous_bars.index[-1].to_pydatetime()\n        prev_price = float(previous_bars.iloc[-1])\n        # 15:30 Japan, 13:30 Taiwan; both 5m and 15m close-end bars are accepted.\n        close_min = 15*60 + 30 if ticker.endswith(\'.T\') else 13*60 + 30\n        bar_min = prev_at.hour*60 + prev_at.minute\n        complete = (close_min - 18 <= bar_min <= close_min + 15\n                    and np.isfinite(prev_price) and prev_price > 0)\n    return dict(\n        Price=last_price, PrevClose=np.nan, At=last_at,\n        Source=label, PriorBarClose=prev_price,\n        PriorBarDate=prev_date, PriorBarAt=prev_at,\n        PriorBarComplete=complete,\n    )\n\n\ndef yahoo_intraday(tickers):\n    """Only called on daily gaps. 5m first; 15m for missing quote OR prior close."""\n    if not tickers:\n        return {}\n    print(\'Daily gaps -> trying Yahoo 5-minute bars:\',len(tickers),\'symbols\')\n    bars5 = yahoo_prices(tickers, period=\'5d\', interval=\'5m\', ignore_tz=False)\n    result = {}\n    for ticker in tickers:\n        if ticker in bars5.columns:\n            q = _parse_intraday_series(bars5[ticker], ticker, \'Yahoo 5m fallback (delayed)\')\n            if q:\n                result[ticker] = q\n    need_15m = []\n    for ticker in tickers:\n        target,_ = target_session(ticker, RUN_NOW_UTC)\n        required_prev = expected_previous_session(ticker, target)\n        q = result.get(ticker)\n        if (q is None or q[\'At\'].date() != target or\n            not (q.get(\'PriorBarComplete\',False) and q.get(\'PriorBarDate\') == required_prev)):\n            need_15m.append(ticker)\n    if need_15m:\n        print(f\' 5m quote/previous-close incomplete: {len(need_15m)} -> Yahoo 15m fallback\')\n        bars15 = yahoo_prices(need_15m, period=\'5d\', interval=\'15m\', ignore_tz=False)\n        for ticker in need_15m:\n            if ticker not in bars15.columns:\n                continue\n            q = _parse_intraday_series(bars15[ticker], ticker, \'Yahoo 15m fallback (delayed)\')\n            if not q:\n                continue\n            old = result.get(ticker)\n            target,_ = target_session(ticker, RUN_NOW_UTC)\n            req_prev = expected_previous_session(ticker,target)\n            old_prev_ok = bool(old and old.get(\'PriorBarComplete\',False)\n                               and old.get(\'PriorBarDate\') == req_prev)\n            new_prev_ok = bool(q.get(\'PriorBarComplete\',False)\n                               and q.get(\'PriorBarDate\') == req_prev)\n            if old is None:\n                result[ticker] = q\n            elif new_prev_ok and not old_prev_ok:\n                # Preserve the freshest price while recovering the 15m previous close.\n                if old[\'At\'] >= q[\'At\'] and old[\'At\'].date()==target:\n                    old.update({key:q[key] for key in (\'PriorBarClose\',\'PriorBarDate\',\n                                                       \'PriorBarAt\',\'PriorBarComplete\')})\n                else:\n                    result[ticker] = q\n            elif not old_prev_ok and q[\'At\']>old[\'At\']:\n                result[ticker] = q\n            elif q[\'At\'].date()==target and old[\'At\'].date()!=target:\n                result[ticker] = q\n            RETRY_LOG.append((ticker,\'Yahoo 15m\',\'FALLBACK_ATTEMPTED\',\'daily gap\'))\n    return result\n\n\ndef market_clock(country, now_utc):\n    """Local clock + observed-session calendar inferred from Yahoo daily rows."""\n    zone = \'Asia/Tokyo\' if country == \'Japan\' else \'Asia/Taipei\'\n    now = now_utc.astimezone(ZoneInfo(zone))\n    scheduled_today = _is_observed_session(country, now.date())\n    hour = now.hour + now.minute/60\n    is_open_hours = scheduled_today and 9 <= hour < (15.5 if country == \'Japan\' else 13.5)\n    lunch = country == \'Japan\' and 11.5 <= hour < 12.5\n    is_today_session = scheduled_today and hour >= 9\n    return now, is_open_hours, lunch, is_today_session\n\n\ndef target_session(ticker, now_utc):\n    """Live session after local 09:00; otherwise last observed completed session."""\n    country = _country_for_ticker(ticker)\n    zone = \'Asia/Tokyo\' if country == \'Japan\' else \'Asia/Taipei\'\n    now = now_utc.astimezone(ZoneInfo(zone))\n    today = now.date()\n    hour = now.hour + now.minute/60\n    if _is_observed_session(country, today) and hour >= 9:\n        return today, True\n    return _session_on_or_before(country, today), False\n\n\ndef latest_close_before(ticker, dt):\n    if ticker not in history.columns:\n        return pd.Series(dtype=\'float64\')\n    s = history[ticker].dropna()\n    return s.loc[s.index.date < dt]\n\n\ndef calc_long_return(px, prior_sessions, n, ticker, asof_date):\n    """n-th actual observed exchange session close. Missing anchor -> NaN."""\n    if asof_date is None or prior_sessions.empty:\n        return np.nan\n    try:\n        country = _country_for_ticker(ticker)\n        sessions = COUNTRY_SESSIONS.get(country, pd.DatetimeIndex([]))\n        prior = sessions[sessions < pd.Timestamp(asof_date).normalize()]\n        if len(prior) < n:\n            return np.nan\n        key = pd.Timestamp(prior[-n]).normalize()\n        if key not in prior_sessions.index:\n            return np.nan\n        anchor = float(prior_sessions.loc[key])\n        return (px / anchor - 1)*100 if np.isfinite(anchor) and anchor > 0 else np.nan\n    except (ValueError, KeyError, IndexError, TypeError):\n        return np.nan\n\n\ndef expected_previous_session(ticker, asof_date):\n    country = _country_for_ticker(ticker)\n    today = pd.Timestamp(asof_date).normalize()\n    if not _is_observed_session(country, today):\n        return None\n    return _previous_observed_session(country, today)\n\n\ndef prior_session_check(ticker, quote, asof_date, own_daily):\n    """Verify required previous EXCHANGE session date before accepting a close.\n\n    Priority: (1) exact-session-date Yahoo 1d RAW Close; (2) TWSE official\n    previous close; (3) completed and correctly dated Yahoo 5m/15m close.\n    Never substitute an older daily bar for a missing previous session.\n    Same-date price disagreements > tolerance always BLOCK the quote.\n    """\n    required_prev_dt = expected_previous_session(ticker, asof_date)\n    hist_prior = own_daily.loc[own_daily.index.date < asof_date].copy()\n    hist_dt = hist_prior.index[-1].date() if len(hist_prior) else None\n    hist_px = float(hist_prior.iloc[-1]) if len(hist_prior) else np.nan\n    prev_5m = float(quote.get(\'PriorBarClose\', np.nan))\n    prev_5m_date = quote.get(\'PriorBarDate\')\n    complete_5m = (bool(quote.get(\'PriorBarComplete\', False)) and\n                    prev_5m_date == required_prev_dt and\n                    np.isfinite(prev_5m) and prev_5m > 0)\n    dated_daily = (hist_dt == required_prev_dt and\n                   np.isfinite(hist_px) and hist_px > 0)\n    exchange_prev = float(quote.get(\'PrevClose\', np.nan))\n    has_exchange = (np.isfinite(exchange_prev) and exchange_prev > 0)\n    prev = np.nan\n    prev_src = \'\'\n    status = \'OK\'\n    diffs = []\n\n    if required_prev_dt is None:\n        status = \'MARKET_HOLIDAY\'\n    elif dated_daily:\n        prev = hist_px\n        prev_src = \'Yahoo 1d exact previous session\'\n    elif has_exchange:\n        prev = exchange_prev\n        prev_src = \'TWSE official previous close y (daily gap)\'\n    elif complete_5m:\n        prev = prev_5m\n        prev_src = \'Yahoo completed intraday previous session (daily gap)\'\n    else:\n        status = \'MISSING_PREVIOUS_SESSION_CLOSE\'\n\n    # Cross-check only trustworthy exact-date anchors, not stale prior candles.\n    if status == \'OK\':\n        if complete_5m:\n            diffs.append(abs(prev_5m/prev-1)*100)\n        if dated_daily:\n            diffs.append(abs(hist_px/prev-1)*100)\n        if has_exchange:\n            diffs.append(abs(exchange_prev/prev-1)*100)\n        if any(diff > 0.15 for diff in diffs):\n            status = \'PREVCLOSE_SOURCE_CONFLICT\'\n        elif hist_dt is not None and hist_dt > required_prev_dt:\n            status = \'PRIOR_DAILY_DATE_CONFLICT\'\n\n    # Append only an accepted exact-date previous session, so short/long returns\n    # cannot accidentally skip a real trading day or use a stale prior anchor.\n    if status == \'OK\':\n        hist_prior.loc[pd.Timestamp(required_prev_dt)] = prev\n        hist_prior = hist_prior.sort_index()\n    return dict(Prev=prev, PrevDate=required_prev_dt if status==\'OK\' else None,\n                PrevSrc=prev_src or \'Not verifiable\', HistoryDate=hist_dt,\n                HistoryClose=hist_px, CheckDiff=max(diffs) if diffs else np.nan,\n                Status=status, Sessions=hist_prior)\n\n\ndef repair_missing_daily_sessions(history, tickers, now_utc):\n    """Daily history FIRST: targeted 1d retries for missing target or previous session."""\n    targets = []\n    for ticker in tickers:\n        target, _ = target_session(ticker, now_utc)\n        prior = expected_previous_session(ticker, target)\n        existing = history[ticker].dropna() if ticker in history.columns else pd.Series(dtype=float)\n        missing = [d for d in (target, prior) if d is not None and pd.Timestamp(d) not in existing.index]\n        if missing:\n            targets.append((ticker, missing))\n    if not targets:\n        return history\n    budget = max(0, MAX_TOTAL_SINGLE_CALLS - SINGLE_FETCH_CALLS)\n    retry_count = min(DAILY_ANCHOR_REPAIR_LIMIT, budget)\n    print(f\' Yahoo 1d target/previous-date gaps: {len(targets)} -> retry {min(len(targets),retry_count)} individual 1d symbols\')\n    for ticker, missing_dates in targets[:retry_count]:\n        series = _fetch_single_yahoo(ticker, period=\'1mo\', interval=\'1d\', ignore_tz=True)\n        if not series.empty:\n            series.index = pd.DatetimeIndex(series.index).normalize()\n            history = history.reindex(history.index.union(series.index))\n            for d, px in series.items():\n                if np.isfinite(px) and px > 0:\n                    history.loc[d, ticker] = float(px)\n            remaining = [d for d in missing_dates if pd.Timestamp(d) not in series.index]\n            RETRY_LOG.append((ticker, \'Yahoo 1d targeted\',\n                              \'RECOVERED\' if not remaining else \'PARTIAL_OR_MISSING\',\n                              \'still missing: \'+\',\'.join(map(str,remaining))))\n        else:\n            RETRY_LOG.append((ticker, \'Yahoo 1d targeted\', \'STILL_MISSING\', \',\'.join(map(str,missing_dates))))\n        time.sleep(SINGLE_RETRY_SLEEP_SEC)\n    return history.sort_index()\n\n\n# 1. Yahoo DAILY for all; repair missing DAILY bars first.\nhistory = repair_missing_daily_sessions(history, all_tickers, RUN_NOW_UTC)\n\ndef daily_price(ticker, date_required):\n    if ticker not in history.columns or date_required is None:\n        return np.nan\n    key = pd.Timestamp(date_required)\n    if key not in history.index:\n        return np.nan\n    px = pd.to_numeric(history.at[key,ticker], errors=\'coerce\')\n    return float(px) if pd.notna(px) and np.isfinite(px) and px>0 else np.nan\n\n# 2. Determine exact-day and previous-day missingness BEFORE any 5m request.\ntaiwan_tickers = [t for t in all_tickers if info[t][\'Country\'] == \'Taiwan\']\njapan_tickers = [t for t in all_tickers if info[t][\'Country\'] == \'Japan\']\nrun_targets = {t:target_session(t, RUN_NOW_UTC) for t in all_tickers}\nquote_gaps = []\nanchor_gaps = []\nfor t in all_tickers:\n    target, _ = run_targets[t]\n    prior = expected_previous_session(t, target)\n    if not np.isfinite(daily_price(t, target)):\n        quote_gaps.append(t)\n    if not np.isfinite(daily_price(t, prior)):\n        anchor_gaps.append(t)\nneeds_fallback = sorted(set(quote_gaps) | set(anchor_gaps))\nprint(f\'DAILY-first: {len(all_tickers)-len(needs_fallback)}/{len(all_tickers)} complete with 1d only; \'\n      f\'missing quote: {len(quote_gaps)}, missing exact prior close: {len(anchor_gaps)}\')\n\n# 3. Exchange data for Taiwan daily gaps only (not all Taiwan symbols).\ntwse_targets = [t for t in needs_fallback if t in taiwan_tickers and run_targets[t][1]]\nexchange_quotes = twse_realtime(twse_targets) if twse_targets else {}\nvalid_exchange = {}\nfor t,q in exchange_quotes.items():\n    if q[\'At\'].date() == run_targets[t][0]:\n        valid_exchange[t] = q\n        RETRY_LOG.append((t, \'TWSE MIS selective\', \'USED_AS_FALLBACK\', \'\'))\n\n# 4. Remaining daily gaps only -> 5m; 15m if 5m is also unavailable or stale.\nintraday_targets = []\nfor t in needs_fallback:\n    target, _ = run_targets[t]\n    have_day = np.isfinite(daily_price(t, target)) or t in valid_exchange\n    prior = expected_previous_session(t, target)\n    have_prev = np.isfinite(daily_price(t, prior)) or t in valid_exchange\n    if not (have_day and have_prev):\n        intraday_targets.append(t)\nyahoo_quotes = yahoo_intraday(intraday_targets) if intraday_targets else {}\nif not intraday_targets:\n    print(\'All Yahoo 1d / selective exchange requirements satisfied. NO intraday downloads performed.\')\nelse:\n    print(\'Selective Yahoo intraday fallback symbols:\', len(intraday_targets))\n\n# Construct one quote per ticker. A usable Yahoo 1d price ALWAYS takes precedence.\nquotes = {}\nfor t in all_tickers:\n    target, is_current = run_targets[t]\n    daily_px = daily_price(t, target)\n    official = valid_exchange.get(t, {})\n    bars = yahoo_quotes.get(t, {})\n    if np.isfinite(daily_px):\n        q = {\'Price\':daily_px, \'At\':None, \'AsOfDate\':target,\n             \'Source\':\'Yahoo 1d (current-day provisional)\' if is_current else \'Yahoo 1d (completed session)\'}\n    elif official:\n        q = dict(official)\n    elif bars:\n        q = dict(bars)\n    else:\n        continue\n    # Preserve official prior close only as rescue; not a prerequisite to acceptance.\n    if official and np.isfinite(official.get(\'PrevClose\',np.nan)):\n        q[\'PrevClose\'] = float(official[\'PrevClose\'])\n    if bars:\n        for field in (\'PriorBarClose\',\'PriorBarDate\',\'PriorBarAt\',\'PriorBarComplete\'):\n            if field in bars:\n                q[field] = bars[field]\n    quotes[t] = q\n\nQUALITY_REASON_KO = {\n    \'OK_DAILY_PROVISIONAL\':\'야후 당일 일봉(장중 미완성 가능), 직전 거래일 종가 확인\',\n    \'OK_DAILY_SESSION\':\'야후 완료 거래일 일봉과 직전 거래일 종가 확인\',\n    \'OK_INTRADAY_FALLBACK\':\'일봉 부족분을 분봉으로 대체, 거래일과 전일 종가 확인\',\n    \'OK_TWSE_FALLBACK\':\'일봉 부족분을 대만 거래소 시세로 대체\',\n    \'NO_LIVE_QUOTE\':\'목표 거래일 시세가 없음\',\n    \'STALE_DATE\':\'시세의 날짜가 목표 거래일이 아님\',\n    \'STALE_TIME\':\'분봉 대체 시세의 마지막 체결 시각이 오래됨\',\n    \'PREVCLOSE_SOURCE_CONFLICT\':\'일봉과 거래소/분봉 전일 종가 불일치 (0.15% 초과)\',\n    \'MISSING_PREVIOUS_SESSION_CLOSE\':\'직전 거래일 종가를 거래일 기준으로 확인하지 못함\',\n    \'PRIOR_DAILY_DATE_CONFLICT\':\'직전 거래일 날짜 불일치\',\n    \'MARKET_HOLIDAY\':\'휴장일\',\n    \'FUTURE_TIMESTAMP\':\'시세 시각이 미래로 표시됨\',\n    \'REFERENCE_DAILY_ONLY\':\'목표 거래일 일봉만 확보, 검증 불완전\',\n    \'REFERENCE_OLD_DAILY\':\'과거 일봉만 존재 (현재 목표 거래일 아님)\',\n    \'POSTCLOSE_INCOMPLETE\':\'장 종료 후 분봉 대체 시세가 종가 근처가 아님\',\n}\n\n\ndef old_daily_reference(own_daily, local_date):\n    s = own_daily.dropna()\n    s = s.loc[s.index.date <= local_date]\n    if s.empty:\n        return np.nan, None\n    return float(s.iloc[-1]), s.index[-1].date()\n\n\n# ========== 3) CURRENT / LAST SESSION VALIDATION. 1D NEEDS NO 5M CHECK ==========\nnow_utc = RUN_NOW_UTC\nrows, diagnostics = [], []\nfor ticker in all_tickers:\n    meta = info[ticker]\n    country = meta[\'Country\']\n    now, in_hours, lunch, today_session = market_clock(country, now_utc)\n    target_date, current_session = run_targets[ticker]\n    own_daily = (pd.to_numeric(history[ticker], errors=\'coerce\').dropna()\n                 if ticker in history.columns else pd.Series(dtype=float))\n    own_daily = own_daily.loc[np.isfinite(own_daily) & (own_daily > 0)]\n    latest_daily_date = own_daily.index[-1].date() if len(own_daily) else None\n    quote = quotes.get(ticker)\n    prev_date, prev_source, prev_bar_time, latest_hist_before = None, \'\', \'\', \'\'\n    base_error = np.nan\n    prior_sessions = pd.Series(dtype=\'float64\')\n    indicative_pct, prev, age_minutes = np.nan, np.nan, np.nan\n    at, asof_date, px = None, None, np.nan\n    source, quality = \'None\', \'NO_LIVE_QUOTE\'\n\n    if quote:\n        px = float(quote[\'Price\'])\n        at = quote.get(\'At\')\n        asof_date = quote.get(\'AsOfDate\') or (at.date() if at else None)\n        source = quote[\'Source\']\n        audit = prior_session_check(ticker, quote, asof_date, own_daily)\n        prev = audit[\'Prev\']\n        prior_sessions = audit[\'Sessions\']\n        prev_date = audit[\'PrevDate\']\n        prev_source = audit[\'PrevSrc\']\n        base_error = audit[\'CheckDiff\']\n        latest_hist_before = str(audit[\'HistoryDate\']) if audit[\'HistoryDate\'] else \'\'\n        if quote.get(\'PriorBarAt\') is not None:\n            prev_bar_time = quote[\'PriorBarAt\'].isoformat(timespec=\'minutes\')\n        if at is not None:\n            age_minutes = (now-at).total_seconds()/60\n\n        if asof_date != target_date:\n            quality = \'STALE_DATE\'\n        elif at is not None and age_minutes < -5:\n            quality = \'FUTURE_TIMESTAMP\'\n        elif at is not None and current_session and in_hours and age_minutes > (95 if lunch else MAX_LAG_MIN):\n            # A daily quote has no timestamp; staleness check applies ONLY to intraday fallback.\n            quality = \'STALE_TIME\'\n        elif audit[\'Status\'] != \'OK\':\n            quality = audit[\'Status\']\n        elif at is not None and not source.startswith(\'TWSE\') and current_session:\n            # Yahoo intraday fallback must have a close-ish bar after local closing.\n            market_close = 15*60+30 if country==\'Japan\' else 13*60+30\n            if now.hour*60+now.minute > market_close+30 and at.hour*60+at.minute < market_close-20:\n                quality = \'POSTCLOSE_INCOMPLETE\'\n            else:\n                quality = \'OK_INTRADAY_FALLBACK\'\n        elif source.startswith(\'Yahoo 1d\'):\n            quality = \'OK_DAILY_PROVISIONAL\' if current_session else \'OK_DAILY_SESSION\'\n        elif source.startswith(\'TWSE\'):\n            quality = \'OK_TWSE_FALLBACK\'\n        else:\n            quality = \'OK_INTRADAY_FALLBACK\'\n    else:\n        px, asof_date = old_daily_reference(own_daily, now.date())\n        source = \'Yahoo 1d (old-date reference)\' if asof_date else \'None\'\n        quality = \'REFERENCE_OLD_DAILY\' if asof_date else \'NO_LIVE_QUOTE\'\n\n    valid = quality.startswith(\'OK_\')\n    if not valid and np.isfinite(px) and np.isfinite(prev) and prev>0:\n        indicative_pct = (px/prev-1)*100\n    can_long = valid and prev_date is not None\n    if valid:\n        confidence = \'DATE_VERIFIED_DAILY\' if source.startswith(\'Yahoo 1d\') else \'FALLBACK_VERIFIED\'\n    elif np.isfinite(px):\n        confidence = \'REFERENCE_ONLY\'\n    else:\n        confidence = \'NO_DATA\'\n    row = dict(**meta, Ticker=ticker, Last=px, PrevClose=prev,\n               **{\'AsOf Date\':str(asof_date) if asof_date else \'\',\n                  \'Quote Time\':at.isoformat(timespec=\'minutes\') if at else \'\',\n                  \'Quote Source\':source, \'Quality\':quality,\n                  \'Confidence\':confidence, \'Reason (KO)\':QUALITY_REASON_KO.get(quality,quality),\n                  \'PrevClose Date\':str(prev_date) if prev_date else \'\',\n                  \'PrevClose Source\':prev_source,\n                  \'Previous Bar Time\':prev_bar_time,\n                  \'Last Daily Date\':str(latest_daily_date) if latest_daily_date else \'\',\n                  \'Last Prior Daily Date\':latest_hist_before,\n                  \'Lag Minutes\':round(age_minutes,1) if np.isfinite(age_minutes) else np.nan,\n                  \'PrevClose Divergence %\':round(base_error,2) if np.isfinite(base_error) else np.nan,\n                  \'Daily %\':(px/prev-1)*100 if valid and prev>0 else np.nan,\n                  \'Reference Daily %\':indicative_pct,\n                  \'5D %\':calc_long_return(px,prior_sessions,5,ticker,asof_date) if can_long else np.nan,\n                  \'20D %\':calc_long_return(px,prior_sessions,20,ticker,asof_date) if can_long else np.nan})\n    rows.append(row)\n    diagnostics.append(dict(Company=meta[\'Company\'], Ticker=ticker, Country=country,\n                            Quality=quality, Confidence=confidence,\n                            **{\'Reason (KO)\':row[\'Reason (KO)\'],\n                               \'AsOf Date\':row[\'AsOf Date\'], \'Quote Time\':row[\'Quote Time\'],\n                               \'PrevClose Date\':row[\'PrevClose Date\'],\n                               \'PrevClose Source\':prev_source,\n                               \'Last Prior Daily Date\':latest_hist_before,\n                               \'Quote Source\':source,\'Lag Minutes\':row[\'Lag Minutes\']}))\n\nall_stock_df = pd.DataFrame(rows)\nstock_df = all_stock_df.loc[all_stock_df[\'Quality\'].str.startswith(\'OK_\')].copy()\nexcluded_df = all_stock_df.loc[~all_stock_df[\'Quality\'].str.startswith(\'OK_\')].copy()\nhealth_df = pd.DataFrame(diagnostics)\nretry_df = pd.DataFrame(RETRY_LOG, columns=[\'Ticker\',\'Source\',\'Result\',\'Notes\'])\nprint(\'\\nRun UTC:\', now_utc.isoformat(timespec=\'seconds\'))\nprint(\'VALID:\',len(stock_df),\'/\',len(all_tickers),\'| REFERENCE/EXCLUDED:\',len(excluded_df))\nprint(\'Country times:\', \'Japan\',market_clock(\'Japan\',now_utc)[0].strftime(\'%F %H:%M\'),\n      \'| Taiwan\',market_clock(\'Taiwan\',now_utc)[0].strftime(\'%F %H:%M\'))\nprint(\'Daily first:\',len(all_tickers)-len(needs_fallback),\'no-fallback /\',len(all_tickers),\n      \'| TWSE quote rescue:\',len(valid_exchange),\'| Intraday requested:\',len(intraday_targets))\nprint(\'\\n===== QUOTE / EXCLUSION REASONS =====\')\nprint(all_stock_df.groupby([\'Country\',\'Quality\']).size().to_string())\nif len(excluded_df):\n    print(\'\\n[REFERENCE/EXCLUDED: shown but not used in ranking]\')\n    display(excluded_df[[\'Country\',\'Company\',\'Ticker\',\'Last\',\'Confidence\',\'Quality\',\n                         \'Reason (KO)\',\'AsOf Date\',\'Quote Time\',\'Quote Source\']])\nif stock_df.empty:\n    print(\'[NOTICE] No validated daily/session quotes. Report can still export diagnostics.\')\n\n# ========== 4) STOCK TOP/BOTTOM ===========\nshow_cols = [\'Country\',\'Sector\',\'Company\',\'Ticker\',\'Last\',\'PrevClose\',\n             \'Daily %\',\'5D %\',\'20D %\',\'AsOf Date\',\'PrevClose Date\',\n             \'PrevClose Source\',\'Last Prior Daily Date\',\'Quote Time\',\'Quote Source\',\'Quality\']\nprint(\'\\n========== VERIFIED TOP 25: same-date quotes only ==========\')\ndisplay(stock_df.sort_values(\'Daily %\',ascending=False)[show_cols].head(25).round(2).reset_index(drop=True))\nprint(\'\\n========== VERIFIED BOTTOM 25 ==========\')\ndisplay(stock_df.sort_values(\'Daily %\')[show_cols].head(25).round(2).reset_index(drop=True))\nprint(\'\\n========== MPI QUOTE AUDIT (6223.TWO) ==========\')\ndisplay(all_stock_df.loc[all_stock_df[\'Ticker\']==\'6223.TWO\',show_cols+[\'Previous Bar Time\',\'PrevClose Divergence %\']].round(2))\n\n# ========== 5) RANKINGS, COVERAGE VALIDATION ===========\ndef make_summary(df, group_key, universe_counts):\n    out = df.groupby(group_key,dropna=False).agg(\n        Stock_Count=(\'Company\',\'count\'),\n        Daily_Avg=(\'Daily %\',\'mean\'), Daily_Median=(\'Daily %\',\'median\'),\n        Up_Count=(\'Daily %\', lambda s: (s>0).sum()),\n        Indicator_Count=(\'20D %\',lambda s: s.notna().sum()),\n        Ret_5D=(\'5D %\',\'mean\'), Ret_20D=(\'20D %\',\'mean\')).reset_index()\n    out[\'Universe_Count\'] = [universe_counts.get(k if not isinstance(k,tuple) else k,0)\n                             for k in (out[group_key] if isinstance(group_key,str)\n                                       else list(zip(*[out[c] for c in group_key])))]\n    out[\'Coverage %\'] = out[\'Stock_Count\']/out[\'Universe_Count\']*100\n    out[\'Breadth %\'] = out[\'Up_Count\']/out[\'Stock_Count\']*100\n    out[\'Strength Score\'] = (W_DAILY*out[\'Daily_Avg\']+W_5D*out[\'Ret_5D\']+\n                              W_20D*out[\'Ret_20D\']+W_BREADTH*(out[\'Breadth %\']-50)/10)\n    out[\'Indicator Coverage %\'] = out[\'Indicator_Count\']/out[\'Universe_Count\']*100\n    out[\'Complete\'] = ((out[\'Coverage %\'] >= MIN_THEME_COVERAGE*100) &\n                       (out[\'Indicator Coverage %\'] >= MIN_THEME_COVERAGE*100))\n    out = out.sort_values(\'Strength Score\',ascending=False).reset_index(drop=True)\n    return out\n\nsector_counts = {((\'Japan\' if name.startswith(\'Japan\') else \'Taiwan\'),name):len(v)\n                 for name,v in STOCKS.items()}\nsector_df = make_summary(stock_df,[\'Country\',\'Sector\'],sector_counts)\n\n# Watch out: thematic groups can include some tickers lacking quotes. Missing names reduce coverage.\ntheme_rows=[]\nfor theme, companies in GLOBAL_THEMES.items():\n    temp=stock_df.loc[stock_df[\'Company\'].isin(companies)]\n    if not len(temp):\n        theme_rows.append(dict(Theme=theme,Stock_Count=0,Universe_Count=len(companies),\n                               **{\'Coverage %\':0,\'Indicator Coverage %\':0,\'Complete\':False,\'Korea Watchlist\':KOREA_WATCHLIST.get(theme,\'\'),\n                                  \'Daily Avg %\':np.nan,\'Daily Median %\':np.nan,\n                                  \'5D Avg %\':np.nan,\'20D Avg %\':np.nan,\n                                  \'Breadth %\':np.nan,\'Strength Score\':np.nan}))\n        continue\n    d=temp[\'Daily %\'].mean(); f=temp[\'5D %\'].mean(); m=temp[\'20D %\'].mean()\n    b=(temp[\'Daily %\']>0).mean()*100\n    coverage=100*len(temp)/len(companies)\n    indicator_coverage=100*temp[[\'Daily %\',\'5D %\',\'20D %\']].notna().all(axis=1).sum()/len(companies)\n    theme_rows.append(dict(Theme=theme,Stock_Count=len(temp),Universe_Count=len(companies),\n        **{\'Coverage %\':coverage,\'Indicator Coverage %\':indicator_coverage,\n           \'Complete\':(coverage>=MIN_THEME_COVERAGE*100 and indicator_coverage>=MIN_THEME_COVERAGE*100),\n           \'Daily Avg %\':d,\'Daily Median %\':temp[\'Daily %\'].median(),\n           \'5D Avg %\':f,\'20D Avg %\':m,\'Breadth %\':b,\n           \'Strength Score\':W_DAILY*d+W_5D*f+W_20D*m+W_BREADTH*(b-50)/10,\n           \'Korea Watchlist\':KOREA_WATCHLIST.get(theme,\'\')}))\n\ntheme_df=pd.DataFrame(theme_rows).sort_values(\'Strength Score\',ascending=False).reset_index(drop=True)\nvalid_themes=theme_df.loc[theme_df[\'Complete\']].copy()\nincomplete_themes=theme_df.loc[~theme_df[\'Complete\']].copy()\nprint(\'\\n========== ALL THEMES: coverage & data confidence (including incomplete) ==========\')\n# Every theme remains visible in the full overview even if its rank is excluded.\ntheme_df[\'Rank Eligibility\'] = np.where(theme_df[\'Complete\'], \'HIGH COVERAGE (>=80%)\',\n                                      np.where(theme_df[\'Stock_Count\']>0, \'PARTIAL / MISSING 5D OR 20D\', \'NO VALID QUOTES\'))\ndisplay(theme_df[[\'Theme\',\'Stock_Count\',\'Universe_Count\',\'Coverage %\',\n                  \'Daily Avg %\',\'5D Avg %\',\'20D Avg %\',\'Breadth %\',\n                  \'Strength Score\',\'Rank Eligibility\']].round(2))\nprint(\'\\n========== GLOBAL THEMES: >=80% FRESH COVERAGE ==========\')\ndisplay(valid_themes.round(2))\nprint(\'\\n========== INCOMPLETE GLOBAL THEMES (RANKING EXCLUDED) ==========\')\ndisplay(incomplete_themes[[\'Theme\',\'Stock_Count\',\'Universe_Count\',\'Coverage %\']].round(1))\nprint(\'\\n========== COUNTRY-SECTOR RANKING (fresh coverage >=80%) ==========\')\ndisplay(sector_df.loc[sector_df[\'Complete\']].round(2))\n\n# ========== 6) SIGNAL BOARD ===========\nvalid_themes[\'Signal\']=\'NEUTRAL\'\nvalid_themes.loc[(valid_themes[\'Daily Avg %\']>1.5)&(valid_themes[\'5D Avg %\']<=0),\'Signal\']=\'NEW ROTATION?\'\nvalid_themes.loc[(valid_themes[\'Daily Avg %\']>1.0)&(valid_themes[\'5D Avg %\']>2.0)&\n                 (valid_themes[\'Breadth %\']>=70),\'Signal\']=\'HOT\'\nvalid_themes.loc[(valid_themes[\'5D Avg %\']>3.0)&(valid_themes[\'20D Avg %\']>5.0),\n                 \'Signal\']=\'STRONG TREND\'\nprint(\'\\n========== SIGNAL BOARD ==========\')\ndisplay(valid_themes[[\'Theme\',\'Signal\',\'Stock_Count\',\'Coverage %\',\'Daily Avg %\',\n                      \'5D Avg %\',\'20D Avg %\',\'Breadth %\',\'Strength Score\',\'Korea Watchlist\']].round(2))\n\nprint(\'\\n========== SPECIAL WATCH BOARDS ==========\')\nfor title,names in SPECIAL_WATCH.items():\n    matches=stock_df.loc[stock_df[\'Company\'].isin(names)].sort_values(\'Daily %\',ascending=False)\n    print(f\'\\n{title} | {len(matches)}/{len(names)} fresh\')\n    display(matches[[\'Country\',\'Company\',\'Ticker\',\'Daily %\',\'5D %\',\'20D %\',\'AsOf Date\',\'Quality\']].round(2))\n\n# ========== 7) INDEX CHARTS ===========\n# Historical theme curves: only verified intraday prices can overwrite current-day rows.\nchart_close = history.copy()\n# Discard unverified CURRENT-date daily bars, which may be unfinished/stale.\nfor ticker in all_tickers:\n    local_today = now_utc.astimezone(ZoneInfo(\'Asia/Tokyo\' if ticker.endswith(\'.T\') else \'Asia/Taipei\')).date()\n    today_key = pd.Timestamp(local_today)\n    if today_key in chart_close.index and ticker in chart_close.columns:\n        chart_close.loc[today_key,ticker] = np.nan\n# Patch completed previous-session close (recovered from Yahoo 5m) into history.\nfor _,r in stock_df.iterrows():\n    if r[\'PrevClose Date\']:\n        prior_key = pd.Timestamp(r[\'PrevClose Date\'])\n        if prior_key not in chart_close.index:\n            chart_close.loc[prior_key] = np.nan\n        chart_close.loc[prior_key,r[\'Ticker\']] = r[\'PrevClose\']\nfor _,r in stock_df.iterrows():\n    dt=pd.Timestamp(r[\'AsOf Date\'])\n    if dt not in chart_close.index:\n        chart_close.loc[dt]=np.nan\n    chart_close.loc[dt,r[\'Ticker\']]=r[\'Last\']\nchart_close=chart_close.sort_index()\n\nif SHOW_CHARTS:\n    # SHOW ALL THEMES with at least one verified quote; hatch / asterisk means\n    # partial sample. This is visual *coverage information*, not ranking approval.\n    from matplotlib.patches import Patch\n    overview = theme_df.loc[theme_df[\'Stock_Count\']>0].copy()\n    no_quotes = theme_df.loc[theme_df[\'Stock_Count\']==0, \'Theme\'].tolist()\n    if no_quotes:\n        print(\'THEMES WITHOUT VERIFIED QUOTES (no bar; not zero return):\', \', \'.join(no_quotes))\n    overview[\'Chart Label\'] = overview.apply(\n        lambda r: f"{r[\'Theme\']} ({int(r[\'Stock_Count\'])}/{int(r[\'Universe_Count\'])})" +\n                  (\' *\' if not r[\'Complete\'] else \'\'), axis=1)\n\n    def horizontal_bar(df,column,title,refline=0,is_breadth=False):\n        d=df.loc[df[column].notna()].sort_values(column).copy()\n        if d.empty:\n            print(\'No usable values to chart:\', title)\n            return\n        fig,ax=plt.subplots(figsize=(13,max(6,len(d)*.46)))\n        yy=np.arange(len(d))\n        widths=d[column].astype(float).to_numpy()\n        # Under-80% samples are SHOWN but clearly marked preliminary.\n        bars=ax.barh(yy, widths, alpha=.85)\n        for b, (_,r) in zip(bars,d.iterrows()):\n            if not r[\'Complete\']:\n                b.set_alpha(.38)\n                b.set_hatch(\'//\')\n        ax.set_yticks(yy, d[\'Chart Label\'].tolist())\n        ax.axvline(refline, linewidth=1)\n        ax.grid(axis=\'x\',alpha=.2)\n        ax.set_axisbelow(True)\n        if is_breadth:\n            ax.set_xlim(0,105)\n            # An exact 0% breadth produces an invisible bar; show a dot & label.\n            ax.scatter(widths,yy,s=30,zorder=5)\n            for y,v in enumerate(widths):\n                ax.text(max(v+1,1.5),y,f\'{v:.0f}%\',va=\'center\',fontsize=9)\n            ax.set_xlabel(\'Up stocks / verified stocks (%)\')\n        else:\n            ax.set_xlabel(\'Return (%)\' if column==\'Daily Avg %\' else \'Composite score\')\n        ax.set_title(title)\n        ax.text(.0,-.09,\'* Hatched = incomplete quote or 5D/20D coverage (<80%). Counts show verified / total. \'\n                        \'No-data themes are listed separately.\',transform=ax.transAxes,fontsize=9)\n        fig.tight_layout()\n        plt.show()\n\n    horizontal_bar(overview,\'Daily Avg %\',\'All themes - daily return (coverage shown)\')\n    horizontal_bar(overview,\'Strength Score\',\'All themes - strength score (partial samples indicative)\')\n    horizontal_bar(overview,\'Breadth %\',\'All themes - breadth (zero explicitly marked)\',50,True)\n\n    # Coverage itself is the fourth diagnostic plot; it explains excluded rankings.\n    cov=theme_df.sort_values(\'Coverage %\')\n    fig,ax=plt.subplots(figsize=(12,max(6,len(cov)*.42)))\n    bars=ax.barh(cov[\'Theme\'],cov[\'Coverage %\'])\n    for b, (_,r) in zip(bars,cov.iterrows()):\n        if not r[\'Complete\']:\n            b.set_alpha(.4)\n            b.set_hatch(\'//\')\n    ax.axvline(MIN_THEME_COVERAGE*100,linestyle=\'--\',label=\'High confidence cutoff\')\n    ax.set_xlim(0,105)\n    ax.set_xlabel(\'Verified quote coverage (%)\')\n    ax.set_title(\'Data coverage - all themes (including zero-quote themes)\')\n    ax.grid(axis=\'x\',alpha=.2)\n    ax.legend()\n    fig.tight_layout()\n    plt.show()\n\n    # Historical trend curves still require >=80% current quote coverage.\n    chart_themes=valid_themes.head(8)[\'Theme\'].tolist()\n    curves={}\n    for theme in chart_themes:\n        names=GLOBAL_THEMES[theme]\n        ticker_list=[company_to_ticker[n] for n in names if company_to_ticker.get(n) in chart_close.columns]\n        if not ticker_list: continue\n        raw=chart_close[ticker_list].tail(45)\n        raw=raw.ffill(limit=3).tail(21)\n        if len(raw) < 15:continue\n        first=raw.iloc[0]\n        good=first[first.notna() & (first>0)].index\n        if len(good)<max(1, int(.8*len(names))): continue\n        normalized=raw[good].div(first[good]).mul(100)\n        curves[theme]=normalized.mean(axis=1,skipna=False)\n    if curves:\n        curve_df=pd.DataFrame(curves)\n        plt.figure(figsize=(14,8))\n        for name in curve_df:\n            plt.plot(curve_df.index,curve_df[name],label=name,linewidth=1.8)\n        plt.axhline(100)\n        plt.legend()\n        plt.xticks(rotation=45)\n        plt.title(\'Top high-coverage themes - normalized ~20 sessions, start=100\')\n        plt.grid(alpha=.2)\n        plt.tight_layout()\n        plt.show()\n\n# ========== 8) EXPORT & AUDIT ===========\nprint(\'\\n========== LATEST VERIFIED QUOTE BY COMPANY ==========\')\ndisplay(all_stock_df[[\'Country\',\'Company\',\'Ticker\',\'Last\',\'PrevClose\',\n                      \'Daily %\',\'AsOf Date\',\'PrevClose Date\',\'PrevClose Source\',\n                      \'Last Prior Daily Date\',\'Quote Time\',\'Quote Source\',\'Quality\']].round(2))\nif EXPORT_EXCEL:\n    with pd.ExcelWriter(EXCEL_FILENAME,engine=\'openpyxl\') as writer:\n        theme_df.to_excel(writer,sheet_name=\'Global_Themes_All\',index=False)\n        valid_themes.to_excel(writer,sheet_name=\'Global_Themes\',index=False)\n        incomplete_themes.to_excel(writer,sheet_name=\'Incomplete_Themes\',index=False)\n        sector_df.to_excel(writer,sheet_name=\'Country_Sectors\',index=False)\n        stock_df.sort_values(\'Daily %\',ascending=False).to_excel(writer,sheet_name=\'Verified_Stocks\',index=False)\n        all_stock_df.to_excel(writer,sheet_name=\'All_Stocks_Audit\',index=False)\n        excluded_df.to_excel(writer,sheet_name=\'Excluded_Stale\',index=False)\n        retry_df.to_excel(writer,sheet_name=\'Recovery_Log\',index=False)\n        all_stock_df[[\'Country\',\'Company\',\'Ticker\',\'Last\',\'AsOf Date\',\'Confidence\',\'Quality\',\n                      \'Reason (KO)\',\'Quote Source\',\'Quote Time\']].to_excel(\n                          writer,sheet_name=\'All_97_Quotes\',index=False)\n        health_df.to_excel(writer,sheet_name=\'Ticker_Health\',index=False)\n        chart_close.tail(30).to_excel(writer,sheet_name=\'Recent_Closes\')\n    print(\'Excel saved:\',EXCEL_FILENAME)\n    try:\n        from google.colab import files\n        files.download(EXCEL_FILENAME)\n    except ImportError:\n        pass\nprint(\'DONE v6: Daily FIRST; TWSE/5m/15m queried ONLY for 1d gaps; full audit exported.\')\n'

# ============================================================
# v11.4: 원본 Google Colab 출력 순서를 그대로 보존하는 공통 실행기
# - print / display / plt.show 순서를 event로 저장
# - Streamlit dataframe 대신 notebook형 정적 표 사용
# - 그래프는 PNG 누적 대신 좌표 중심 저장
# ============================================================
def run_colab_source(source, figure_mode="chartdata", extra_ns=None, capture_names=None):
    events = []
    diagnostics = io.StringIO()
    raw_stdout = io.StringIO()

    def _append_text(txt):
        if not txt:
            return
        if events and isinstance(events[-1], dict) and events[-1].get("type") == "text":
            events[-1]["text"] += txt
        else:
            events.append({"type": "text", "text": txt})

    def _print(*args, sep=" ", end="\n", file=None, flush=False):
        try:
            txt = sep.join(str(x) for x in args) + end
        except Exception:
            txt = " ".join(repr(x) for x in args) + end
        _append_text(txt)

    def _display(obj):
        ev = _kr_display_event(obj)
        if ev is not None:
            events.append(ev)

    old_show = plt.show
    def _show(*args, **kwargs):
        try:
            fig = plt.gcf()
            marker = (
                _figure_png_marker(fig)
                if figure_mode == "png"
                else _figure_marker(fig)
            )
            if marker is not None:
                events.append({"type": "figure", "figure": marker})
            plt.close(fig)
        except Exception:
            pass

    plt.show = _show
    ns = {"display": _display, "print": _print}
    if extra_ns:
        ns.update(extra_ns)
    try:
        with contextlib.redirect_stdout(raw_stdout), contextlib.redirect_stderr(diagnostics):
            exec(source, ns, ns)
        extra = raw_stdout.getvalue()
        if extra.strip():
            _append_text(extra)
        payload = {"colab_events": events, "event_count": len(events)}

        # 요청한 계산 결과(namespace)를 실제 payload에 함께 저장한다.
        # 월단위 전략에서는 dashboard_monthly_summary를 캡처하여
        # 이번달 확정 / 다음달 임시 신호 2개를 대시보드에서 판별하는 데 사용한다.
        if capture_names:
            for name in capture_names:
                if name in ns:
                    safe_value = _storage_safe(ns[name])
                    if safe_value is not None:
                        payload[name] = safe_value

        return True, payload, diagnostics.getvalue()[-12000:], [], []
    except Exception:
        tb = traceback.format_exc()
        diagnostics.write("\n" + tb)
        extra = raw_stdout.getvalue()
        if extra.strip():
            _append_text(extra)
        _append_text("\n❌ 계산 오류\n" + tb)
        return False, {"colab_events": events}, diagnostics.getvalue()[-20000:], [], []
    finally:
        plt.show = old_show
        plt.close("all")



def _parse_us_alignment_items(section_text):
    rows = []
    pat = re.compile(
        r"(\\d+)\\.\\s*(.+?)\\s*\\|\\s*(\\d{4}-\\d{2}-\\d{2})부터\\s*\\|\\s*(\\d+)거래일 유지"
        r"(?=\\s*\\d+\\.|\\s*$)",
        re.S,
    )
    for m in pat.finditer(section_text.strip()):
        label = re.sub(r"\\s+", " ", m.group(2)).strip()
        ticker = label
        desc = ""
        mm = re.match(r"^([A-Z0-9.^_-]+)\\s*\\((.*)\\)$", label)
        if mm:
            ticker, desc = mm.group(1), mm.group(2)
        rows.append({
            "순위": int(m.group(1)),
            "ETF": ticker,
            "업종/테마": desc,
            "정배열 시작일": m.group(3),
            "유지 거래일": int(m.group(4)),
        })
    return pd.DataFrame(rows)


def _render_us_alignment_text(txt):
    """미국 ETF 정배열 출력에서는 개별 목록을 숨기고 마지막 요약만 표시."""
    if "🔥 완전 정배열 ETF" not in txt or "📈 이평 정배열 ETF" not in txt:
        return False

    # 정배열 개별 종목 목록은 표시하지 않고 요약 숫자만 추출한다.
    summary_part = ""
    if "📊 미국 ETF 정배열 현황" in txt:
        summary_part = txt.split("📊 미국 ETF 정배열 현황", 1)[1]

    full_n = re.search(r"완전 정배열\s*:\s*(\d+)개", summary_part)
    ma_n = re.search(r"이평 정배열\s*:\s*(\d+)개", summary_part)
    total_n = re.search(r"분석 가능 전체(?:\s*ETF)?\s*:\s*(\d+)개", summary_part)

    st.markdown("### 📊 미국 ETF 정배열 현황")
    a, b, c = st.columns(3)
    a.metric("완전 정배열", f"{full_n.group(1)}개" if full_n else "-")
    b.metric("이평 정배열", f"{ma_n.group(1)}개" if ma_n else "-")
    c.metric("분석 가능 전체", f"{total_n.group(1)}개" if total_n else "-")
    return True


def render_us_sector_colab(payload):
    """
    기본 출력 순서는 한국 ETF와 동일하게 유지.
    단, 마지막 정배열 장문 print만 표 형태로 바꿔 가독성을 높인다.
    """
    if not isinstance(payload, dict):
        return
    events = payload.get("colab_events") or []

    st.markdown("""
    <style>
    .colab-output{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;white-space:pre-wrap;line-height:1.48;
      background:transparent;border:0;padding:2px 0 8px 0;margin:0;color:inherit;font-size:.92rem}
    .colab-table-wrap{overflow-x:auto;margin:4px 0 18px 0}
    table.colab-static-table{border-collapse:collapse;font-size:.88rem;white-space:nowrap;background:transparent}
    table.colab-static-table th,table.colab-static-table td{border:1px solid rgba(128,128,128,.28);padding:5px 8px;text-align:right}
    table.colab-static-table th{font-weight:700;background:rgba(128,128,128,.08)}
    </style>
    """, unsafe_allow_html=True)

    import html as _html
    for ev in events:
        typ = ev.get("type") if isinstance(ev, dict) else None
        if typ == "text":
            txt = ev.get("text", "")
            if txt.strip():
                if not _render_us_alignment_text(txt):
                    st.markdown(f'<pre class="colab-output">{_html.escape(txt)}</pre>', unsafe_allow_html=True)
        elif typ == "table":
            _render_static_df(ev.get("data"))
        elif typ == "html":
            h = ev.get("html", "")
            if h:
                st.markdown(f'<div class="colab-table-wrap">{h}</div>', unsafe_allow_html=True)
        elif typ == "figure":
            _render_saved_fig(ev.get("figure"))


def render_colab_result(result):
    """새 저장본은 Colab event 순서 그대로, 이전 저장본은 정적 notebook형 fallback."""
    if result is None:
        return
    try:
        ok, payload, txt, shown, figs = result
    except Exception:
        st.error("저장 결과 형식을 읽을 수 없습니다.")
        return

    if isinstance(payload, dict) and payload.get("colab_events") is not None:
        render_korea_sector_colab(payload)
        return

    # v11.3 이전 저장본: 순서 정보는 없으므로 한 번 재업데이트를 권장하되
    # 엑셀형 interactive grid는 쓰지 않고 정적 notebook 스타일로 표시.
    st.info("이 결과는 이전 저장 형식입니다. 관리자가 이 항목을 한 번 업데이트하면 Google Colab 출력 순서 그대로 저장됩니다.")
    if txt and txt.strip():
        import html as _html
        st.markdown(f'<pre class="colab-output">{_html.escape(txt)}</pre>', unsafe_allow_html=True)
    for obj in (shown or []):
        if isinstance(obj, pd.Series):
            _render_static_df(obj.to_frame())
        elif isinstance(obj, pd.DataFrame):
            _render_static_df(obj)
        else:
            try:
                st.markdown(f'<pre class="colab-output">{_html.escape(str(obj))}</pre>', unsafe_allow_html=True)
            except Exception:
                pass
    for fig in (figs or []):
        _render_saved_fig(fig)


def _figure_titles_from_obj(fig_obj):
    titles = []
    try:
        if isinstance(fig_obj, dict) and fig_obj.get("__dashboard_chartdata__"):
            for axd in fig_obj.get("axes", []):
                if isinstance(axd, dict):
                    t = str(axd.get("title", "")).strip()
                    if t:
                        titles.append(t)
        elif isinstance(fig_obj, dict) and fig_obj.get("__dashboard_png__"):
            return []
        elif hasattr(fig_obj, "axes"):
            for ax in getattr(fig_obj, "axes", []):
                try:
                    t = str(ax.get_title()).strip()
                except Exception:
                    t = ""
                if t:
                    titles.append(t)
    except Exception:
        return []
    return titles


def _render_result_figures_only(result, include_title_keywords=None, exclude_title_keywords=None):
    if result is None:
        return
    figures = []

    payload = None
    figs = []
    # 결과 형식 호환:
    # - 일반 run_source / Colab 결과: 5-tuple
    # - 한국 Fear & Greed 경량 결과: 3-tuple (ok, payload, err)
    try:
        if isinstance(result, tuple) and len(result) >= 2:
            payload = result[1]
        if isinstance(result, tuple) and len(result) >= 5:
            figs = result[4] or []
    except Exception:
        payload = None
        figs = []

    if isinstance(payload, dict) and payload.get("colab_events") is not None:
        for ev in payload.get("colab_events") or []:
            if isinstance(ev, dict) and ev.get("type") == "figure":
                figures.append(ev.get("figure"))
    elif isinstance(payload, dict) and payload.get("compact_kr_fg"):
        figures.extend(payload.get("figs") or [])
    else:
        figures.extend(figs or [])

    include = [str(x).lower() for x in (include_title_keywords or []) if str(x).strip()]
    exclude = [str(x).lower() for x in (exclude_title_keywords or []) if str(x).strip()]

    filtered = []
    for fig in figures:
        titles = [t.lower() for t in _figure_titles_from_obj(fig)]
        if include and titles:
            if not any(any(key in t for key in include) for t in titles):
                continue
        if exclude and titles:
            if any(any(key in t for key in exclude) for t in titles):
                continue
        filtered.append(fig)

    if not filtered:
        filtered = figures

    for fig in filtered:
        _render_saved_fig(fig)


def render_us_fear_greed_graphs_only(result):
    _render_result_figures_only(
        result,
        include_title_keywords=["fear & greed index + ema20 + oscillator"],
        exclude_title_keywords=["elder impulse", "superma", "gap", "capitulation", "individual net buying"],
    )


def render_ai_graphs_only(result):
    _render_result_figures_only(result)


def render_korea_fear_greed_graphs_only(result):
    _render_result_figures_only(
        result,
        include_title_keywords=["fear & greed index + ema20 + oscillator"],
        exclude_title_keywords=["elder impulse", "demark", "capitulation", "individual net buying"],
    )


# ============================================================
# v11.28 월단위 리밸런싱 투자전략 원본 Colab source
# - 관리자 Excel 업로드 때만 실행
# - Excel 원본은 저장하지 않고 계산 결과만 GitHub에 저장
# - 결과 Excel 자동 다운로드 구간은 대시보드에서는 실행하지 않음
# ============================================================
KR_MONTHLY_REBALANCE_SRC = '# -*- coding: utf-8 -*-\n# 국장 V2.6 통합 · 기존 V2.5 적응형 고변동성 제한 유지 + 추세 60~75% 3개월 RS 업종순위 적용\n# 업데이트: 2026-11-20 / 기존 V2.5는 성과 비교용으로만 실행\n# 주의: 60~75%의 구간값은 표본 내 탐색 결과이며 미래 성과를 보장하지 않음\n# V2.4(기존)와 V2.5(개선) 비교 — 2026년 이후에도 동일한 규칙 적용\n# 메인 전략: 6M RS + 0.10 * (최근 26주 주간 수익률 상위 30% 진입 횟수 / 26)\n# 기존 시장 Breadth / 비추세·회복·역추세 / F&G / Top3·Top5 유지 조건 보존\n# 사용법: Colab 셀에 전체 붙여넣기 후 기존 구조의 국장데이터(HTS).xlsx 업로드\n# 월말 신호 -> 다음 거래일부터 적용, 편도 매매비용 0.1% 유지\n\n# ============================================================\n\n# V2.3 최종 변경점\n\n# - 추세(Breadth >= 60%)는 V2.1 그대로 유지\n\n# - 회복/역추세/F&G도 V2.1 그대로 유지\n\n# - 비추세(40% <= Breadth < 60%)만 개선\n\n#\n\n# 비추세 기본 비중:\n\n#   Top3 평균 6M KOSPI 상대모멘텀\n\n#   <5%=25%, 5~12%=50%, 12~22%=75%, >=22%=100%\n\n#\n\n# 비추세 V2.3 최종 보정:\n\n#   KOSPI > MA200                     -> 별도 공격 보정 없음\n\n#   KOSPI < MA200\n\n#   AND KOSPI 6M 절대모멘텀 < -5%\n\n#   AND KOSPI 252일 DD <= -15%       -> 기본비중 -75%p\n\n#   그 외                             -> 기본비중 유지\n\n#\n\n# 백테스트에서 인접 DD 조건(-12~-16%)도 전반적으로 개선되어,\n\n# 최적값 하나보다 보수적인 -15%를 실전 후보로 채택.\n\n# ============================================================\n\n# ============================================================\n\n# 최종 전략 V2.1\n\n# 최종 V2\n\n# + KOSPI 가격 기반 Fear & Greed 오실레이터\n\n# + 역추세(Breadth < 30%) 과매도 반등 시 KOSPI 비중 한 단계 확대\n\n#\n\n# Google Colab 실행용 전체 코드\n\n#\n\n# [기본 V2]\n\n# 1) 추세: Breadth >= 60%\n\n#    - 6개월 KOSPI 대비 RS Top3\n\n#    - 종가 > MA120, RS > 0\n\n#    - 신규 Top3 / 기존 보유 Top5 완충\n\n#    - 주식 100%\n\n#\n\n# 2) 비추세: 40% <= Breadth < 60%\n\n#    - 적격 Top3 평균 RS에 따라 25/50/75/100%\n\n#\n\n# 3) 회복: 30% <= Breadth < 40%\n\n#    - 직전 6개 월말 중 Top3 이력이 있는 과거 리더\n\n#    - 현재 MA120 위, RS > 0\n\n#    - 최근 20일 고점 대비 -15%~-5% 눌림\n\n#    - 후보 최대 3개에 총 50%, 없으면 현금\n\n#\n\n# 4) 역추세: Breadth < 30%\n\n#    - KOSPI 252일 고점 대비 낙폭\n\n#      -12% 이하: 50%\n\n#      -18% 이하: 75%\n\n#      -24% 이하: 100%\n\n#      -30% 이하: 100%\n\n#\n\n# [V2.1 추가]\n\n# Breadth < 30%\n\n# AND KOSPI Fear & Greed <= 30\n\n# AND F&G 오실레이터 히스토그램 > 0\n\n# AND 현재 월말 히스토그램 > 직전 월말 히스토그램\n\n# => 기존 KOSPI 투자비중을 0/25/50/75/100 단계에서 한 단계 확대\n\n#\n\n# [KOSPI 가격 기반 Fear & Greed]\n\n# - RSI(14)                  25%\n\n# - 125일 모멘텀             25%\n\n# - 20일 이평 이격도          20%\n\n# - 252일 고점 대비 위치       15%\n\n# - 20일 변동성 역점수         15%\n\n# 각 구성요소는 과거 252거래일 내 백분위(0~100)로 변환\n\n#\n\n# [오실레이터]\n\n# Fast = F&G 5일 EMA\n\n# Slow = F&G 20일 EMA\n\n# Oscillator = Fast - Slow\n\n# Signal = Oscillator 5일 EMA\n\n# Histogram = Oscillator - Signal\n\n#\n\n# [백테스트 원칙]\n\n# - 월말 종가로 신호 계산\n\n# - 다음 거래일부터 적용\n\n# - 편도 거래비용 0.10%\n\n# - Final V2 / Final V2.1 / KOSPI 비교\n\n# - 연도별 수익률, 신호, 발동 이력, 결과 엑셀 저장\n\n# ============================================================\n\nimport io\n\nfrom collections import deque\n\nimport numpy as np\n\nimport pandas as pd\n\nimport matplotlib.pyplot as plt\n\ndisplay = globals().get("display", print)\nfiles = globals()["files"]  # Streamlit 업로드 파일 핸들러\n\n# ============================================================\n\n# 0. 설정\n\n# ============================================================\n\nSHEET_NAME = "데이터"\n\n# ============================================================\n# V2.5 신규: 60일 변동성의 \'과거 3년 평상시 수준 대비 충격\' 기준\n#  * 시장 Breadth < 30%인 역추세 구간에만 발동\n#  * 코스피 252일 고점 대비 낙폭 <= -24%\n#  * 현재 60일 연율화 변동성 >= 이전 3년(756일) 60일 변동성 중앙값 × 2배\n#  * 중앙값 계산 시 최근 63거래일 제외 (과거 데이터만 사용)\n#  * 최소 역사 252일 확보 시부터 중앙값 계산. 부족하면 제한 미적용\n#  * 조건 충족 시 기존 코스피 목표비중 × 50%\n#  * 월말 종가 판단 후 다음 거래일부터 비중 적용\n# ============================================================\nV25_DD_THRESHOLD = -0.24\nV25_VOL_WINDOW = 60\nV25_MEDIAN_LOOKBACK_DAYS = 756           # 과거 3년 × 252거래일\nV25_MEDIAN_SKIP_RECENT_DAYS = 63         # 최근 63거래일은 평상시 기준에서 제외\nV25_MEDIAN_MIN_HISTORY = 252             # 초창기는 이용 가능한 1년 이상으로 시작\nV25_VOL_MEDIAN_MULTIPLIER = 2.0          # 현재 / 3년 중앙값 >= 2.0이면 제한\nV25_POSITION_MULTIPLIER = 0.50\nV26_TREND_RS3M_BREADTH_UPPER = 0.75  # 60% 이상~75% 미만: 3개월 RS 순위\n\nMOMENTUM_DAYS = 126\n\nMA_DAYS = 120\n\nKOSPI_HIGH_DAYS = 252\n\nBREADTH_TREND = 0.60\n\nBREADTH_NON_TREND = 0.40\n\nBREADTH_CONTRARIAN = 0.30\n\n# V2.2 비추세 개선\n\n# KOSPI > MA200 공격 보정은 제거\n\n# 약세 비추세: KOSPI < MA200 AND 6M 절대모멘텀 < -5% AND 252일 DD <= -15%\n\n#              -> 기존 비중 -75%p\n\n# 나머지는 기존 비중 유지\n\nKOSPI_TREND_MA_DAYS = 200\n\nKOSPI_ABS_MOMENTUM_DAYS = 126\n\nNON_TREND_WEAK_MOMENTUM_THRESHOLD = -0.05\n\nNON_TREND_STRONG_BOOST = 0.00\n\nNON_TREND_WEAK_DD_THRESHOLD = -0.15\n\nNON_TREND_WEAK_CUT = 0.75\n\nENTRY_RANK = 3\n\nHOLD_RANK = 5\n\nTRANSACTION_COST = 0.001\n\nINITIAL_CAPITAL = 100_000_000\n\n# 비추세 적응형 기준\n\nRS_CUT_1 = 0.05\n\nRS_CUT_2 = 0.12\n\nRS_CUT_3 = 0.22\n\nNON_TREND_EXPOSURES = {\n\n    "LOW": 0.25,\n\n    "MID_LOW": 0.50,\n\n    "MID_HIGH": 0.75,\n\n    "HIGH": 1.00,\n\n}\n\n# 회복 구간\n\nRECOVERY_HISTORY_MONTHS = 6\n\nRECOVERY_EXPOSURE = 0.50\n\nRECOVERY_HIGH_DAYS = 20\n\nRECOVERY_DD_MIN = -0.15\n\nRECOVERY_DD_MAX = -0.05\n\n# V2 공격형 역추세 단계매수\n\nFINAL_OVERLAY_LEVELS = [\n\n    (-0.30, 1.00),\n\n    (-0.24, 1.00),\n\n    (-0.18, 0.75),\n\n    (-0.12, 0.50),\n\n]\n\n# F&G 설정\n\nFG_RSI_DAYS = 14\n\nFG_MOMENTUM_DAYS = 125\n\nFG_MA_DAYS = 20\n\nFG_VOL_DAYS = 20\n\nFG_HIGH_DAYS = 252\n\nFG_PERCENTILE_DAYS = 252\n\nFG_FAST_EMA = 5\n\nFG_SLOW_EMA = 20\n\nFG_SIGNAL_EMA = 5\n\nFG_OVERSOLD_LEVEL = 30.0\n\n# 역추세 비중 조정 단계\n\nEXPOSURE_STEPS = [0.00, 0.25, 0.50, 0.75, 1.00]\n\n# 엑셀 구조\n\n# A열 날짜 / B열 KOSPI / C열 이후 업종지수\n\nDATE_COLUMN_POSITION = 0\n\nBENCHMARK_COLUMN_POSITION = 1\n\nSECTOR_START_POSITION = 2\n\n# 1. 엑셀 업로드\n\n# ============================================================\n\nprint("=" * 80)\n\nprint("PC에서 엑셀 파일을 선택해 업로드하세요.")\n\nprint("A열 날짜 / B열 KOSPI / C열 이후 업종지수 구조입니다.")\n\nprint("=" * 80)\n\nuploaded = files.upload()\n\nexcel_files = [\n\n    name for name in uploaded.keys()\n\n    if name.lower().endswith((".xlsx", ".xls"))\n\n]\n\nif not excel_files:\n\n    raise ValueError("엑셀 파일(.xlsx 또는 .xls)을 업로드해야 합니다.")\n\nfile_name = excel_files[0]\n\nfile_bytes = uploaded[file_name]\n\nbook = pd.ExcelFile(io.BytesIO(file_bytes))\n\nif SHEET_NAME in book.sheet_names:\n\n    selected_sheet = SHEET_NAME\n\nelse:\n\n    selected_sheet = book.sheet_names[0]\n\n    print(f"\'{SHEET_NAME}\' 시트가 없어 \'{selected_sheet}\' 시트를 사용합니다.")\n\nraw = pd.read_excel(\n\n    io.BytesIO(file_bytes),\n\n    sheet_name=selected_sheet\n\n)\n\nraw = raw.dropna(how="all").copy()\n\nif raw.shape[1] < 3:\n\n    raise ValueError("A열 날짜 / B열 KOSPI / C열 이후 업종지수 구조가 필요합니다.")\n\ndate_col = raw.columns[DATE_COLUMN_POSITION]\n\nbenchmark_col = raw.columns[BENCHMARK_COLUMN_POSITION]\n\nsector_cols = list(raw.columns[SECTOR_START_POSITION:])\n\nraw[date_col] = pd.to_datetime(raw[date_col], errors="coerce")\n\nraw = raw.dropna(subset=[date_col])\n\nraw = raw.sort_values(date_col)\n\nraw = raw.drop_duplicates(subset=[date_col], keep="last")\n\nraw = raw.reset_index(drop=True)\n\nraw[benchmark_col] = pd.to_numeric(raw[benchmark_col], errors="coerce")\n\nfor col in sector_cols:\n\n    raw[col] = pd.to_numeric(raw[col], errors="coerce")\n\ndata = raw.set_index(date_col)\n\nkospi = data[benchmark_col].copy()\n\nsector_prices = data[sector_cols].copy()\n\n# ETF는 상장일부터 존재하는 시세만 사용합니다. 120일선·126일 RS가\n# 준비되기 전에는 Breadth와 투자 후보에 포함되지 않습니다.\n# 전체 구간의 결측 개수로 신규 상장 ETF를 삭제하지 않습니다.\nsector_cols = [col for col in sector_cols if sector_prices[col].notna().sum() >= 2]\n\nsector_prices = sector_prices[sector_cols]\n\ncommon_dates = sector_prices.index.intersection(kospi.dropna().index)\n\nsector_prices = sector_prices.reindex(common_dates)\n\nkospi = kospi.reindex(common_dates)\n\ndates = sector_prices.index\n\nif len(sector_cols) < ENTRY_RANK:\n\n    raise ValueError(\n\n        f"사용 가능한 업종 수가 {len(sector_cols)}개로 "\n\n        f"ENTRY_RANK={ENTRY_RANK}보다 적습니다."\n\n    )\n\nprint("\\n" + "=" * 80)\n\nprint("데이터 확인")\n\nprint("=" * 80)\n\nprint(f"파일명       : {file_name}")\n\nprint(f"시트명       : {selected_sheet}")\n\nprint(f"기간         : {dates.min().date()} ~ {dates.max().date()}")\n\nprint(f"벤치마크     : {benchmark_col}")\n\nprint(f"사용 업종 수 : {len(sector_cols)}개")\n\n# ============================================================\n\n# ============================================================\n\n# 2. 기본 지표 계산\n\n# ============================================================\n\nsector_returns = sector_prices.pct_change(fill_method=None)\n\nkospi_returns = kospi.pct_change(fill_method=None)\n\nma120 = sector_prices.rolling(\n\n    MA_DAYS,\n\n    min_periods=MA_DAYS\n\n).mean()\n\nrelative_strength = sector_prices.div(kospi, axis=0)\n\nrelative_momentum = (\n\n    relative_strength\n\n    / relative_strength.shift(MOMENTUM_DAYS)\n\n    - 1\n\n)\n\nsector_high_20 = sector_prices.rolling(\n\n    RECOVERY_HIGH_DAYS,\n\n    min_periods=RECOVERY_HIGH_DAYS\n\n).max()\n\nsector_dd_20 = sector_prices / sector_high_20 - 1\n\nkospi_high_252 = kospi.rolling(\n\n    KOSPI_HIGH_DAYS,\n\n    min_periods=120\n\n).max()\n\nkospi_dd_252 = kospi / kospi_high_252 - 1\n\n# V2.2 비추세 상태판별용\n\nkospi_ma200 = kospi.rolling(\n\n    KOSPI_TREND_MA_DAYS,\n\n    min_periods=KOSPI_TREND_MA_DAYS\n\n).mean()\n\nkospi_abs_momentum_6m = (\n\n    kospi / kospi.shift(KOSPI_ABS_MOMENTUM_DAYS) - 1\n\n)\n\n# V2.5: 60거래일 연율화 변동성 + 과거 3년 중앙값 (최근 63거래일 제외)\n# shift(63) 이후 rolling(756) 사용: 당월 급락 충격이 평상시 기준에 즉시 반영되지 않도록 함\n# 초기 최소 관측 252개 미만은 NaN으로 처리 -> 위험 제한을 임의로 발동하지 않음\nkospi_vol60_annual = kospi_returns.rolling(\n    V25_VOL_WINDOW, min_periods=V25_VOL_WINDOW\n).std() * np.sqrt(252)\nkospi_vol60_3y_median = kospi_vol60_annual.shift(\n    V25_MEDIAN_SKIP_RECENT_DAYS\n).rolling(\n    V25_MEDIAN_LOOKBACK_DAYS, min_periods=V25_MEDIAN_MIN_HISTORY\n).median()\nkospi_vol60_shock_ratio = kospi_vol60_annual / kospi_vol60_3y_median.replace(0, np.nan)\nkospi_vol60_adaptive_threshold = kospi_vol60_3y_median * V25_VOL_MEDIAN_MULTIPLIER\n\nmonth_period = pd.Series(\n\n    dates.to_period("M"),\n\n    index=dates\n\n)\n\nmonth_end_mask = month_period != month_period.shift(-1)\n\nmonth_end_dates = dates[month_end_mask.fillna(True).values]\n\n# ============================================================\n\n# ============================================================\n# 2-1. 월간 리밸런싱에 활용할 주간 상위권 반복 진입 횟수\n# - 매월 신호일까지 확인된 종가만 사용(미래 데이터 유입 방지)\n# - W-FRI 주차 구분. False=원본 비교표처럼 월말 부분주 포함, True=완료주만 사용\n# - 상장 초기에는 충분한 주간 이력이 없으면 빈도 미계산\n# - 이 데이터는 월말 신호에만 반영하며 주중 매매하지 않음\n# ============================================================\n# 메인은 항상 아래 가점 전략이며, 내부에서 비교용 V2.3 실행 시에만 임시 BASE_V23 사용\nWEEKLY_RANK_MODE = "W26_30_bonus10"\nWEEKLY_BONUS_COEF = 0.10\n# True: 월말이 주중이면 진행 중인 주를 제외. 완료된 주간 데이터만 사용\nWEEKLY_COMPLETED_ONLY = False  # 원본 표(25.54%)와 동일한 정의. True는 완료된 주만 사용\nWEEKLY_RANK_CACHE = {}\nWEEKLY_VARIANT_LABELS = {\n    "BASE_V23": "기존 V2.3",\n    "W26_30_min8": "최근 26주 상위 30% 8회 이상",\n    "W26_30_bonus10": "6M RS + 26주 상위 30% 진입 가점 0.10",\n    "W12_5_bonus20": "6M RS + 12주 TOP5 진입 가점 0.20",\n    "W26_30_rerank40": "6M RS 순위 60% + 26주 빈도 순위 40%",\n}\n\ndef get_weekly_rank_frequencies(signal_date):\n    """신호일에 이용 가능했던 종가만으로 주간 순위·누적횟수 구성."""\n    if signal_date in WEEKLY_RANK_CACHE:\n        return WEEKLY_RANK_CACHE[signal_date]\n\n    px = sector_prices.loc[:signal_date]\n    if len(px) == 0:\n        WEEKLY_RANK_CACHE[signal_date] = {}\n        return {}\n\n    # 주간 수익률 마지막 값은 해당 월말 시점까지의 부분 주간 값일 수 있음.\n    weekly_close = px.groupby(px.index.to_period("W-FRI")).tail(1)\n    # 주중 월말 신호의 진행 중인 주(부분 주간 수익률)는 집계에서 제외\n    # 미래값이 유입되는 것은 아니지만 완결된 주간 수익률과 혼합되는 것을 방지\n    if WEEKLY_COMPLETED_ONLY:\n        completed_fridays = weekly_close.index.to_period("W-FRI").end_time.normalize()\n        weekly_close = weekly_close.loc[completed_fridays <= signal_date]\n    weekly_returns = weekly_close.pct_change(fill_method=None).iloc[1:]\n    ranks = weekly_returns.rank(axis=1, ascending=False, method="min")\n    nvalid = weekly_returns.notna().sum(axis=1)\n    result = {}\n\n    for top, weeks in [(5, 4), (5, 12), (0.30, 26)]:\n        cutoff = (\n            np.ceil(nvalid * top)\n            if isinstance(top, float)\n            else pd.Series(np.minimum(nvalid.values, top), index=nvalid.index)\n        )\n        hits = ranks.le(cutoff, axis=0) & weekly_returns.notna()\n        freq = hits.tail(weeks).sum(axis=0).astype(float)\n        enough_history = weekly_returns.tail(weeks).notna().sum(axis=0) >= weeks\n        result[(top, weeks)] = freq.where(enough_history)\n\n    if len(weekly_returns):\n        result["last_week_rank"] = ranks.iloc[-1]\n    WEEKLY_RANK_CACHE[signal_date] = result\n    return result\n\ndef rerank_by_weekly_frequency(signal_date, eligible_ranked):\n    """기존 MA120·RS>0 적격 조건은 유지. 순위/필터만 부분 수정."""\n    if WEEKLY_RANK_MODE == "BASE_V23" or eligible_ranked.empty:\n        return eligible_ranked\n\n    freq = get_weekly_rank_frequencies(signal_date)\n    if WEEKLY_RANK_MODE == "W26_30_min8":\n        f26 = freq.get((0.30, 26), pd.Series(dtype=float))\n        return eligible_ranked[f26.reindex(eligible_ranked.index).fillna(0) >= 8]\n\n    if WEEKLY_RANK_MODE in ("W26_30_bonus10", "W26_30_rerank40"):\n        count = freq.get((0.30, 26), pd.Series(dtype=float))\n        count = count.reindex(eligible_ranked.index)\n        if WEEKLY_RANK_MODE == "W26_30_bonus10":\n            score = eligible_ranked + WEEKLY_BONUS_COEF * count.fillna(0) / 26.0\n            return eligible_ranked.loc[score.sort_values(ascending=False).index]\n        rs_rank = eligible_ranked.rank(ascending=False, pct=True)\n        freq_rank = count.rank(ascending=False, pct=True).fillna(1)\n        score = -(0.60 * rs_rank + 0.40 * freq_rank)\n        return eligible_ranked.loc[score.sort_values(ascending=False).index]\n\n    if WEEKLY_RANK_MODE == "W12_5_bonus20":\n        count = freq.get((5, 12), pd.Series(dtype=float))\n        score = eligible_ranked + 0.20 * count.reindex(eligible_ranked.index).fillna(0) / 12.0\n        return eligible_ranked.loc[score.sort_values(ascending=False).index]\n\n    raise ValueError("알 수 없는 WEEKLY_RANK_MODE: " + str(WEEKLY_RANK_MODE))\n\n# 3. KOSPI 가격 기반 Fear & Greed 계산\n\n# ============================================================\n\ndef calculate_rsi(price, days=14):\n\n    delta = price.diff()\n\n    gain = delta.clip(lower=0.0)\n\n    loss = -delta.clip(upper=0.0)\n\n    avg_gain = gain.ewm(\n\n        alpha=1 / days,\n\n        adjust=False,\n\n        min_periods=days\n\n    ).mean()\n\n    avg_loss = loss.ewm(\n\n        alpha=1 / days,\n\n        adjust=False,\n\n        min_periods=days\n\n    ).mean()\n\n    rs = avg_gain / avg_loss.replace(0.0, np.nan)\n\n    rsi = 100.0 - (100.0 / (1.0 + rs))\n\n    # 손실이 전혀 없는 경우 RSI 100, 상승이 전혀 없는 경우 RSI 0\n\n    rsi = rsi.where(avg_loss != 0.0, 100.0)\n\n    rsi = rsi.where(avg_gain != 0.0, 0.0)\n\n    return rsi.clip(0.0, 100.0)\n\ndef rolling_percentile(series, window=252, min_periods=126):\n\n    """\n\n    현재값이 직전 window 구간에서 차지하는 백분위.\n\n    미래정보를 사용하지 않고 현재 시점까지의 값만 사용합니다.\n\n    """\n\n    def percentile_of_last(values):\n\n        values = np.asarray(values, dtype=float)\n\n        current = values[-1]\n\n        valid = values[np.isfinite(values)]\n\n        if len(valid) == 0 or not np.isfinite(current):\n\n            return np.nan\n\n        less = np.sum(valid < current)\n\n        equal = np.sum(valid == current)\n\n        return 100.0 * (less + 0.5 * equal) / len(valid)\n\n    return series.rolling(\n\n        window,\n\n        min_periods=min_periods\n\n    ).apply(\n\n        percentile_of_last,\n\n        raw=True\n\n    )\n\nkospi_rsi = calculate_rsi(kospi, FG_RSI_DAYS)\n\nkospi_momentum_125 = (\n\n    kospi / kospi.shift(FG_MOMENTUM_DAYS) - 1\n\n)\n\nkospi_ma20 = kospi.rolling(\n\n    FG_MA_DAYS,\n\n    min_periods=FG_MA_DAYS\n\n).mean()\n\nkospi_ma_distance = kospi / kospi_ma20 - 1\n\nkospi_high_fg = kospi.rolling(\n\n    FG_HIGH_DAYS,\n\n    min_periods=126\n\n).max()\n\n# 고점이면 1, 저점으로 내려갈수록 0 이하 방향\n\nkospi_high_position = kospi / kospi_high_fg - 1\n\nkospi_volatility_20 = kospi_returns.rolling(\n\n    FG_VOL_DAYS,\n\n    min_periods=FG_VOL_DAYS\n\n).std() * np.sqrt(252)\n\nfg_rsi_score = rolling_percentile(\n\n    kospi_rsi,\n\n    FG_PERCENTILE_DAYS\n\n)\n\nfg_momentum_score = rolling_percentile(\n\n    kospi_momentum_125,\n\n    FG_PERCENTILE_DAYS\n\n)\n\nfg_ma_distance_score = rolling_percentile(\n\n    kospi_ma_distance,\n\n    FG_PERCENTILE_DAYS\n\n)\n\nfg_high_position_score = rolling_percentile(\n\n    kospi_high_position,\n\n    FG_PERCENTILE_DAYS\n\n)\n\n# 변동성이 높을수록 Fear이므로 백분위를 뒤집습니다.\n\nfg_volatility_score = (\n\n    100.0\n\n    - rolling_percentile(\n\n        kospi_volatility_20,\n\n        FG_PERCENTILE_DAYS\n\n    )\n\n)\n\nfear_greed_index = (\n\n    0.25 * fg_rsi_score\n\n    + 0.25 * fg_momentum_score\n\n    + 0.20 * fg_ma_distance_score\n\n    + 0.15 * fg_high_position_score\n\n    + 0.15 * fg_volatility_score\n\n).clip(0.0, 100.0)\n\nfg_fast = fear_greed_index.ewm(\n\n    span=FG_FAST_EMA,\n\n    adjust=False,\n\n    min_periods=FG_FAST_EMA\n\n).mean()\n\nfg_slow = fear_greed_index.ewm(\n\n    span=FG_SLOW_EMA,\n\n    adjust=False,\n\n    min_periods=FG_SLOW_EMA\n\n).mean()\n\nfg_oscillator = fg_fast - fg_slow\n\nfg_signal = fg_oscillator.ewm(\n\n    span=FG_SIGNAL_EMA,\n\n    adjust=False,\n\n    min_periods=FG_SIGNAL_EMA\n\n).mean()\n\nfg_histogram = fg_oscillator - fg_signal\n\nfg_components = pd.DataFrame({\n\n    "KOSPI": kospi,\n\n    "RSI14": kospi_rsi,\n\n    "Momentum125": kospi_momentum_125,\n\n    "MA20_Distance": kospi_ma_distance,\n\n    "High252_Position": kospi_high_position,\n\n    "Volatility20": kospi_volatility_20,\n\n    "FG_RSI_Score": fg_rsi_score,\n\n    "FG_Momentum_Score": fg_momentum_score,\n\n    "FG_MA_Distance_Score": fg_ma_distance_score,\n\n    "FG_High_Position_Score": fg_high_position_score,\n\n    "FG_Volatility_Score": fg_volatility_score,\n\n    "Fear_Greed_Index": fear_greed_index,\n\n    "FG_Fast_EMA": fg_fast,\n\n    "FG_Slow_EMA": fg_slow,\n\n    "FG_Oscillator": fg_oscillator,\n\n    "FG_Signal": fg_signal,\n\n    "FG_Histogram": fg_histogram,\n\n})\n\n# ============================================================\n\n# 4. 보조 함수\n\n# ============================================================\n\ndef get_overlay_exposure(drawdown):\n\n    """KOSPI 낙폭에 따른 V2 역추세 기본 비중."""\n\n    if pd.isna(drawdown):\n\n        return 0.0\n\n    for threshold, exposure in FINAL_OVERLAY_LEVELS:\n\n        if drawdown <= threshold:\n\n            return exposure\n\n    return 0.0\n\ndef increase_exposure_one_step(exposure):\n\n    """0/25/50/75/100 단계에서 한 단계 확대."""\n\n    exposure = float(np.clip(exposure, 0.0, 1.0))\n\n    for step in EXPOSURE_STEPS:\n\n        if step > exposure + 1e-12:\n\n            return step\n\n    return 1.0\n\ndef get_non_trend_exposure(top3_average_rs):\n\n    """비추세 구간 Top3 평균 RS에 따른 투자비중."""\n\n    if pd.isna(top3_average_rs):\n\n        return 0.0\n\n    if top3_average_rs >= RS_CUT_3:\n\n        return NON_TREND_EXPOSURES["HIGH"]\n\n    if top3_average_rs >= RS_CUT_2:\n\n        return NON_TREND_EXPOSURES["MID_HIGH"]\n\n    if top3_average_rs >= RS_CUT_1:\n\n        return NON_TREND_EXPOSURES["MID_LOW"]\n\n    return NON_TREND_EXPOSURES["LOW"]\n\ndef adjust_non_trend_exposure_v22(\n\n    signal_date,\n\n    base_exposure\n\n):\n\n    """\n\n    V2.3 최종 비추세 조정\n\n    1) KOSPI > MA200:\n\n       별도 공격 보정 없음\n\n    2) KOSPI < MA200\n\n       AND KOSPI 6개월 절대모멘텀 < -5%\n\n       AND KOSPI 252일 DD <= -15%:\n\n       기존 비중 -75%p\n\n    3) 그 외:\n\n       기존 비중 유지\n\n    최종 비중은 0~100%로 제한.\n\n    """\n\n    ma200_value = kospi_ma200.loc[signal_date]\n\n    momentum_6m = kospi_abs_momentum_6m.loc[signal_date]\n\n    drawdown = kospi_dd_252.loc[signal_date]\n\n    kospi_price = kospi.loc[signal_date]\n\n    adjusted = float(base_exposure)\n\n    regime = "NEUTRAL_NON_TREND"\n\n    valid = (\n\n        pd.notna(ma200_value)\n\n        and pd.notna(momentum_6m)\n\n        and pd.notna(drawdown)\n\n        and pd.notna(kospi_price)\n\n    )\n\n    if not valid:\n\n        return float(np.clip(adjusted, 0.0, 1.0)), regime\n\n    if (\n\n        kospi_price < ma200_value\n\n        and momentum_6m < NON_TREND_WEAK_MOMENTUM_THRESHOLD\n\n        and drawdown <= NON_TREND_WEAK_DD_THRESHOLD\n\n    ):\n\n        adjusted -= NON_TREND_WEAK_CUT\n\n        regime = "WEAK_NON_TREND"\n\n    adjusted = float(\n\n        np.clip(\n\n            adjusted,\n\n            0.0,\n\n            1.0\n\n        )\n\n    )\n\n    return adjusted, regime\n\ndef rank_eligible_sectors(signal_date):\n\n    """\n\n    적격 업종:\n\n    - 종가 > MA120\n\n    - 6개월 KOSPI 대비 상대모멘텀 > 0\n\n    - 상대모멘텀 내림차순\n\n    """\n\n    price_now = sector_prices.loc[signal_date]\n\n    ma_now = ma120.loc[signal_date]\n\n    relmom_now = relative_momentum.loc[signal_date]\n\n    eligible = (\n\n        price_now.notna()\n\n        & ma_now.notna()\n\n        & relmom_now.notna()\n\n        & (price_now > ma_now)\n\n        & (relmom_now > 0)\n\n    )\n\n    # 메인 설정에서는 빈도 가점 순위를 사용하고, 원래 RS 값은 비중 판단에 그대로 사용\n    return rerank_by_weekly_frequency(\n        signal_date, relmom_now[eligible].sort_values(ascending=False)\n    )\n\ndef select_with_buffer(ranked, previous_holdings):\n\n    """\n\n    신규 진입은 Top3.\n\n    기존 보유 업종은 Top5까지 유지.\n\n    실제 최대 보유 수는 3개.\n\n    """\n\n    ranking = {\n\n        sector: rank\n\n        for rank, sector in enumerate(ranked.index, start=1)\n\n    }\n\n    retained = [\n\n        sector\n\n        for sector in previous_holdings\n\n        if sector in ranking\n\n        and ranking[sector] <= HOLD_RANK\n\n    ]\n\n    selected = retained.copy()\n\n    for sector in ranked.index:\n\n        if ranking[sector] > ENTRY_RANK:\n\n            break\n\n        if sector not in selected:\n\n            selected.append(sector)\n\n        if len(selected) >= ENTRY_RANK:\n\n            break\n\n    if len(selected) > ENTRY_RANK:\n\n        selected = sorted(\n\n            selected,\n\n            key=lambda x: ranking.get(x, 999)\n\n        )[:ENTRY_RANK]\n\n    return selected\n\ndef get_recent_leader_pool(top3_history):\n\n    """직전 N개 월말 Top3 이력의 합집합."""\n\n    pool = set()\n\n    for top3_set in top3_history:\n\n        pool.update(top3_set)\n\n    return pool\n\ndef select_recovery_pullbacks(\n\n    signal_date,\n\n    ranked,\n\n    recent_leader_pool\n\n):\n\n    """\n\n    회복 구간 후보:\n\n    - 직전 6개 월말 중 적격 RS Top3 이력\n\n    - 현재도 적격 업종\n\n    - 최근 20거래일 고점 대비 -15%~-5%\n\n    - 현재 RS 순으로 최대 3개\n\n    """\n\n    if len(ranked) == 0 or not recent_leader_pool:\n\n        return []\n\n    current_dd = sector_dd_20.loc[signal_date]\n\n    candidates = [\n\n        sector\n\n        for sector in ranked.index\n\n        if sector in recent_leader_pool\n\n        and pd.notna(current_dd.get(sector, np.nan))\n\n        and RECOVERY_DD_MIN <= current_dd[sector] <= RECOVERY_DD_MAX\n\n    ]\n\n    return candidates[:ENTRY_RANK]\n\ndef previous_month_end_date(signal_date):\n\n    """현재 월말 이전의 가장 최근 월말 날짜."""\n\n    position = month_end_dates.get_indexer([signal_date])[0]\n\n    if position <= 0:\n\n        return None\n\n    return month_end_dates[position - 1]\n\ndef get_fg_oversold_rebound_signal(signal_date):\n\n    """\n\n    과매도 반등 조건:\n\n    - F&G <= 30\n\n    - Histogram > 0\n\n    - 현재 월말 Histogram > 직전 월말 Histogram\n\n    """\n\n    previous_date = previous_month_end_date(signal_date)\n\n    if previous_date is None:\n\n        return False, np.nan, np.nan, np.nan\n\n    fg_value = fear_greed_index.loc[signal_date]\n\n    hist_now = fg_histogram.loc[signal_date]\n\n    hist_previous = fg_histogram.loc[previous_date]\n\n    valid = (\n\n        pd.notna(fg_value)\n\n        and pd.notna(hist_now)\n\n        and pd.notna(hist_previous)\n\n    )\n\n    signal = (\n\n        valid\n\n        and fg_value <= FG_OVERSOLD_LEVEL\n\n        and hist_now > 0\n\n        and hist_now > hist_previous\n\n    )\n\n    return bool(signal), fg_value, hist_now, hist_previous\n\n# ============================================================\n\n# 5. 월말 목표 포트폴리오 생성\n\n# ============================================================\n\ndef build_targets(strategy_type="final_v2"):\n\n    """\n\n    strategy_type:\n\n    - final_v2   : 기존 V2\n\n    - final_v2_1 : 역추세 과매도 반등 시 비중 한 단계 확대\n\n    - final_v2_2 : 기존 V2.4 규칙 적용 (시트 주간 가점 모드가 W26_30_bonus10일 때)\n\n    - final_v2_5 : V2.4 + 역추세 고변동성 급락장 목표비중 절반\n\n    - final_v2_6 : V2.5 + Breadth 60~75% 구간 3개월 RS 순위\n\n    """\n\n    allowed = ("final_v2", "final_v2_1", "final_v2_2", "final_v2_5", "final_v2_6")\n\n    if strategy_type not in allowed:\n\n        raise ValueError(\n\n            f"strategy_type은 {allowed} 중 하나여야 합니다."\n\n        )\n\n    current_holdings = []\n\n    top3_history = deque(maxlen=RECOVERY_HISTORY_MONTHS)\n\n    signal_rows = []\n\n    targets = {}\n\n    warmup = max(\n\n        MOMENTUM_DAYS,\n\n        MA_DAYS,\n\n        KOSPI_HIGH_DAYS,\n\n        RECOVERY_HIGH_DAYS,\n\n        FG_HIGH_DAYS + FG_PERCENTILE_DAYS,\n\n    )\n\n    for signal_date in month_end_dates:\n\n        i = dates.get_loc(signal_date)\n\n        if i < warmup:\n\n            continue\n\n        price_now = sector_prices.loc[signal_date]\n\n        ma_now = ma120.loc[signal_date]\n\n        valid_breadth = price_now.notna() & ma_now.notna()\n\n        if valid_breadth.sum() == 0:\n\n            continue\n\n        breadth = (\n\n            price_now[valid_breadth]\n\n            > ma_now[valid_breadth]\n\n        ).mean()\n\n        ranked = rank_eligible_sectors(signal_date)\n\n        current_top3_set = set(ranked.head(ENTRY_RANK).index)\n\n        recent_leader_pool = get_recent_leader_pool(top3_history)\n\n        # [V2.6] 추세 회복 초기(60% <= Breadth < 75%)에만 빠른 주도업종 순위 적용.\n        # 기존 120일선 위 + 6개월 코스피 대비 RS>0 적격종목만 유지하고\n        # 순위만 코스피 대비 최근 63거래일 상대강도 기준으로 다시 정렬.\n        # 회복 리더 이력/Top3 신규/Top5 보유 완충 규칙은 V2.5와 동일.\n        trend_3m_rank_applied = (\n            strategy_type == "final_v2_6"\n            and BREADTH_TREND <= breadth < V26_TREND_RS3M_BREADTH_UPPER\n        )\n        if trend_3m_rank_applied and not ranked.empty:\n            rs3m_today = (\n                relative_strength.loc[signal_date]\n                / relative_strength.shift(63).loc[signal_date] - 1.0\n            )\n            valid_scores = rs3m_today.reindex(ranked.index).dropna()\n            # 3개월 RS가 결측인 경우에는 기존 순위로 안전하게 fallback.\n            if len(valid_scores) > 0:\n                order = valid_scores.sort_values(ascending=False).index\n                unranked = ranked.index.difference(order, sort=False)\n                ranked = ranked.reindex(order.append(unranked))\n\n\n        kospi_dd = kospi_dd_252.loc[signal_date]\n\n        previous_holdings = current_holdings.copy()\n\n        sector_target = pd.Series(\n\n            0.0,\n\n            index=sector_cols,\n\n            dtype=float\n\n        )\n\n        kospi_target = 0.0\n\n        base_kospi_target = 0.0\n\n        final_exposure = 0.0\n\n        top3_average_rs = np.nan\n\n        recovery_candidates = []\n\n        fg_boost_signal = False\n        cap_triggered = False\n        precap_kospi_exposure = 0.0\n\n        non_trend_base_exposure = np.nan\n\n        non_trend_regime = ""\n\n        fg_value = fear_greed_index.loc[signal_date]\n\n        fg_osc_value = fg_oscillator.loc[signal_date]\n\n        fg_signal_value = fg_signal.loc[signal_date]\n\n        fg_hist_value = fg_histogram.loc[signal_date]\n\n        previous_fg_hist = np.nan\n\n        mode = "CASH"\n\n        # A. 추세\n\n        if breadth >= BREADTH_TREND:\n\n            current_holdings = select_with_buffer(\n\n                ranked,\n\n                previous_holdings\n\n            )\n\n            if current_holdings:\n\n                final_exposure = 1.0\n\n                sector_target.loc[current_holdings] = (\n\n                    final_exposure / len(current_holdings)\n\n                )\n\n            mode = "TREND"\n\n        # B. 비추세\n\n        elif breadth >= BREADTH_NON_TREND:\n\n            top3_scores = ranked.head(ENTRY_RANK)\n\n            if len(top3_scores) > 0:\n\n                top3_average_rs = top3_scores.mean()\n\n            non_trend_base_exposure = get_non_trend_exposure(\n\n                top3_average_rs\n\n            )\n\n            final_exposure = non_trend_base_exposure\n\n            if strategy_type in ("final_v2_2", "final_v2_5", "final_v2_6"):\n\n                (\n\n                    final_exposure,\n\n                    non_trend_regime,\n\n                ) = adjust_non_trend_exposure_v22(\n\n                    signal_date,\n\n                    non_trend_base_exposure\n\n                )\n\n            current_holdings = select_with_buffer(\n\n                ranked,\n\n                previous_holdings\n\n            )\n\n            if current_holdings and final_exposure > 0:\n\n                sector_target.loc[current_holdings] = (\n\n                    final_exposure / len(current_holdings)\n\n                )\n\n            else:\n\n                final_exposure = 0.0\n\n                current_holdings = []\n\n            mode = (\n\n                f"NON_TREND_V22_{non_trend_regime}"\n\n                if strategy_type in ("final_v2_2", "final_v2_5", "final_v2_6")\n\n                else "NON_TREND"\n\n            )\n\n        # C. 회복\n\n        elif breadth >= BREADTH_CONTRARIAN:\n\n            recovery_candidates = select_recovery_pullbacks(\n\n                signal_date,\n\n                ranked,\n\n                recent_leader_pool\n\n            )\n\n            current_holdings = recovery_candidates.copy()\n\n            if current_holdings:\n\n                final_exposure = RECOVERY_EXPOSURE\n\n                sector_target.loc[current_holdings] = (\n\n                    final_exposure / len(current_holdings)\n\n                )\n\n                mode = "RECOVERY_LEADER_PULLBACK"\n\n            else:\n\n                current_holdings = []\n\n                final_exposure = 0.0\n\n                mode = "RECOVERY_CASH"\n\n        # D. 역추세\n\n        else:\n\n            current_holdings = []\n\n            base_kospi_target = get_overlay_exposure(kospi_dd)\n\n            kospi_target = base_kospi_target\n\n            if strategy_type in ("final_v2_1", "final_v2_2", "final_v2_5", "final_v2_6"):\n\n                (\n\n                    fg_boost_signal,\n\n                    fg_value,\n\n                    fg_hist_value,\n\n                    previous_fg_hist,\n\n                ) = get_fg_oversold_rebound_signal(signal_date)\n\n                if fg_boost_signal:\n\n                    kospi_target = increase_exposure_one_step(\n\n                        base_kospi_target\n\n                    )\n\n            # V2.5 적응형 고변동성 보호장치: 역추세 코스피 매수 부분에만 적용\n            # 낙폭 단계 + F&G 부스트로 목표비중을 산출한 다음 절반으로 제한\n            precap_kospi_exposure = float(kospi_target)\n            vol_now = kospi_vol60_annual.loc[signal_date]\n            vol_median_now = kospi_vol60_3y_median.loc[signal_date]\n            vol_ratio_now = kospi_vol60_shock_ratio.loc[signal_date]\n            cap_triggered = bool(\n                strategy_type in ("final_v2_5", "final_v2_6")\n                and pd.notna(kospi_dd) and kospi_dd <= V25_DD_THRESHOLD\n                and pd.notna(vol_ratio_now) and np.isfinite(vol_ratio_now)\n                and vol_ratio_now >= V25_VOL_MEDIAN_MULTIPLIER\n                and precap_kospi_exposure > 0\n            )\n            if cap_triggered:\n                kospi_target = float(precap_kospi_exposure * V25_POSITION_MULTIPLIER)\n\n            final_exposure = kospi_target\n\n            if kospi_target > 0:\n\n                mode = (\n\n                    "CONTRARIAN_KOSPI_FG_BOOST"\n\n                    if kospi_target > base_kospi_target\n\n                    else "CONTRARIAN_KOSPI"\n\n                )\n\n            else:\n\n                mode = "CASH"\n\n        if i + 1 < len(dates):\n\n            effective_date = dates[i + 1]\n\n            targets[effective_date] = {\n\n                "sector_weights": sector_target.copy(),\n\n                "kospi_weight": float(kospi_target),\n\n            }\n\n        else:\n\n            effective_date = pd.NaT\n\n        signal_rows.append({\n\n            "Signal_Date": signal_date,\n\n            "Effective_Date": effective_date,\n\n            "Strategy_Type": strategy_type,\n            "V26_3M_RS_Rerank": bool(trend_3m_rank_applied),\n\n            "Mode": mode,\n\n            "Breadth": breadth,\n\n            "KOSPI_DD_252": kospi_dd,\n\n            "Base_KOSPI_Exposure": base_kospi_target,\n            "PreCap_KOSPI_Exposure": precap_kospi_exposure,\n            "VOL60_Annual": kospi_vol60_annual.loc[signal_date],\n            "VOL60_3Y_Median": kospi_vol60_3y_median.loc[signal_date],\n            "VOL60_Shock_Ratio": kospi_vol60_shock_ratio.loc[signal_date],\n            "VOL60_Adaptive_Threshold": kospi_vol60_adaptive_threshold.loc[signal_date],\n            "V25_DD_Threshold": V25_DD_THRESHOLD,\n            "V25_Median_Multiplier": V25_VOL_MEDIAN_MULTIPLIER,\n            "V25_50pct_Cap_Triggered": cap_triggered,\n            "V25_50pct_Multiplier": (V25_POSITION_MULTIPLIER if cap_triggered else 1.0),\n\n            "Final_Exposure": final_exposure,\n\n            "Cash_Exposure": max(0.0, 1.0 - final_exposure),\n\n            "FG_Index": fg_value,\n\n            "FG_Oscillator": fg_osc_value,\n\n            "FG_Signal": fg_signal_value,\n\n            "FG_Histogram": fg_hist_value,\n\n            "Previous_Month_FG_Histogram": previous_fg_hist,\n\n            "FG_Oversold_Rebound": fg_boost_signal,\n\n            "Top3_Average_RS": top3_average_rs,\n\n            "NonTrend_Base_Exposure": non_trend_base_exposure,\n\n            "NonTrend_Regime": non_trend_regime,\n\n            "KOSPI_MA200": kospi_ma200.loc[signal_date],\n\n            "KOSPI_AbsMomentum_6M": kospi_abs_momentum_6m.loc[signal_date],\n\n            "Previous_Holdings": ", ".join(previous_holdings),\n\n            "Current_Holdings": (\n\n                "KOSPI"\n\n                if kospi_target > 0\n\n                else ", ".join(current_holdings)\n\n            ),\n\n            "Recovery_Candidates": ", ".join(recovery_candidates),\n\n            "Recent_6M_Leader_Pool": ", ".join(\n\n                sorted(recent_leader_pool)\n\n            ),\n\n            "Top3": ", ".join(ranked.head(ENTRY_RANK).index),\n\n            "Top5": ", ".join(ranked.head(HOLD_RANK).index),\n\n        })\n\n        # 현재 월 Top3는 현재 신호 산출 후 이력에 추가\n\n        top3_history.append(current_top3_set)\n\n    return pd.DataFrame(signal_rows), targets\n\n# ============================================================\n\n# 6. 백테스트 엔진\n\n# ============================================================\n\ndef run_backtest(strategy_type="final_v2"):\n\n    signals, targets = build_targets(\n\n        strategy_type=strategy_type\n\n    )\n\n    equity = pd.Series(\n\n        1.0,\n\n        index=dates,\n\n        dtype=float\n\n    )\n\n    daily_turnover = pd.Series(\n\n        0.0,\n\n        index=dates,\n\n        dtype=float\n\n    )\n\n    sector_weights = pd.Series(\n\n        0.0,\n\n        index=sector_cols,\n\n        dtype=float\n\n    )\n\n    kospi_weight = 0.0\n\n    rebalance_count = 0\n\n    for i in range(1, len(dates)):\n\n        date = dates[i]\n\n        previous_equity = equity.iloc[i - 1]\n\n        if date in targets:\n\n            target_sector = (\n\n                targets[date]["sector_weights"]\n\n                .reindex(sector_cols)\n\n                .fillna(0.0)\n\n            )\n\n            target_kospi = targets[date]["kospi_weight"]\n\n            turnover = (\n\n                (target_sector - sector_weights)\n\n                .abs()\n\n                .sum()\n\n                + abs(target_kospi - kospi_weight)\n\n            )\n\n            daily_turnover.loc[date] = turnover\n\n            if turnover > 1e-12:\n\n                rebalance_count += 1\n\n            previous_equity *= max(\n\n                0.0,\n\n                1 - TRANSACTION_COST * turnover\n\n            )\n\n            sector_weights = target_sector.copy()\n\n            kospi_weight = float(target_kospi)\n\n        daily_sector_return = (\n\n            sector_returns.loc[date]\n\n            .reindex(sector_cols)\n\n            .fillna(0.0)\n\n        )\n\n        daily_kospi_return = kospi_returns.loc[date]\n\n        if pd.isna(daily_kospi_return):\n\n            daily_kospi_return = 0.0\n\n        cash_weight = max(\n\n            0.0,\n\n            1.0\n\n            - sector_weights.sum()\n\n            - kospi_weight\n\n        )\n\n        portfolio_multiple = (\n\n            cash_weight\n\n            + (\n\n                sector_weights\n\n                * (1 + daily_sector_return)\n\n            ).sum()\n\n            + kospi_weight\n\n            * (1 + daily_kospi_return)\n\n        )\n\n        equity.loc[date] = previous_equity * portfolio_multiple\n\n        # 비중 드리프트 반영\n\n        if portfolio_multiple > 0:\n\n            sector_weights = (\n\n                sector_weights\n\n                * (1 + daily_sector_return)\n\n                / portfolio_multiple\n\n            )\n\n            kospi_weight = (\n\n                kospi_weight\n\n                * (1 + daily_kospi_return)\n\n                / portfolio_multiple\n\n            )\n\n    active_signals = (\n\n        signals.loc[\n\n            signals["Final_Exposure"] > 0,\n\n            "Effective_Date"\n\n        ]\n\n        .dropna()\n\n        .sort_values()\n\n    )\n\n    if len(active_signals) > 0:\n\n        live_start_date = pd.Timestamp(active_signals.iloc[0])\n\n    else:\n\n        live_start_date = equity.index[0]\n\n    live_start_loc = equity.index.get_loc(live_start_date)\n\n    live_base_value = (\n\n        equity.iloc[live_start_loc - 1]\n\n        if live_start_loc > 0\n\n        else equity.iloc[live_start_loc]\n\n    )\n\n    live_equity = equity.loc[live_start_date:] / live_base_value\n\n    data_years = (\n\n        equity.index[-1] - equity.index[0]\n\n    ).days / 365.25\n\n    live_years = (\n\n        live_equity.index[-1] - live_equity.index[0]\n\n    ).days / 365.25\n\n    data_cagr = (\n\n        equity.iloc[-1] / equity.iloc[0]\n\n    ) ** (1 / data_years) - 1\n\n    live_cagr = (\n\n        live_equity.iloc[-1] / live_equity.iloc[0]\n\n    ) ** (1 / live_years) - 1\n\n    live_drawdown = (\n\n        live_equity / live_equity.cummax() - 1\n\n    )\n\n    live_mdd = live_drawdown.min()\n\n    live_daily_returns = (\n\n        live_equity.pct_change().dropna()\n\n    )\n\n    live_std = live_daily_returns.std()\n\n    live_sharpe = (\n\n        live_daily_returns.mean()\n\n        / live_std\n\n        * np.sqrt(252)\n\n        if live_std > 0\n\n        else np.nan\n\n    )\n\n    downside_returns = live_daily_returns[\n\n        live_daily_returns < 0\n\n    ]\n\n    downside_std = downside_returns.std()\n\n    live_sortino = (\n\n        live_daily_returns.mean()\n\n        / downside_std\n\n        * np.sqrt(252)\n\n        if pd.notna(downside_std) and downside_std > 0\n\n        else np.nan\n\n    )\n\n    annual_volatility = live_std * np.sqrt(252)\n\n    monthly_returns = (\n\n        live_equity\n\n        .resample("ME")\n\n        .last()\n\n        .pct_change()\n\n        .dropna()\n\n    )\n\n    monthly_win_rate = (\n\n        (monthly_returns > 0).mean()\n\n        if len(monthly_returns) > 0\n\n        else np.nan\n\n    )\n\n    annual_turnover = (\n\n        daily_turnover.loc[live_start_date:].sum()\n\n        / live_years\n\n    )\n\n    return {\n\n        "Strategy_Type": strategy_type,\n\n        "Signals": signals,\n\n        "Equity": equity,\n\n        "Live_Equity": live_equity,\n\n        "Drawdown": equity / equity.cummax() - 1,\n\n        "Live_Drawdown": live_drawdown,\n\n        "Turnover": daily_turnover,\n\n        "Data_Start_Date": equity.index[0],\n\n        "Live_Start_Date": live_start_date,\n\n        "Data_CAGR": data_cagr,\n\n        "Live_CAGR": live_cagr,\n\n        "Live_MDD": live_mdd,\n\n        "Live_Sharpe": live_sharpe,\n\n        "Live_Sortino": live_sortino,\n\n        "Annual_Volatility": annual_volatility,\n\n        "Monthly_Win_Rate": monthly_win_rate,\n\n        "Ending_Multiple": live_equity.iloc[-1],\n\n        "Ending_Capital": INITIAL_CAPITAL * live_equity.iloc[-1],\n\n        "Annual_Turnover": annual_turnover,\n\n        "Rebalance_Count": rebalance_count,\n\n        "Targets": targets,\n\n    }\n\n# ============================================================\n\n\ndef signal_row_to_target_weights(signal_row):\n\n    """Signals 한 행을 자산별 목표비중으로 복원합니다."""\n\n    exposure = float(signal_row.get("Final_Exposure", 0.0) or 0.0)\n\n    holdings_text = str(signal_row.get("Current_Holdings", "") or "").strip()\n\n    weights = {}\n\n    if exposure > 1e-12:\n\n        if holdings_text in ("KOSPI", str(benchmark_col)):\n\n            weights[str(benchmark_col)] = exposure\n\n        else:\n\n            names = [x.strip() for x in holdings_text.split(",") if x.strip()]\n\n            if names:\n\n                each = exposure / len(names)\n\n                for name in names:\n\n                    weights[name] = weights.get(name, 0.0) + each\n\n    cash_weight = max(0.0, 1.0 - sum(weights.values()))\n\n    if cash_weight > 1e-12:\n\n        weights["CASH"] = cash_weight\n\n    return pd.Series(weights, dtype=float).sort_values(ascending=False)\n\n\ndef get_target_weights_from_result(result, effective_date=None, signal_row=None):\n\n    """effective_date가 있으면 Targets에서, 없으면 signal_row에서 복원합니다."""\n\n    if effective_date is not None and pd.notna(effective_date):\n\n        target = result["Targets"].get(pd.Timestamp(effective_date))\n\n        if target is not None:\n\n            parts = {}\n\n            sector_weights = target["sector_weights"].copy()\n\n            sector_weights = sector_weights[sector_weights.abs() > 1e-12]\n\n            for name, value in sector_weights.items():\n\n                parts[str(name)] = float(value)\n\n            kospi_weight = float(target.get("kospi_weight", 0.0))\n\n            if kospi_weight > 1e-12:\n\n                parts[str(benchmark_col)] = kospi_weight\n\n            cash_weight = max(0.0, 1.0 - sum(parts.values()))\n\n            if cash_weight > 1e-12:\n\n                parts["CASH"] = cash_weight\n\n            return pd.Series(parts, dtype=float).sort_values(ascending=False)\n\n    if signal_row is None:\n\n        return pd.Series({"CASH": 1.0}, dtype=float)\n\n    return signal_row_to_target_weights(signal_row)\n\n\ndef build_position_change_table(current_weights, next_weights):\n\n    assets = sorted(set(current_weights.index).union(set(next_weights.index)))\n\n    rows = []\n\n    for asset in assets:\n\n        cur = float(current_weights.get(asset, 0.0))\n\n        nxt = float(next_weights.get(asset, 0.0))\n\n        delta = nxt - cur\n\n        if cur <= 1e-12 and nxt > 1e-12:\n\n            change_type = "신규"\n\n        elif cur > 1e-12 and nxt <= 1e-12:\n\n            change_type = "청산"\n\n        elif delta > 1e-12:\n\n            change_type = "확대"\n\n        elif delta < -1e-12:\n\n            change_type = "축소"\n\n        else:\n\n            change_type = "유지"\n\n        rows.append({\n\n            "자산": "현금" if asset == "CASH" else asset,\n\n            "이번달비중": cur,\n\n            "다음달목표비중": nxt,\n\n            "변화폭_p": delta * 100,\n\n            "변화": change_type,\n\n        })\n\n    return pd.DataFrame(rows)\n\n\ndef display_position_table(title, weights, as_of_text):\n\n    df = weights.rename_axis("자산").reset_index(name="비중")\n\n    df["자산"] = df["자산"].replace({"CASH": "현금"})\n\n    print(f"\\n[{title}] {as_of_text}")\n\n    display(df.style.format({"비중": "{:.0%}"}))\n\n    return df\n\n# 7. V2.5 / V2.6 동일 엔진 비교\n# ============================================================\nWEEKLY_RANK_MODE = "W26_30_bonus10"  # 기존 V2.5 주간 가점 메인 유지\nbase_v25 = run_backtest("final_v2_5")\nfinal_v26 = run_backtest("final_v2_6")\n\n# 같은 시작일·끝일을 사용하고 2026년은 연초 대비 수익률로 산출\ndef shared_start_date(*runs):\n    return max(r["Live_Start_Date"] for r in runs)\n\nCOMPARISON_START = shared_start_date(base_v25, final_v26)\n\ndef annualized_metrics(curve, start_date, end_date=None):\n    c = curve.loc[start_date:end_date].astype(float)\n    if len(c) < 2:\n        return {"CAGR": np.nan, "MDD": np.nan, "EndingMultiple": np.nan}\n    # 연간 시작 수익률을 첫 거래일 이전 종가부터 반영할 수 있도록 anchor 사용\n    pos = curve.index.get_loc(c.index[0])\n    anchor = curve.iloc[pos - 1] if pos > 0 else c.iloc[0]\n    eq = pd.concat([pd.Series([anchor], index=[curve.index[pos-1] if pos > 0 else c.index[0]]), c]) if pos > 0 else c\n    years = (eq.index[-1] - eq.index[0]).days / 365.25\n    return {\n        "CAGR": ((eq.iloc[-1] / eq.iloc[0]) ** (1 / years) - 1) if years > 0 else np.nan,\n        "MDD": (eq / eq.cummax() - 1).min(),\n        "EndingMultiple": eq.iloc[-1] / eq.iloc[0],\n    }\n\ndef strategy_metrics(result, name):\n    # 기존 코드는 Live_Equity를 첫 적용일 직전 종가로 정규화해 계산합니다.\n    c = result["Equity"].loc[COMPARISON_START:]\n    first_pos = result["Equity"].index.get_loc(COMPARISON_START)\n    anchor = result["Equity"].iloc[first_pos - 1] if first_pos > 0 else c.iloc[0]\n    span = (c.index[-1] - c.index[0]).days / 365.25\n    cagr = (c.iloc[-1] / c.iloc[0]) ** (1 / span) - 1\n    dd = (c / c.cummax() - 1).min()\n    # 2026년 전년도 마지막 거래일 대비: 완전한 연초 수익률\n    year_cur = result["Equity"].loc["2026-01-01":]\n    year_2025 = result["Equity"].loc[:"2025-12-31"]\n    ret26 = year_cur.iloc[-1] / year_2025.iloc[-1] - 1 if len(year_cur) and len(year_2025) else np.nan\n    dd26 = (year_cur / pd.concat([pd.Series([year_2025.iloc[-1]], index=[year_2025.index[-1]]), year_cur]).cummax().loc[year_cur.index] - 1).min() if len(year_cur) and len(year_2025) else np.nan\n    older = c.loc[:"2025-12-31"]\n    years_old = (older.index[-1] - older.index[0]).days/365.25 if len(older) >= 2 else np.nan\n    cagr_old = (older.iloc[-1]/older.iloc[0])**(1/years_old)-1 if len(older)>=2 else np.nan\n    return {"전략": name, "CAGR": cagr, "전체_MDD": dd,\n            "2018_2025_CAGR": cagr_old, "2026_YTD": ret26, "2026_MDD": dd26,\n            "누적자산배율": c.iloc[-1] / anchor,\n            "연간회전율": result["Annual_Turnover"]}\n\ncompare = pd.DataFrame([\n    strategy_metrics(base_v25, "기존 V2.5"),\n    strategy_metrics(final_v26, "개선 V2.6 (60~75%: 3M RS Top3)"),\n])\nprint("\\n" + "="*84)\nprint("V2.5 vs V2.6 성과 비교")\nprint("="*84)\nprint("데이터:", dates.min().date(), "~", dates.max().date())\nprint("월말 종가 신호 → 다음 거래일 적용 / 편도 매매비용 0.10%")\nprint("[변경 조건] Breadth<30%, DD<=-24%, 현재 VOL60/과거3년 중앙값>=2.0 → 코스피 목표비중 절반")\nprint("[중앙값 기준] 이전 756거래일 60일 변동성, 최근 63거래일 제외 / 초기 최소 252관측")\nprint("[V2.6 추가] Breadth 60~75%: 기존 120MA/6M RS 적격 유지, 업종 순위만 3M RS로 재정렬")\nprint(compare.to_string(index=False, float_format=lambda v: f"{v:.5f}"))\ndisplay(compare.style.format({\n    "CAGR": "{:.2%}", "전체_MDD": "{:.2%}", "2018_2025_CAGR": "{:.2%}",\n    "2026_YTD": "{:.2%}", "2026_MDD": "{:.2%}",\n    "누적자산배율": "{:.2f}배", "연간회전율": "{:.2f}배",\n}))\n\n# ============================================================\n# 8. 연도별 수익률 / 월말 신호 / 최근 임시 신호\n# ============================================================\ndef yearly_return_table(curve):\n    results = {}\n    for y in sorted(curve.index.year.unique()):\n        if y < COMPARISON_START.year: continue\n        grp = curve[curve.index.year == y]\n        if grp.empty: continue\n        first_idx = curve.index.get_loc(grp.index[0])\n        anchor = curve.iloc[first_idx-1] if first_idx else grp.iloc[0]\n        results[y] = grp.iloc[-1] / anchor - 1\n    return pd.Series(results)\n\n# 연도별 수익률: 기존 V2.5 제외, 코스피와 최종 V2.5만 비교\n# 같은 날짜의 종가 기준으로 각 연도 직전 연말 대비 수익률 계산\n# KOSPI는 비용 없는 지수 자체 수익률, V2.6은 매매비용 반영 전략 수익률\nkospi_benchmark = kospi.reindex(dates).dropna()\nyearly = pd.concat([\n    yearly_return_table(kospi_benchmark).rename("KOSPI"),\n    yearly_return_table(final_v26["Equity"]).rename("최종V2.6"),\n], axis=1).sort_index()\nyearly["KOSPI대비초과수익률_p"] = (yearly["최종V2.6"] - yearly["KOSPI"]) * 100\nprint("\\n[연도별 수익률 · KOSPI vs 최종 V2.6]")\ndisplay(yearly.style.format({\n    "KOSPI": "{:.2%}",\n    "최종V2.6": "{:.2%}",\n    "KOSPI대비초과수익률_p": "{:+.2f}%p",\n}))\n\nsignals_base_v25 = base_v25["Signals"].copy()\nsignals_final_v26 = final_v26["Signals"].copy()\nwith_effective = signals_final_v26[signals_final_v26["Effective_Date"].notna()]\nif len(with_effective):\n    confirmed = with_effective.iloc[-1]\n    print("\\n[마지막 적용 가능한 월말 확정 신호]", confirmed["Signal_Date"].date(),\n          "적용일", confirmed["Effective_Date"].date())\n    print("상태:", confirmed["Mode"], "/ 목표 주식:", f"{confirmed[\'Final_Exposure\']:.0%}",\n          "/ 현금:", f"{confirmed[\'Cash_Exposure\']:.0%}",\n          "/ 코스피 60일 연율화 변동성:", f"{confirmed[\'VOL60_Annual\']:.1%}",\n          "/ 과거 3년 중앙값:", f"{confirmed[\'VOL60_3Y_Median\']:.1%}",\n          "/ 충격배율:", f"{confirmed[\'VOL60_Shock_Ratio\']:.2f}배")\n\nlast_signal = signals_final_v26.iloc[-1]\nif pd.isna(last_signal["Effective_Date"]):\n    from datetime import datetime as _datetime\n    # 데이터가 당월 중간에서 끝났으면 실매매에 사용할 \'확정\' 신호가 아님.\n    last_date = pd.Timestamp(dates[-1])\n    current_month = pd.Timestamp(_datetime.now().date()).to_period("M")\n    unfinished = last_date.to_period("M") == current_month\n    label = "월중 임시 신호 (실매매 미확정)" if unfinished else "마지막 데이터 기준 신호 (다음 거래일 데이터 없음)"\n    print("\\n[" + label + "]", last_signal["Signal_Date"].date())\n    print("상태:", last_signal["Mode"], "/ 예상 주식 비중:", f"{last_signal[\'Final_Exposure\']:.0%}",\n          "/ 예상 현금:", f"{last_signal[\'Cash_Exposure\']:.0%}",\n          "/ 고변동성 제한:", bool(last_signal["V25_50pct_Cap_Triggered"]),\n          "/ 3년 중앙값:", f"{last_signal[\'VOL60_3Y_Median\']:.1%}",\n          "/ 충격배율:", f"{last_signal[\'VOL60_Shock_Ratio\']:.2f}배")\n\n\n# 대시보드 확정/임시 상세 출력은 기존 Streamlit 렌더러에서 담당합니다.\n\nmonth_compare = signals_final_v26.merge(\n    signals_base_v25[["Signal_Date","Final_Exposure","Cash_Exposure","Mode"]].rename(columns={\n        "Final_Exposure":"V25_기존주식비중","Cash_Exposure":"V25_기존현금","Mode":"V25_Mode"\n    }), on="Signal_Date", how="left"\n)\nmonth_compare = month_compare.rename(columns={\n    "Final_Exposure":"V26_개선주식비중", "Cash_Exposure":"V26_개선현금"\n})\nmonth_compare["비중변화_p"] = (month_compare["V26_개선주식비중"]-month_compare["V25_기존주식비중"])*100\nchanged = month_compare[month_compare["V25_50pct_Cap_Triggered"]].copy()\nprint("\\n[비중 제한이 실제 발동한 월말]")\nif len(changed):\n    display(changed[["Signal_Date", "Effective_Date", "Breadth", "KOSPI_DD_252", "VOL60_Annual",\n                    "VOL60_3Y_Median", "VOL60_Shock_Ratio", "V25_기존주식비중", "V26_개선주식비중",\n                    "V25_50pct_Cap_Triggered"]].style.format({\n        "Breadth":"{:.1%}", "KOSPI_DD_252":"{:.1%}", "VOL60_Annual":"{:.1%}",\n        "VOL60_3Y_Median":"{:.1%}", "VOL60_Shock_Ratio":"{:.2f}배",\n        "V25_기존주식비중":"{:.0%}", "V26_개선주식비중":"{:.0%}"\n    }))\nelse:\n    print("해당 기간에 발동 이력이 없습니다.")\n\n# ============================================================\n# 9. 이번달 포지션 / 다음달 목표 포지션 / 변화내역\n# ============================================================\ncurrent_position_df = pd.DataFrame(columns=["자산", "비중"])\nnext_position_df = pd.DataFrame(columns=["자산", "비중"])\nposition_change_df = pd.DataFrame(columns=["자산", "이번달비중", "다음달목표비중", "변화폭_p", "변화"])\n\nif len(with_effective):\n    current_signal_row = with_effective.iloc[-1]\n    current_weights = get_target_weights_from_result(\n        final_v26,\n        effective_date=current_signal_row["Effective_Date"],\n        signal_row=current_signal_row,\n    )\n    current_asof = (\n        f"기준 신호일 {pd.Timestamp(current_signal_row[\'Signal_Date\']).date()} / "\n        f"적용일 {pd.Timestamp(current_signal_row[\'Effective_Date\']).date()}"\n    )\n    current_position_df = display_position_table("이번달 포지션", current_weights, current_asof)\nelse:\n    current_weights = pd.Series({"CASH": 1.0}, dtype=float)\n    print("\\n[이번달 포지션] 확정된 적용 포지션이 없습니다.")\n\nif len(signals_final_v26):\n    next_signal_row = signals_final_v26.iloc[-1]\n    next_weights = get_target_weights_from_result(\n        final_v26,\n        effective_date=next_signal_row["Effective_Date"],\n        signal_row=next_signal_row,\n    )\n    next_label = "다음달 목표 포지션(임시)" if pd.isna(next_signal_row["Effective_Date"]) else "다음달 목표 포지션(확정)"\n    effective_text = "미확정" if pd.isna(next_signal_row["Effective_Date"]) else str(pd.Timestamp(next_signal_row["Effective_Date"]).date())\n    next_asof = (\n        f"기준 신호일 {pd.Timestamp(next_signal_row[\'Signal_Date\']).date()} / "\n        f"적용예정일 {effective_text}"\n    )\n    next_position_df = display_position_table(next_label, next_weights, next_asof)\nelse:\n    next_weights = pd.Series({"CASH": 1.0}, dtype=float)\n    print("\\n[다음달 목표 포지션] 신호 데이터가 없습니다.")\n\nposition_change_df = build_position_change_table(current_weights, next_weights)\nprint("\\n[이번달 → 다음달 포지션 변화]")\ndisplay(position_change_df.style.format({\n    "이번달비중": "{:.0%}",\n    "다음달목표비중": "{:.0%}",\n    "변화폭_p": "{:+.1f}%p",\n}))\n\n# ============================================================\n# 9-1. 최근 월별 포지션 흐름 (전체 이력 대신 최근 N개월만)\n# 기본: 확정 4개월 + 최신 월중 임시 신호 1개\n# ============================================================\nRECENT_CONFIRMED_MONTHS = 4  # 복잡하면 3, 더 보고 싶으면 6으로 변경\n\n\ndef format_target_allocation(weights):\n    """자산별 목표 비중을 간결하게 한 줄로 표시합니다."""\n    pieces = []\n    for asset, weight in weights.sort_values(ascending=False).items():\n        if float(weight) <= 0.000001:\n            continue\n        name = "현금" if asset == "CASH" else str(asset)\n        pieces.append(f"{name} {weight*100:.1f}%")\n    return " / ".join(pieces) if pieces else "현금 100.0%"\n\n\ndef format_monthly_trade_changes(before, after):\n    """현금을 제외한 신규/청산/비중 증감만 요약합니다."""\n    if before is None:\n        return "이전 신호 없음"\n    events = []\n    names = sorted((set(before.index) | set(after.index)) - {"CASH"})\n    for name in names:\n        old = float(before.get(name, 0.0))\n        new = float(after.get(name, 0.0))\n        diff_pp = 100 * (new - old)\n        if abs(diff_pp) < 0.01:\n            continue\n        if old < 1e-8 and new > 1e-8:\n            label = "신규"\n        elif old > 1e-8 and new < 1e-8:\n            label = "청산"\n        else:\n            label = "확대" if diff_pp > 0 else "축소"\n        events.append(f"{name} {label} {diff_pp:+.1f}%p")\n    cash_diff_pp = 100 * (float(after.get("CASH", 0.0)) - float(before.get("CASH", 0.0)))\n    if abs(cash_diff_pp) >= 0.01:\n        events.append(f"현금 {cash_diff_pp:+.1f}%p")\n    return " / ".join(events) if events else "변경 없음"\n\n\ndef make_recent_monthly_position_history(result, signals, n_confirmed=4):\n    """최근 N개 확정 신호와 최신 임시 신호를 한 표에 표시합니다."""\n    if signals.empty:\n        return pd.DataFrame(columns=["운용월", "신호일", "구분", "목표 포지션", "전월 대비 변화"])\n\n    confirmed_signals = signals[signals["Effective_Date"].notna()].tail(n_confirmed)\n    positions = list(confirmed_signals.index)\n    if pd.isna(signals.iloc[-1]["Effective_Date"]):\n        positions.append(signals.index[-1])\n\n    outputs = []\n    for row_index in positions:\n        row = signals.loc[row_index]\n        current = get_target_weights_from_result(\n            result,\n            effective_date=row["Effective_Date"],\n            signal_row=row,\n        )\n        # 화면에서 첫 번째로 보이는 월도 직전 실제 월말 신호와 비교\n        prior = signals.loc[:row_index].iloc[:-1]\n        prev_weights = None\n        if not prior.empty:\n            previous_row = prior.iloc[-1]\n            prev_weights = get_target_weights_from_result(\n                result,\n                effective_date=previous_row["Effective_Date"],\n                signal_row=previous_row,\n            )\n        is_provisional = pd.isna(row["Effective_Date"])\n        operation_month = (\n            (pd.Timestamp(row["Signal_Date"]).to_period("M") + 1)\n            if is_provisional else pd.Timestamp(row["Effective_Date"]).to_period("M")\n        )\n        outputs.append({\n            "운용월": str(operation_month),\n            "신호일": pd.Timestamp(row["Signal_Date"]).strftime("%Y-%m-%d"),\n            "구분": "임시/미확정" if is_provisional else "확정",\n            "목표 포지션": format_target_allocation(current),\n            "전월 대비 변화": format_monthly_trade_changes(prev_weights, current),\n        })\n    return pd.DataFrame(outputs)\n\n\n\n# ============================================================\n# 9-2. 전체 월별 포지션 이력 (엑셀에만 저장, 화면에는 출력하지 않음)\n# - 확정 월말 신호 전체 + 최신 데이터 월중 임시 신호(별도 표시)\n# - 월별 요약 / 자산별 가로 비중표 / 월별 실제 목표 변경 내역\n# - 신호 목표 비중이며 실제 계좌의 가격변동 후 비중과는 다름\n# ============================================================\n\ndef build_full_monthly_portfolio_history(result, signals):\n    summary_rows = []\n    weight_rows = []\n    change_rows = []\n    previous_weights = None\n    portfolio_assets = [str(benchmark_col)] + [str(x) for x in sector_cols] + ["현금"]\n\n    for _, row in signals.iterrows():\n        signal_date = pd.Timestamp(row["Signal_Date"])\n        effective_date = row["Effective_Date"]\n        provisional = pd.isna(effective_date)\n        # 해당 데이터에 \'다음 거래일\'이 없으면 확정 운용월로 간주하지 않습니다.\n        operation_month = (\n            str(signal_date.to_period("M") + 1)\n            if provisional else str(pd.Timestamp(effective_date).to_period("M"))\n        )\n        weights = get_target_weights_from_result(\n            result, effective_date=effective_date, signal_row=row\n        )\n        pretty_weights = {\n            ("현금" if str(name) == "CASH" else str(name)): float(value)\n            for name, value in weights.items()\n        }\n        current_cash = float(pretty_weights.get("현금", 0.0))\n        current_kospi = float(pretty_weights.get(str(benchmark_col), 0.0))\n        sectors_now = [(name, value) for name, value in pretty_weights.items()\n                       if name not in ("현금", str(benchmark_col)) and value > 1e-8]\n        sectors_now.sort(key=lambda x: x[1], reverse=True)\n        pcts = [float(v) for v in pretty_weights.values()]\n        if abs(sum(pcts) - 1.0) > 1e-7:\n            raise ValueError(f"{signal_date.date()} 목표 포지션 비중 합계 오류: {sum(pcts):.8f}")\n\n        summary_rows.append({\n            "운용월": operation_month,\n            "신호일": signal_date.strftime("%Y-%m-%d"),\n            "적용일": "미확정" if provisional else pd.Timestamp(effective_date).strftime("%Y-%m-%d"),\n            "구분": "임시/미확정" if provisional else "확정",\n            "시장모드": row.get("Mode", ""),\n            "Breadth": float(row["Breadth"]) if pd.notna(row["Breadth"]) else None,\n            "코스피DD252": float(row["KOSPI_DD_252"]) if pd.notna(row["KOSPI_DD_252"]) else None,\n            "코스피VOL60": float(row["VOL60_Annual"]) if pd.notna(row["VOL60_Annual"]) else None,\n            "3년VOL60중앙값": float(row["VOL60_3Y_Median"]) if pd.notna(row["VOL60_3Y_Median"]) else None,\n            "현재/중앙값(배)": float(row["VOL60_Shock_Ratio"]) if pd.notna(row["VOL60_Shock_Ratio"]) else None,\n            "50%제한발동": bool(row.get("V25_50pct_Cap_Triggered", False)),\n            "코스피": current_kospi,\n            "업종합계": sum(v for _, v in sectors_now),\n            "현금": current_cash,\n            "주식합계": 1.0 - current_cash,\n            "업종1": sectors_now[0][0] if len(sectors_now) >= 1 else "",\n            "업종1비중": sectors_now[0][1] if len(sectors_now) >= 1 else 0.0,\n            "업종2": sectors_now[1][0] if len(sectors_now) >= 2 else "",\n            "업종2비중": sectors_now[1][1] if len(sectors_now) >= 2 else 0.0,\n            "업종3": sectors_now[2][0] if len(sectors_now) >= 3 else "",\n            "업종3비중": sectors_now[2][1] if len(sectors_now) >= 3 else 0.0,\n            "목표 포지션": format_target_allocation(weights),\n            "전월 대비 변화": format_monthly_trade_changes(previous_weights, weights),\n        })\n        weight_row = {"운용월": operation_month, "신호일": signal_date.strftime("%Y-%m-%d"),\n                      "구분": "임시/미확정" if provisional else "확정"}\n        for name in portfolio_assets:\n            weight_row[name] = pretty_weights.get(name, 0.0)\n        weight_row["합계"] = sum(weight_row[name] for name in portfolio_assets)\n        weight_rows.append(weight_row)\n\n        if previous_weights is not None:\n            all_assets = sorted(set(previous_weights.index) | set(weights.index))\n            for name in all_assets:\n                old = float(previous_weights.get(name, 0.0))\n                new = float(weights.get(name, 0.0))\n                delta = new - old\n                if abs(delta) < 1e-8:\n                    continue\n                action = ("신규" if old < 1e-8 and new > 1e-8 else\n                          "청산" if old > 1e-8 and new < 1e-8 else\n                          "확대" if delta > 0 else "축소")\n                change_rows.append({\n                    "운용월": operation_month,\n                    "신호일": signal_date.strftime("%Y-%m-%d"),\n                    "구분": "임시/미확정" if provisional else "확정",\n                    "자산": "현금" if name == "CASH" else str(name),\n                    "변화": action,\n                    "직전목표비중": old,\n                    "이번목표비중": new,\n                    "변화폭(%p)": delta * 100,\n                })\n        previous_weights = weights\n\n    summary_df = pd.DataFrame(summary_rows)\n    weight_df = pd.DataFrame(weight_rows)\n    trades_df = pd.DataFrame(change_rows, columns=[\n        "운용월", "신호일", "구분", "자산", "변화",\n        "직전목표비중", "이번목표비중", "변화폭(%p)",\n    ])\n    return summary_df, weight_df, trades_df\n\n\nall_monthly_summary, all_monthly_weights, all_monthly_trades = (\n    build_full_monthly_portfolio_history(final_v26, signals_final_v26)\n)\n\nrecent_monthly_positions = make_recent_monthly_position_history(\n    final_v26, signals_final_v26, RECENT_CONFIRMED_MONTHS\n)\nprint(f"\\n[최근 월별 목표 포지션 흐름: 확정 {RECENT_CONFIRMED_MONTHS}개월 + 최신 임시 신호]")\nprint("※ 전월 대비 변화는 해당 운용월의 목표 비중과 직전 월말 신호 목표 비중 비교입니다.")\nprint("※ 목표 비중은 실제 가격 변동에 따른 현재 보유 비중과 다를 수 있습니다.")\ndisplay(recent_monthly_positions)\n\n# 10. 누적수익률 / 낙폭 / 적응형 고변동성 신호 시각화\n# ============================================================\nplt.rcParams["axes.unicode_minus"] = False\nplot_start = COMPARISON_START\ncurves = pd.DataFrame({\n    "V2.5 baseline": base_v25["Equity"].loc[plot_start:],\n    "V2.6 RS3M adaptive": final_v26["Equity"].loc[plot_start:],\n    "KOSPI": kospi.loc[plot_start:] / kospi.loc[plot_start],\n})\ncurves = curves.div(curves.iloc[0])\nfig, ax = plt.subplots(figsize=(12,5))\nfor col in curves:\n    ax.plot(curves.index, curves[col], label=col, linewidth=1.8)\nax.set_title("KOSPI monthly strategy | Equity growth (log scale)")\nax.set_yscale("log")\nax.grid(alpha=.25)\nax.legend()\nplt.tight_layout()\nplt.show()\n\nfig, ax = plt.subplots(figsize=(12,4))\nfor col in curves:\n    dd_series = (curves[col] / curves[col].cummax() - 1) * 100\n    ax.plot(curves.index, dd_series, label=col, linewidth=1.6)\nax.set_title("Drawdown (%) | V2.5 vs V2.6 vs KOSPI")\nax.grid(alpha=.25)\nax.legend()\nplt.tight_layout()\nplt.show()\n\nfig, ax = plt.subplots(figsize=(12,4))\nax.plot(kospi_vol60_annual.index, kospi_vol60_annual * 100,\n        label="KOSPI 60-day annualized volatility")\nax.plot(kospi_vol60_adaptive_threshold.index, kospi_vol60_adaptive_threshold * 100,\n        linestyle="--", label="Adaptive threshold: 3-year median x 2")\nax.set_title("60-day annualized volatility vs adaptive threshold")\nax.grid(alpha=.25)\nax.legend()\nplt.tight_layout()\nplt.show()\n\n# ============================================================\n# 11. 결과 엑셀 자동 저장 및 다운로드\n# ============================================================\n\n# ============================================================\nresult_file = "국장_V2_6_3개월RS_적응형변동성_백테스트.xlsx"\ndaily_result = pd.DataFrame({\n    "V25_Baseline_Equity": base_v25["Equity"], "V26_Equity": final_v26["Equity"],\n    "V25_Baseline_Drawdown": base_v25["Drawdown"], "V26_Drawdown": final_v26["Drawdown"],\n    "KOSPI": kospi, "KOSPI_DD252": kospi_dd_252,\n    "KOSPI_VOL60_Annual": kospi_vol60_annual,\n    "KOSPI_VOL60_3Y_Median": kospi_vol60_3y_median,\n    "KOSPI_VOL60_Ratio": kospi_vol60_shock_ratio,\n    "KOSPI_VOL60_Adaptive_Threshold": kospi_vol60_adaptive_threshold,\n    "V25_Baseline_Turnover": base_v25["Turnover"], "V26_Turnover": final_v26["Turnover"],\n})\n# 주간 가점 진단: 원본 V2.4의 업종 선정방식을 그대로 유지\nlatest_signal_date = signals_final_v26.iloc[-1]["Signal_Date"]\nlatest_ranked = rank_eligible_sectors(latest_signal_date)\nlatest_row = signals_final_v26.iloc[-1]\nif (BREADTH_TREND <= float(latest_row["Breadth"]) < V26_TREND_RS3M_BREADTH_UPPER):\n    rs3_latest = relative_strength.loc[latest_signal_date] / relative_strength.shift(63).loc[latest_signal_date] - 1.0\n    rs3_latest = rs3_latest.reindex(latest_ranked.index).dropna()\n    latest_ranked = latest_ranked.reindex(rs3_latest.sort_values(ascending=False).index)\nlatest_freqs = get_weekly_rank_frequencies(latest_signal_date)\nlatest_cnt = latest_freqs.get((0.30,26), pd.Series(dtype=float))\nlatest_rs = relative_momentum.loc[latest_signal_date].reindex(latest_ranked.index)\nrank_diag = pd.DataFrame({\n    "6M_KOSPI_RS": latest_rs,\n    "26주_주간상위30퍼센트_횟수": latest_cnt.reindex(latest_ranked.index),\n})\nrank_diag["주간가점"] = WEEKLY_BONUS_COEF * rank_diag["26주_주간상위30퍼센트_횟수"].fillna(0) / 26\nrank_diag["최종선정점수"] = rank_diag["6M_KOSPI_RS"] + rank_diag["주간가점"]\nrank_diag["3M_KOSPI_RS"] = (relative_strength.loc[latest_signal_date] / relative_strength.shift(63).loc[latest_signal_date] - 1.0).reindex(rank_diag.index)\nrank_diag["V2.6_현재국면적용순위"] = np.arange(1, len(rank_diag)+1)\nrank_diag["V2.6_3M순위구간"] = bool(latest_row["V26_3M_RS_Rerank"])\n\nwith pd.ExcelWriter(result_file, engine="openpyxl") as w:\n    compare.to_excel(w, sheet_name="전략비교", index=False)\n    yearly.to_excel(w, sheet_name="연도별수익률")\n    month_compare.to_excel(w, sheet_name="월말비중비교", index=False)\n    changed.to_excel(w, sheet_name="고변동성제한발동월", index=False)\n    current_position_df.to_excel(w, sheet_name="이번달포지션", index=False)\n    next_position_df.to_excel(w, sheet_name="다음달목표포지션", index=False)\n    position_change_df.to_excel(w, sheet_name="포지션변화", index=False)\n    recent_monthly_positions.to_excel(w, sheet_name="최근월별포지션", index=False)\n    all_monthly_summary.to_excel(w, sheet_name="전체월별포지션", index=False)\n    all_monthly_weights.to_excel(w, sheet_name="월별자산비중", index=False)\n    all_monthly_trades.to_excel(w, sheet_name="월별매매변화", index=False)\n    final_v26["Signals"].to_excel(w, sheet_name="V2_6_월말신호", index=False)\n    base_v25["Signals"].to_excel(w, sheet_name="V2_5_기존신호", index=False)\n    rank_diag.to_excel(w, sheet_name="최신ETF선정점수")\n    daily_result.to_excel(w, sheet_name="일별성과_변동성")\n    fg_components.to_excel(w, sheet_name="기존FearGreed지표")\nprint(f"\\n[전체 월별 이력은 엑셀에 저장] {len(all_monthly_summary)}개월 신호, "\n      f"{len(all_monthly_trades)}건의 목표비중 변화")\nprint("시트: 전체월별포지션 / 월별자산비중 / 월별매매변화")\nprint("\\n엑셀 저장:", result_file)\nfiles.download(result_file)\n'

US_MONTHLY_REBALANCE_SRC = '# -*- coding: utf-8 -*-\n# 미국 V8.1 개선 2조건 · 대시보드 버전\n# 사용자 업로드 HTS 종가 기반. 현재 데이터 범위만 사용 (외부 시세 다운로드 없음)\n# 월말 신호 -> 익월 첫 거래일 종가 체결 -> 다음 거래일 수익 반영\n# 모델 선택: PARAM_SET = \'RESEARCH_TWO\'(개선안 기본), \'SUPER70\'(기존 V8.2), 기타 비교조건\n# ORIGINAL: 원본 52개 V8.1 (80/5/50/50)\n# SUPER70: 초강세 Breadth 70%, NASDAQ RS 5%, 비추세 50%, 금속 보조 50% (기존)\n# RESEARCH_TWO: Breadth 70%, NASDAQ RS 3.5%, 비추세 25%+금속 보조 50%, 회복 50% (개선안)\n# BALANCED: (80/3.5/25/75) 안정성 검증용\n# RESEARCH70: (70/3.5/25/75) 과거 데이터 조정 연구용\n# 백테스트에 사용한 시세 데이터 기간·포트폴리오 구성·배당처리 방식에 유의.\n# 최근 수익률은 동일 데이터로 수치 탐색한 \'표본 내\' 결과입니다.\n\n# -*- coding: utf-8 -*-\n# 미국시장 ETF V8.1 · 확장 52개 (기존 36개 전환 가능)\n# 사용방법: Google Colab 새 셀에 전체 붙여넣기 -> HTS 종가 엑셀 업로드\n# USE_EXTRA_16=True: 매매 유니버스 기존 52개, False: 기존 36개\n# XLV/XLY/XLC/IWM/RSP는 상대강도 PDF 분석 전용 (매매 및 Breadth 제외)\n# 추가 ETF가 엑셀에 없거나 유효 종가 127일 미만이면 자동 제외.\n# 시세가 충분히 쌓이면 자동 편입. 누락된 ETF는 사전에 소급 편입하지 않음.\n# 매월 마지막 거래일 종가 신호 -> 다음 거래일 종가 체결.\n# 전체 평가기간 SPY/QQQ 비교, 편도 수수료 0.1%.\n#주의: 업로드한 종가가 배당금 포함 수정종가인지 확인 필요.\n\n# -*- coding: utf-8 -*-\n\n# ============================================================\n\n# 미국시장 V8.1 개선 2조건 · NASDAQ RS 3.5% / 비추세 업종 25% + 금속 50%\n\n#\n\n# [V8.1 수정사항]\n\n# - Breadth >= 80%:\n\n#   S&P500 vs NASDAQ100 선택을 기존 3개월 단독에서\n\n#   1개월 + 3개월 + 6개월 절대모멘텀 평균으로 변경\n\n#\n\n# - 40% <= Breadth < 60%:\n\n#   종목 적격조건(종가 > MA120, 6M S&P500 대비 RS > 0)은 그대로 유지\n\n#   Top3 선정 순위만 \'6개월 일별 횡단면 Rank Momentum - 최근 1개월 제외\'로 변경\n\n#   투자비중(25/50%) 계산은 선택된 Top3의 기존 6M RS 평균을 그대로 사용\n\n#\n\n# - NASDAQ 독주 조건이더라도 Breadth < 30%이면\n\n#   NASDAQ 내부 Top1 또는 NASDAQ100 fallback 투자비중을 50%로 제한\n\n#\n\n# [핵심 구조]\n\n#\n\n# 1) NASDAQ 독주 강세\n\n#    - NASDAQ100 > 200일선\n\n#    - NASDAQ100 / S&P500 6개월 RS > 프로필별 기준 (기본 개선안 +3.5%)\n\n#    -> NASDAQ 내부 세부지수 중\n\n#       NASDAQ100 대비 6개월 RS Top1\n\n#    -> 단, Breadth < 30%이면 최대 50%\n\n#\n\n# 2) 초광범위 강세\n\n#    - NASDAQ 독주 조건은 아님\n\n#    - Breadth >= 프로필별 기준 (기본 개선안 70%)\n\n#    -> S&P500 vs NASDAQ100 중\n\n#       최근 1M/3M/6M 절대수익률 평균이 더 높은 지수 100%\n\n#\n\n# 3) 선택적 업종 강세\n\n#    - 60% <= Breadth < 80%\n\n#    -> 미국 업종 중 S&P500 대비 최근 3개월 RS Top2 균등\n\n#\n\n# 4) 비추세\n\n#    - 40% <= Breadth < 60%\n\n#    -> 6개월 일별 Rank Momentum(최근 1개월 제외) Top3\n\n#    -> 선택된 Top3의 기존 6M RS 평균 강도에 따라 25/50% 노출\n\n#    -> 최대 투자비중: 기본 개선안 25% (기존 SUPER70 50%)\n\n#    -> 기본 노출이 25%이고 금속이 강하면 금속 Top1 50% 추가\n\n#\n\n# 5) 회복구간\n\n#    - 30% <= Breadth < 40%\n\n#    -> 최근 6개월 Top3 과거 리더 중\n\n#       최근 20일 고점 대비 -15%~-5% 눌림 후보\n\n#    -> 있으면 50%\n\n#    -> 없으면 금속 Top1 50%\n\n#\n\n# 6) 깊은 약세\n\n#    - Breadth < 30%\n\n#    -> S&P500 252일 고점 대비 DD 기준 역추세\n\n#       -12% 이하 50%\n\n#       -18% 이하 75%\n\n#       -24% 이하 100%\n\n#    -> 아직 역추세 비중 0%이고 금속이 강하면 금속 Top1 50%\n\n#\n\n# [금속 Overlay]\n\n# - DJ US Ind Metals\n\n# - DJ US Aluminum Ind\n\n# - DJ US Mining Index\n\n#\n\n# [백테스트]\n\n# - 월말 종가로 신호 계산\n\n# - 월말 종가 신호 확인 후 다음 거래일 종가에 체결\n\n# - 새 포지션 수익률은 체결 다음 거래일부터 반영\n\n# - 편도 거래비용 0.10%\n\n# - S&P500 / NASDAQ100 비교\n\n# - 연도별 수익률\n\n# - 현재 신호\n\n# - 기존 결과 Colab 표시 + 상대강도 PDF 다운로드\n\n# ============================================================\n\n\n\nimport io\n\nimport numpy as np\n\nimport pandas as pd\n\nimport matplotlib.pyplot as plt\n\nfrom collections import deque\n\ntry:\n    from google.colab import files\nexcept ImportError:\n    files = globals().get("files", None)\n\ndisplay = globals().get("display", lambda *args, **kwargs: None)\n\n# ============================================================\n\n# 0. 설정\n\n# ============================================================\n\nSHEET_NAME = "종가"\n\nTRANSACTION_COST = 0.001\n\nMOMENTUM_1M = 21\n\nMOMENTUM_3M = 63\n\nMOMENTUM_6M = 126\n\nNON_TREND_RANK_LOOKBACK = MOMENTUM_6M - MOMENTUM_1M\n\nSECTOR_MA_DAYS = 120\n\nNASDAQ_MA_DAYS = 200\n\nNASDAQ_RS_THRESHOLD = 0.05\n\nBREADTH_SUPER_BULL = 0.80\n\nBREADTH_TREND = 0.60\n\nBREADTH_NON_TREND = 0.40\n\nBREADTH_RECOVERY = 0.30\n\nATTACK_TOP_N = 2\n\nNON_TREND_TOP_N = 3\n\nNON_TREND_MAX_EXPOSURE = 0.50\n\nRECOVERY_HISTORY_MONTHS = 6\n\nRECOVERY_EXPOSURE = 0.50\n\nRECOVERY_HIGH_DAYS = 20\n\nRECOVERY_DD_MIN = -0.15\n\nRECOVERY_DD_MAX = -0.05\n\nREAL_ASSET_EXPOSURE = 0.50\n\nREAL_ASSET_RS_THRESHOLD = 0.00\n\n# ---------------- 실험 설정 ----------------\nPARAM_SET = \'RESEARCH_TWO\'   # 새 개선안 기본값. 기존 V8.2 비교는 \'SUPER70\'\n# 추가 ETF가 존재하는 파일에서는 52개, False는 기존 36개로 검증\n# USE_EXTRA_16는 바로 아래 ETF 목록 설정에 있습니다.\n\nTUNING_PROFILES = {\n    \'ORIGINAL\':  {\'superbull\': .80, \'nasdaq_rs\': .05,  \'nontrend_max\': .50, \'metal\': .50},\n    \'SUPER70\':   {\'superbull\': .70, \'nasdaq_rs\': .05,  \'nontrend_max\': .50, \'metal\': .50},\n    \'BALANCED\':  {\'superbull\': .80, \'nasdaq_rs\': .035, \'nontrend_max\': .25, \'metal\': .75},\n    \'RESEARCH70\':{\'superbull\': .70, \'nasdaq_rs\': .035, \'nontrend_max\': .25, \'metal\': .75},\n    \'RESEARCH_TWO\':{\'superbull\': .70, \'nasdaq_rs\': .035, \'nontrend_max\': .25, \'metal\': .50},\n}\nif PARAM_SET not in TUNING_PROFILES:\n    raise ValueError(f\'PARAM_SET 오류: {PARAM_SET}. 선택 가능: {list(TUNING_PROFILES)}\')\n_tuned = TUNING_PROFILES[PARAM_SET]\nBREADTH_SUPER_BULL = _tuned[\'superbull\']\nNASDAQ_RS_THRESHOLD = _tuned[\'nasdaq_rs\']\nNON_TREND_MAX_EXPOSURE = _tuned[\'nontrend_max\']\nREAL_ASSET_EXPOSURE = _tuned[\'metal\']\nprint(f\'실험 설정: {PARAM_SET} / 슈퍼불={BREADTH_SUPER_BULL:.0%}, 나스닥RS={NASDAQ_RS_THRESHOLD:.1%}, 비추세최대={NON_TREND_MAX_EXPOSURE:.0%}, 금속={REAL_ASSET_EXPOSURE:.0%}\')\n# 비추세 기본비중이 25% 이하면 \'금속 보조\' 조건도 활성화됩니다.\n# 개선안에서는 금속 50% 추가 -> 비추세 최대 75% 투자 (금속 적격이 없으면 최대 25%).\n# 기존 RESEARCH70 프로필을 선택한 경우에는 금속 75%가 적용됩니다.\n\nSP500_DD_LEVELS = [\n\n    (-0.24, 1.00),\n\n    (-0.18, 0.75),\n\n    (-0.12, 0.50),\n\n]\n\nSP500_NAME = \'SPY\'\n\nNASDAQ100_NAME = \'QQQ\'\n\nNASDAQ_INTERNAL_NAMES = [\'KRE\', \'KBWB\', \'IYF\', \'IBB\', \'IYW\']\n\nREAL_ASSET_NAMES = [\'XME\', \'PICK\', \'SIL\']\n\nETF_NAMES = [(\'SPY\', \'SPY\'), (\'SOXX\', \'SOXX\'), (\'IGV\', \'IGV\'), (\'XME\', \'XME\'), (\'FDN\', \'FDN\'), (\'GDX\', \'GDX\'), (\'IYZ\', \'IYZ\'), (\'FINX\', \'FINX\'), (\'KCE\', \'KCE\'), (\'XLE\', \'XLE\'), (\'KIE\', \'KIE\'), (\'XLI\', \'XLI\'), (\'IHI\', \'IHI\'), (\'IHF\', \'IHF\'), (\'IYT\', \'IYT\'), (\'ITA\', \'ITA\'), (\'XLB\', \'XLB\'), (\'BOAT\', \'BOAT\'), (\'PICK\', \'PICK\'), (\'PPH\', \'PPH\'), (\'PPA\', \'PPA\'), (\'OIH\', \'OIH\'), (\'PEJ\', \'PEJ\'), (\'PHO\', \'PHO\'), (\'XHB\', \'XHB\'), (\'IYR\', \'IYR\'), (\'PBJ\', \'PBJ\'), (\'XLP\', \'XLP\'), (\'CARZ\', \'CARZ\'), (\'QQQ\', \'QQQ\'), (\'KRE\', \'KRE\'), (\'KBWB\', \'KBWB\'), (\'IYF\', \'IYF\'), (\'IBB\', \'IBB\'), (\'IYW\', \'IYW\'), (\'SIL\', \'SIL\')]\n# ============================================================\n# 투자 유니버스 설정: True=52개, False=기존 36개 비교\n# ============================================================\nUSE_EXTRA_16 = True\nBASE_ETF_NAMES = ETF_NAMES.copy()\nADDED_ETF_NAMES = [(\'FCG\', \'FCG\'), (\'XOP\', \'XOP\'), (\'MLPX\', \'MLPX\'), (\'XLU\', \'XLU\'), (\'URA\', \'URA\'), (\'GRID\', \'GRID\'), (\'TAN\', \'TAN\'), (\'COPX\', \'COPX\'), (\'SLX\', \'SLX\'), (\'REMX\', \'REMX\'), (\'MOO\', \'MOO\'), (\'WOOD\', \'WOOD\'), (\'AIRR\', \'AIRR\'), (\'XBI\', \'XBI\'), (\'SKYY\', \'SKYY\'), (\'LIT\', \'LIT\')]\nNEW_SECTOR_ETF_NAMES = [(\'XLV\', \'XLV\'), (\'XLY\', \'XLY\'), (\'XLC\', \'XLC\')]\nANALYSIS_ONLY_ETF_NAMES = [(\'IWM\', \'IWM\'), (\'RSP\', \'RSP\')]\n# ETF 가격은 57개 모두 읽되, 실제 매매는 기존 52개만 사용\nETF_NAMES = BASE_ETF_NAMES + (ADDED_ETF_NAMES if USE_EXTRA_16 else []) + NEW_SECTOR_ETF_NAMES + ANALYSIS_ONLY_ETF_NAMES\nSECTOR_ETF_NAMES = [\'SOXX\', \'IGV\', \'FDN\', \'GDX\', \'IYZ\', \'FINX\', \'KCE\', \'XLE\', \'KIE\', \'XLI\', \'IHI\', \'IHF\', \'IYT\', \'ITA\', \'XLB\', \'BOAT\', \'PPH\', \'PPA\', \'OIH\', \'PEJ\', \'PHO\', \'XHB\', \'IYR\', \'PBJ\', \'XLP\', \'CARZ\']\nif USE_EXTRA_16:\n    SECTOR_ETF_NAMES += [name for name, ticker in ADDED_ETF_NAMES]\n# 신규 5개 ETF는 상대강도 분석 전용: 기존 52개 매매/Breadth 구성 불변\n# HTS 엑셀의 티커 헤더를 그대로 사용합니다.\nif files is not None:\n    uploaded = files.upload()\n    excel_files = [x for x in uploaded if x.lower().endswith((\'.xlsx\',\'.xls\'))]\n    if not excel_files: raise ValueError(\'ETF 시세 엑셀을 업로드하세요.\')\n    raw = pd.read_excel(io.BytesIO(uploaded[excel_files[0]]), sheet_name=0)\nelse:\n    raw = pd.read_excel(\'/mnt/data/미국시장ETF데이터(HTS)(1).xlsx\', sheet_name=0)\n# 열 위치가 아니라 엑셀의 실제 이름으로 일치 여부를 확인\nraw.columns = [str(c).strip() if pd.notna(c) else \'Date\' for c in raw.columns]\nexpected_columns = [name for name, _ in ETF_NAMES]\nmissing_base = [name for name, _ in BASE_ETF_NAMES if name not in raw.columns]\nif missing_base:\n    raise ValueError(f\'필수 기존 ETF 열 없음: {missing_base}\')\nmissing_extra = [name for name, _ in ADDED_ETF_NAMES if USE_EXTRA_16 and name not in raw.columns]\nif missing_extra:\n    print(\'아직 없는 추가 ETF 열은 제외:\', missing_extra)\nETF_NAMES = [(name, ticker) for name, ticker in ETF_NAMES if name in raw.columns]\nexpected_columns = [name for name, _ in ETF_NAMES]\nraw = raw.iloc[:, [0] + [raw.columns.get_loc(c) for c in expected_columns]].copy()\nraw.columns = [\'Date\'] + expected_columns\nprint(\'입력 ETF:\', len(raw.columns)-1, \'개 (날짜는 아래에서 자동 변환)\')\n\nraw = raw.dropna(how="all").copy()\n\nif raw.shape[1] < 3:\n\n    raise ValueError("날짜 / S&P500 / 업종지수 구조가 필요합니다.")\n\n# ============================================================\n\n# 2. 날짜 / 중복열 정리\n\n# ============================================================\n\ndate_col = raw.columns[0]\n\n# 날짜형/문자형/Excel 일련번호/YYYYMMDD 정수 모두 처리합니다.\n_raw_dates = raw[date_col]\nif pd.api.types.is_numeric_dtype(_raw_dates):\n    _num_dates = pd.to_numeric(_raw_dates, errors="coerce")\n    if _num_dates.dropna().median() >= 10000000:\n        raw[date_col] = pd.to_datetime(_num_dates.astype(\'Int64\').astype(str), format=\'%Y%m%d\', errors=\'coerce\')\n    else:\n        raw[date_col] = pd.to_datetime(_num_dates, unit=\'D\', origin=\'1899-12-30\', errors=\'coerce\')\nelse:\n    raw[date_col] = pd.to_datetime(_raw_dates, errors=\'coerce\')\nprint(\'날짜 변환 확인:\', raw[date_col].min(), \'~\', raw[date_col].max())\nif raw[date_col].notna().sum() < 201:\n    raise ValueError(\'유효 거래일이 201개 미만입니다. 엑셀의 날짜 열을 확인하세요.\')\n\nraw = raw.dropna(\n\n    subset=[date_col]\n\n).copy()\n\nraw = raw.sort_values(\n\n    date_col\n\n)\n\nraw = raw.drop_duplicates(\n\n    subset=[date_col],\n\n    keep="last"\n\n)\n\nraw = raw.reset_index(\n\n    drop=True\n\n)\n\ndates_index = pd.DatetimeIndex(\n\n    raw[date_col]\n\n)\n\noriginal_columns = list(\n\n    raw.columns[1:]\n\n)\n\ncandidate_series = {}\n\nfor position, col in enumerate(\n\n    original_columns,\n\n    start=1\n\n):\n\n    name = str(col)\n\n    # pandas가 중복 열 이름에 .1 .2 등을 붙였으면 제거\n\n    if "." in name:\n\n        left, right = name.rsplit(".", 1)\n\n        if right.isdigit():\n\n            name = left\n\n    series = pd.to_numeric(\n\n        raw.iloc[:, position],\n\n        errors="coerce"\n\n    )\n\n    series.index = dates_index\n\n    valid_count = (\n\n        series.notna().sum()\n\n    )\n\n    last_valid = (\n\n        series.last_valid_index()\n\n    )\n\n    latest_filled = (\n\n        last_valid is not None\n\n        and last_valid\n\n        == dates_index.max()\n\n    )\n\n    score = (\n\n        valid_count,\n\n        int(latest_filled)\n\n    )\n\n    if (\n\n        name not in candidate_series\n\n        or score\n\n        > candidate_series[name]["score"]\n\n    ):\n\n        candidate_series[name] = {\n\n            "score": score,\n\n            "series": series,\n\n        }\n\ndata = pd.DataFrame({\n\n    name: info["series"]\n\n    for name, info\n\n    in candidate_series.items()\n\n})\n\ndata = data.sort_index()\n\n# 3거래일까지 짧은 공백 보정\n\ndata = data.ffill(\n\n    limit=3\n\n)\n\n# ETF별 최초 유효 시세부터 최소 127거래일 축적되면 자동 진입 가능.\n# 상장 이전 결측치는 채우지 않고, 120MA와 126일 RS가 준비되면\n# 월말 Breadth 분모 및 순위 후보에 자동 포함.\n\nMIN_HISTORY_ROWS = 127\n\ndata = data.loc[\n\n    :,\n\n    data.notna().sum()\n\n    >= MIN_HISTORY_ROWS\n\n]\n\nprint("\\n데이터 기간:",\n\n      data.index.min().date(),\n\n      "~",\n\n      data.index.max().date())\n\nprint("유효 지수 수:",\n\n      len(data.columns))\n\n# ============================================================\n\n# 3. 필수 지수 확인\n\n# ============================================================\n\nfor required in [\n\n    SP500_NAME,\n\n    NASDAQ100_NAME\n\n]:\n\n    if required not in data.columns:\n\n        raise ValueError(\n\n            f"필수 지수 없음: {required}"\n\n        )\n\navailable_nasdaq_internal = [\n\n    x for x in NASDAQ_INTERNAL_NAMES\n\n    if x in data.columns\n\n]\n\navailable_real_assets = [\n\n    x for x in REAL_ASSET_NAMES\n\n    if x in data.columns\n\n]\n\nif not available_nasdaq_internal:\n\n    raise ValueError(\n\n        "NASDAQ 내부지수가 없습니다."\n\n    )\n\nif not available_real_assets:\n\n    raise ValueError(\n\n        "금속 Overlay 지수가 없습니다."\n\n    )\n\nprint("\\nNASDAQ 내부 유니버스")\n\nfor x in available_nasdaq_internal:\n\n    print(" -", x)\n\nprint("\\n금속 유니버스")\n\nfor x in available_real_assets:\n\n    print(" -", x)\n\n# ============================================================\n\n# 4. 일반 업종 유니버스\n\n# ============================================================\n\nsector_cols = [\n\n    c for c in data.columns\n\n    if c in SECTOR_ETF_NAMES\n\n]\n\n# 비정상 가격 데이터 점검 (V8.1 수정)\n# 기존 코드는 전체 기간 중 단 하루의 큰 변동만으로 ETF를\n# 과거까지 통째로 제외하여 Breadth/순위/성과가 왜곡될 수 있었습니다.\n# 앞으로는 종목을 자동 제외하거나 수익률을 임의 보정하지 않고,\n# 해당 날짜/전일가격/당일가격/등락률을 출력하고 실행을 중지합니다.\n# 정상적인 분할/병합이라면 HTS 원천데이터를 수정주가로 정리한 뒤 재실행하세요.\n# 업종뿐 아니라 상대강도 PDF에 사용하는 모든 ETF를 동일 기준으로 검사합니다.\n# ============================================================\nMAX_DAILY_GAIN = 2.00     # +200% 초과 시 원본 검토\nMAX_DAILY_LOSS = -0.70    # -70% 미만 시 원본 검토\nbad_price_events = []\nfor ticker in data.columns:\n    s = data[ticker]\n    invalid = s.notna() & ((s <= 0) | (~np.isfinite(s)))\n    for d in s.index[invalid]:\n        bad_price_events.append((ticker, d, np.nan, s.loc[d], np.nan, \'가격 0/음수/무한대\'))\n    r = s.pct_change(fill_method=None)\n    flagged = r[(r > MAX_DAILY_GAIN) | (r < MAX_DAILY_LOSS)]\n    for d, change in flagged.items():\n        pos = s.index.get_loc(d)\n        previous = s.iloc[pos - 1] if pos > 0 else np.nan\n        bad_price_events.append((ticker, d, previous, s.loc[d], change, \'급격한 가격 변동\'))\n\nif \'SOXX\' in data.columns:\n    soxx_daily_return = data[\'SOXX\'].pct_change(fill_method=None)\n    print(\'\\nSOXX 데이터 검사: 최대 일간 상승률 \'\n          f\'{soxx_daily_return.max():+.2%}, 최대 일간 하락률 \'\n          f\'{soxx_daily_return.min():+.2%}\')\n\nif bad_price_events:\n    print(\'\\n[원천 가격 데이터 확인 필요] 종목을 임의 제외하지 않고 실행을 중단합니다.\')\n    for ticker, d, prev, curr, change, reason in bad_price_events[:30]:\n        change_str = f\'{change:+.2%}\' if pd.notna(change) else \'N/A\'\n        print(f\' - {ticker} / {d:%Y-%m-%d} / 전일={prev} / 당일={curr} / \'\n              f\'등락률={change_str} / {reason}\')\n    if len(bad_price_events) > 30:\n        print(f\' ... 그 외 {len(bad_price_events)-30}건\')\n    raise ValueError(\'ETF 원천 가격에 이상 가능성이 있습니다. 수정종가/분할 반영을 확인하고 재업로드하세요.\')\nelse:\n    print(\'가격 데이터 급변/비정상 검사 통과: ETF 자동 제외 없음\')\n\n# 금속은 별도 Overlay이므로 일반 공격 업종군에서 제외\n\nsector_cols = [\n\n    c for c in sector_cols\n\n    if c not in available_real_assets\n\n]\n\nif len(sector_cols) < ATTACK_TOP_N:\n\n    raise ValueError(\n\n        "일반 업종 수가 부족합니다."\n\n    )\n\nprint("\\n일반 업종 수:",\n\n      len(sector_cols))\n\n# ============================================================\n\n# 5. 기본 데이터\n\n# ============================================================\n\ndates = data.index\n\nsp500 = data[\n\n    SP500_NAME\n\n].copy()\n\nnasdaq100 = data[\n\n    NASDAQ100_NAME\n\n].copy()\n\nsector_prices = data[\n\n    sector_cols\n\n].copy()\n\nnasdaq_internal = data[\n\n    available_nasdaq_internal\n\n].copy()\n\nreal_assets = data[\n\n    available_real_assets\n\n].copy()\n\nsector_returns = (\n\n    sector_prices\n\n    .pct_change(\n\n        fill_method=None\n\n    )\n\n)\n\nnasdaq_internal_returns = (\n\n    nasdaq_internal\n\n    .pct_change(\n\n        fill_method=None\n\n    )\n\n)\n\nreal_asset_returns = (\n\n    real_assets\n\n    .pct_change(\n\n        fill_method=None\n\n    )\n\n)\n\nsp500_returns = (\n\n    sp500.pct_change(\n\n        fill_method=None\n\n    )\n\n)\n\nnasdaq100_returns = (\n\n    nasdaq100.pct_change(\n\n        fill_method=None\n\n    )\n\n)\n\n# ============================================================\n\n# 6. 지표\n\n# ============================================================\n\nsector_ma120 = (\n\n    sector_prices\n\n    .rolling(\n\n        SECTOR_MA_DAYS,\n\n        min_periods=SECTOR_MA_DAYS\n\n    )\n\n    .mean()\n\n)\n\n# S&P500 대비 6M RS\n\nsector_relative = (\n\n    sector_prices\n\n    .div(\n\n        sp500,\n\n        axis=0\n\n    )\n\n)\n\nsector_rs_6m = (\n\n    sector_relative\n\n    / sector_relative.shift(\n\n        MOMENTUM_6M\n\n    )\n\n    - 1\n\n)\n\n# S&P500 대비 3M RS\n\nsector_rs_3m = (\n\n    sector_relative\n\n    / sector_relative.shift(\n\n        MOMENTUM_3M\n\n    )\n\n    - 1\n\n)\n\n# V8.1 비추세 순위용:\n\n# 각 거래일의 업종 수익률을 횡단면 백분위 순위로 바꾼 뒤,\n\n# 최근 1개월을 제외한 직전 6개월 구간의 평균 순위를 사용한다.\n\nsector_daily_rank = sector_returns.rank(\n\n    axis=1,\n\n    pct=True,\n\n    method="average"\n\n)\n\nsector_rank_momentum_6m_skip1m = (\n\n    sector_daily_rank\n\n    .shift(MOMENTUM_1M)\n\n    .rolling(\n\n        NON_TREND_RANK_LOOKBACK,\n\n        min_periods=NON_TREND_RANK_LOOKBACK\n\n    )\n\n    .mean()\n\n)\n\nsector_high20 = (\n\n    sector_prices\n\n    .rolling(\n\n        RECOVERY_HIGH_DAYS,\n\n        min_periods=RECOVERY_HIGH_DAYS\n\n    )\n\n    .max()\n\n)\n\nsector_dd20 = (\n\n    sector_prices\n\n    / sector_high20\n\n    - 1\n\n)\n\n# NASDAQ 200MA\n\nnasdaq_ma200 = (\n\n    nasdaq100\n\n    .rolling(\n\n        NASDAQ_MA_DAYS,\n\n        min_periods=NASDAQ_MA_DAYS\n\n    )\n\n    .mean()\n\n)\n\n# NASDAQ / S&P500 6M RS\n\nnasdaq_vs_sp = (\n\n    nasdaq100\n\n    / sp500\n\n)\n\nnasdaq_vs_sp_rs_6m = (\n\n    nasdaq_vs_sp\n\n    / nasdaq_vs_sp.shift(\n\n        MOMENTUM_6M\n\n    )\n\n    - 1\n\n)\n\n# NASDAQ 내부 / NASDAQ100 6M RS\n\nnasdaq_internal_relative = (\n\n    nasdaq_internal\n\n    .div(\n\n        nasdaq100,\n\n        axis=0\n\n    )\n\n)\n\nnasdaq_internal_rs_6m = (\n\n    nasdaq_internal_relative\n\n    / nasdaq_internal_relative.shift(\n\n        MOMENTUM_6M\n\n    )\n\n    - 1\n\n)\n\n# S&P500 / NASDAQ100 최근 1개월·3개월·6개월 절대수익\n\nsp500_mom_1m = (\n\n    sp500\n\n    / sp500.shift(\n\n        MOMENTUM_1M\n\n    )\n\n    - 1\n\n)\n\nsp500_mom_3m = (\n\n    sp500\n\n    / sp500.shift(\n\n        MOMENTUM_3M\n\n    )\n\n    - 1\n\n)\n\nsp500_mom_6m = (\n\n    sp500\n\n    / sp500.shift(\n\n        MOMENTUM_6M\n\n    )\n\n    - 1\n\n)\n\nnasdaq100_mom_1m = (\n\n    nasdaq100\n\n    / nasdaq100.shift(\n\n        MOMENTUM_1M\n\n    )\n\n    - 1\n\n)\n\nnasdaq100_mom_3m = (\n\n    nasdaq100\n\n    / nasdaq100.shift(\n\n        MOMENTUM_3M\n\n    )\n\n    - 1\n\n)\n\nnasdaq100_mom_6m = (\n\n    nasdaq100\n\n    / nasdaq100.shift(\n\n        MOMENTUM_6M\n\n    )\n\n    - 1\n\n)\n\n# Breadth >= 80%에서 사용할 1M·3M·6M 복합 절대모멘텀\n\nsp500_mom_1_3_6 = (\n\n    sp500_mom_1m\n\n    + sp500_mom_3m\n\n    + sp500_mom_6m\n\n) / 3.0\n\nnasdaq100_mom_1_3_6 = (\n\n    nasdaq100_mom_1m\n\n    + nasdaq100_mom_3m\n\n    + nasdaq100_mom_6m\n\n) / 3.0\n\n# 금속 / S&P500 6M RS\n\nreal_asset_relative = (\n\n    real_assets\n\n    .div(\n\n        sp500,\n\n        axis=0\n\n    )\n\n)\n\nreal_asset_rs_6m = (\n\n    real_asset_relative\n\n    / real_asset_relative.shift(\n\n        MOMENTUM_6M\n\n    )\n\n    - 1\n\n)\n\nreal_asset_ma120 = (\n\n    real_assets\n\n    .rolling(\n\n        SECTOR_MA_DAYS,\n\n        min_periods=SECTOR_MA_DAYS\n\n    )\n\n    .mean()\n\n)\n\n# S&P500 252일 DD\n\nsp500_high252 = (\n\n    sp500\n\n    .rolling(\n\n        252,\n\n        min_periods=120\n\n    )\n\n    .max()\n\n)\n\nsp500_dd252 = (\n\n    sp500\n\n    / sp500_high252\n\n    - 1\n\n)\n\n# ============================================================\n\n# 7. 월말\n\n# ============================================================\n\nmonth_period = pd.Series(\n\n    dates.to_period("M"),\n\n    index=dates\n\n)\n\nmonth_end_mask = (\n\n    month_period\n\n    != month_period.shift(-1)\n\n)\n\nmonth_end_dates = dates[\n\n    month_end_mask.fillna(\n\n        True\n\n    ).values\n\n]\n\n# ============================================================\n\n# 8. 보조 함수\n\n# ============================================================\n\ndef get_sp500_contrarian_exposure(\n\n    drawdown\n\n):\n\n    if pd.isna(drawdown):\n\n        return 0.0\n\n    for threshold, exposure in SP500_DD_LEVELS:\n\n        if drawdown <= threshold:\n\n            return exposure\n\n    return 0.0\n\ndef rank_sector_6m(\n\n    signal_date\n\n):\n\n    price = sector_prices.loc[\n\n        signal_date\n\n    ]\n\n    ma = sector_ma120.loc[\n\n        signal_date\n\n    ]\n\n    rs = sector_rs_6m.loc[\n\n        signal_date\n\n    ]\n\n    eligible = (\n\n        price.notna()\n\n        & ma.notna()\n\n        & rs.notna()\n\n        & (price > ma)\n\n        & (rs > 0)\n\n    )\n\n    return rs[\n\n        eligible\n\n    ].sort_values(\n\n        ascending=False\n\n    )\n\ndef rank_sector_3m(\n\n    signal_date\n\n):\n\n    """\n\n    공통 eligibility:\n\n    현재가 > 120MA\n\n    6M S&P 대비 RS > 0\n\n    그 안에서 3M S&P 대비 RS 순위\n\n    """\n\n    price = sector_prices.loc[\n\n        signal_date\n\n    ]\n\n    ma = sector_ma120.loc[\n\n        signal_date\n\n    ]\n\n    rs6 = sector_rs_6m.loc[\n\n        signal_date\n\n    ]\n\n    rs3 = sector_rs_3m.loc[\n\n        signal_date\n\n    ]\n\n    eligible = (\n\n        price.notna()\n\n        & ma.notna()\n\n        & rs6.notna()\n\n        & rs3.notna()\n\n        & (price > ma)\n\n        & (rs6 > 0)\n\n    )\n\n    return rs3[\n\n        eligible\n\n    ].sort_values(\n\n        ascending=False\n\n    )\n\ndef rank_sector_nontrend(\n\n    signal_date\n\n):\n\n    """\n\n    V8.1 비추세(40% <= Breadth < 60%) 전용 순위.\n\n    적격조건은 기존 그대로:\n\n    - 현재가 > 120MA\n\n    - 6M S&P500 대비 RS > 0\n\n    순위만 변경:\n\n    - 최근 1개월을 제외한 6개월 일별 횡단면 Rank Momentum\n\n    """\n\n    price = sector_prices.loc[\n\n        signal_date\n\n    ]\n\n    ma = sector_ma120.loc[\n\n        signal_date\n\n    ]\n\n    rs6 = sector_rs_6m.loc[\n\n        signal_date\n\n    ]\n\n    rank_mom = (\n\n        sector_rank_momentum_6m_skip1m\n\n        .loc[\n\n            signal_date\n\n        ]\n\n    )\n\n    eligible = (\n\n        price.notna()\n\n        & ma.notna()\n\n        & rs6.notna()\n\n        & rank_mom.notna()\n\n        & (price > ma)\n\n        & (rs6 > 0)\n\n    )\n\n    return rank_mom[\n\n        eligible\n\n    ].sort_values(\n\n        ascending=False\n\n    )\n\ndef get_nontrend_exposure(\n\n    top3_average_rs\n\n):\n\n    if pd.isna(\n\n        top3_average_rs\n\n    ):\n\n        return 0.0\n\n    if top3_average_rs >= 0.22:\n\n        exposure = 1.00\n\n    elif top3_average_rs >= 0.12:\n\n        exposure = 0.75\n\n    elif top3_average_rs >= 0.05:\n\n        exposure = 0.50\n\n    else:\n\n        exposure = 0.25\n\n    return min(\n\n        exposure,\n\n        NON_TREND_MAX_EXPOSURE\n\n    )\n\ndef get_best_real_asset(\n\n    signal_date\n\n):\n\n    price = real_assets.loc[\n\n        signal_date\n\n    ]\n\n    ma = real_asset_ma120.loc[\n\n        signal_date\n\n    ]\n\n    rs = real_asset_rs_6m.loc[\n\n        signal_date\n\n    ]\n\n    eligible = (\n\n        price.notna()\n\n        & ma.notna()\n\n        & rs.notna()\n\n        & (price > ma)\n\n        & (\n\n            rs\n\n            > REAL_ASSET_RS_THRESHOLD\n\n        )\n\n    )\n\n    ranked = rs[\n\n        eligible\n\n    ].sort_values(\n\n        ascending=False\n\n    )\n\n    if len(ranked) == 0:\n\n        return None\n\n    return ranked.index[0]\n\n# ============================================================\n\n# 9. 목표 포트폴리오 생성\n\n# ============================================================\n\ndef build_targets():\n    top3_history = deque(\n        maxlen=RECOVERY_HISTORY_MONTHS\n    )\n    targets = []\n    signal_rows = []\n    warmup = 200  # MA200 및 RS126을 준비할 최소 워밍업. 기존 504일 고정 제외 폐지\n    for signal_date in month_end_dates:\n        i = dates.get_loc(\n            signal_date\n        )\n        if i < warmup:\n            continue\n        price_now = sector_prices.loc[\n            signal_date\n        ]\n        ma_now = sector_ma120.loc[\n            signal_date\n        ]\n        valid = (\n            price_now.notna()\n            & ma_now.notna()\n        )\n        if valid.sum() == 0:\n            continue\n        breadth = (\n            price_now[valid]\n            > ma_now[valid]\n        ).mean()\n        ranked_6m = rank_sector_6m(\n            signal_date\n        )\n        ranked_3m = rank_sector_3m(\n            signal_date\n        )\n        ranked_nontrend = rank_sector_nontrend(\n            signal_date\n        )\n        current_top3_6m = set(\n            ranked_6m.head(3).index\n        )\n        recent_leader_pool = set()\n        for history_set in top3_history:\n            recent_leader_pool.update(\n                history_set\n            )\n        ndx_price = nasdaq100.loc[\n            signal_date\n        ]\n        ndx_ma = nasdaq_ma200.loc[\n            signal_date\n        ]\n        ndx_rs = nasdaq_vs_sp_rs_6m.loc[\n            signal_date\n        ]\n        nasdaq_strong = (\n            pd.notna(ndx_price)\n            and pd.notna(ndx_ma)\n            and pd.notna(ndx_rs)\n            and ndx_price > ndx_ma\n            and ndx_rs\n            > NASDAQ_RS_THRESHOLD\n        )\n        # 목표 비중\n        sector_target = pd.Series(\n            0.0,\n            index=sector_cols\n        )\n        nasdaq_internal_target = pd.Series(\n            0.0,\n            index=available_nasdaq_internal\n        )\n        real_asset_target = pd.Series(\n            0.0,\n            index=available_real_assets\n        )\n        sp500_target = 0.0\n        nasdaq100_target = 0.0\n        final_exposure = 0.0\n        mode = "CASH"\n        selected = []\n        # ====================================================\n        # A. NASDAQ 독주\n        # ====================================================\n        if nasdaq_strong:\n            # V8.1:\n            # NASDAQ 독주 신호가 살아 있어도\n            # 시장 Breadth가 30% 미만이면 최대 50%만 투자한다.\n            nasdaq_strong_exposure = (\n                0.50\n                if breadth < BREADTH_RECOVERY\n                else 1.00\n            )\n            internal_rank = (\n                nasdaq_internal_rs_6m\n                .loc[\n                    signal_date\n                ]\n                .dropna()\n                .sort_values(\n                    ascending=False\n                )\n            )\n            if len(\n                internal_rank\n            ) > 0:\n                winner = (\n                    internal_rank.index[0]\n                )\n                nasdaq_internal_target.loc[\n                    winner\n                ] = nasdaq_strong_exposure\n                selected = [\n                    winner\n                ]\n                final_exposure = (\n                    nasdaq_strong_exposure\n                )\n                mode = (\n                    "NASDAQ_INTERNAL_TOP1_CAP50"\n                    if breadth < BREADTH_RECOVERY\n                    else "NASDAQ_INTERNAL_TOP1"\n                )\n            else:\n                nasdaq100_target = (\n                    nasdaq_strong_exposure\n                )\n                final_exposure = (\n                    nasdaq_strong_exposure\n                )\n                mode = (\n                    "NASDAQ100_FALLBACK_CAP50"\n                    if breadth < BREADTH_RECOVERY\n                    else "NASDAQ100_FALLBACK"\n                )\n        # ====================================================\n        # B. Breadth >= 80%\n        # 초광범위 강세\n        # ====================================================\n        elif breadth >= BREADTH_SUPER_BULL:\n            # V8.1:\n            # 초광범위 강세에서는 3M 단독이 아니라\n            # 1M + 3M + 6M 절대모멘텀 평균으로 지수를 비교한다.\n            sp_mom = (\n                sp500_mom_1_3_6.loc[\n                    signal_date\n                ]\n            )\n            ndx_mom = (\n                nasdaq100_mom_1_3_6.loc[\n                    signal_date\n                ]\n            )\n            if (\n                pd.notna(ndx_mom)\n                and pd.notna(sp_mom)\n                and ndx_mom > sp_mom\n            ):\n                nasdaq100_target = 1.0\n                selected = [\n                    NASDAQ100_NAME\n                ]\n                mode = (\n                    "SUPER_BULL_NASDAQ100"\n                )\n            else:\n                sp500_target = 1.0\n                selected = [\n                    SP500_NAME\n                ]\n                mode = (\n                    "SUPER_BULL_SP500"\n                )\n            final_exposure = 1.0\n        # ====================================================\n        # C. 60% <= Breadth < 80%\n        # 3M RS Top2\n        # ====================================================\n        elif breadth >= BREADTH_TREND:\n            selected = list(\n                ranked_3m\n                .head(\n                    ATTACK_TOP_N\n                )\n                .index\n            )\n            if selected:\n                sector_target.loc[\n                    selected\n                ] = (\n                    1.0\n                    / len(\n                        selected\n                    )\n                )\n                final_exposure = 1.0\n            mode = "RS3M_TOP2"\n        # ====================================================\n        # D. 40% <= Breadth < 60%\n        # ====================================================\n        elif breadth >= BREADTH_NON_TREND:\n            # V8.1:\n            # Top3 선정은 Rank Momentum(최근 1M 제외)으로 한다.\n            # 단, 기존 25/50% 노출 판단 기준은\n            # 선택된 Top3의 \'기존 6M S&P500 대비 RS 평균\'을 그대로 쓴다.\n            top3_ranked = (\n                ranked_nontrend\n                .head(\n                    NON_TREND_TOP_N\n                )\n            )\n            selected = list(\n                top3_ranked.index\n            )\n            if selected:\n                selected_rs6 = (\n                    sector_rs_6m\n                    .loc[\n                        signal_date,\n                        selected\n                    ]\n                    .dropna()\n                )\n                average_rs = (\n                    selected_rs6.mean()\n                    if len(selected_rs6) > 0\n                    else np.nan\n                )\n            else:\n                average_rs = np.nan\n            base_exposure = (\n                get_nontrend_exposure(\n                    average_rs\n                )\n            )\n            if selected:\n                sector_target.loc[\n                    selected\n                ] = (\n                    base_exposure\n                    / len(\n                        selected\n                    )\n                )\n                final_exposure = (\n                    base_exposure\n                )\n            mode = "NON_TREND_RANK6M_SKIP1M"\n            # 약한 비추세면 금속 50%\n            if base_exposure <= 0.25:\n                real_asset_name = (\n                    get_best_real_asset(\n                        signal_date\n                    )\n                )\n                if (\n                    real_asset_name\n                    is not None\n                ):\n                    real_asset_target.loc[\n                        real_asset_name\n                    ] = (\n                        REAL_ASSET_EXPOSURE\n                    )\n                    selected.append(\n                        real_asset_name\n                    )\n                    final_exposure = min(\n                        1.0,\n                        base_exposure\n                        + REAL_ASSET_EXPOSURE\n                    )\n                    mode = (\n                        "NON_TREND_RANK6M_SKIP1M_METAL"\n                    )\n        # ====================================================\n        # E. 30% <= Breadth < 40%\n        # ====================================================\n        elif breadth >= BREADTH_RECOVERY:\n            dd_now = sector_dd20.loc[\n                signal_date\n            ]\n            recovery = [\n                name\n                for name\n                in ranked_6m.index\n                if (\n                    name\n                    in recent_leader_pool\n                    and pd.notna(\n                        dd_now.get(\n                            name,\n                            np.nan\n                        )\n                    )\n                    and RECOVERY_DD_MIN\n                    <= dd_now[name]\n                    <= RECOVERY_DD_MAX\n                )\n            ][:3]\n            if recovery:\n                sector_target.loc[\n                    recovery\n                ] = (\n                    RECOVERY_EXPOSURE\n                    / len(\n                        recovery\n                    )\n                )\n                selected = recovery\n                final_exposure = (\n                    RECOVERY_EXPOSURE\n                )\n                mode = "RECOVERY"\n            else:\n                real_asset_name = (\n                    get_best_real_asset(\n                        signal_date\n                    )\n                )\n                if (\n                    real_asset_name\n                    is not None\n                ):\n                    real_asset_target.loc[\n                        real_asset_name\n                    ] = (\n                        REAL_ASSET_EXPOSURE\n                    )\n                    selected = [\n                        real_asset_name\n                    ]\n                    final_exposure = (\n                        REAL_ASSET_EXPOSURE\n                    )\n                    mode = (\n                        "RECOVERY_METAL"\n                    )\n                else:\n                    mode = "RECOVERY_CASH"\n        # ====================================================\n        # F. Breadth < 30%\n        # ====================================================\n        else:\n            sp_dd = sp500_dd252.loc[\n                signal_date\n            ]\n            sp500_target = (\n                get_sp500_contrarian_exposure(\n                    sp_dd\n                )\n            )\n            final_exposure = (\n                sp500_target\n            )\n            if sp500_target > 0:\n                selected = [\n                    SP500_NAME\n                ]\n                mode = (\n                    "DEEP_WEAKNESS_SP500"\n                )\n            else:\n                real_asset_name = (\n                    get_best_real_asset(\n                        signal_date\n                    )\n                )\n                if (\n                    real_asset_name\n                    is not None\n                ):\n                    real_asset_target.loc[\n                        real_asset_name\n                    ] = (\n                        REAL_ASSET_EXPOSURE\n                    )\n                    selected = [\n                        real_asset_name\n                    ]\n                    final_exposure = (\n                        REAL_ASSET_EXPOSURE\n                    )\n                    mode = (\n                        "DEEP_METAL"\n                    )\n                else:\n                    mode = "DEEP_CASH"\n        # 월말 신호 다음 거래일 종가에 체결\n        if i + 1 < len(dates):\n            effective_date = dates[\n                i + 1\n            ]\n            targets.append({\n                "Effective_Date": effective_date,\n                "Sector": sector_target.copy(),\n                "NASDAQ_Internal": (\n                    nasdaq_internal_target.copy()\n                ),\n                "Real_Asset": (\n                    real_asset_target.copy()\n                ),\n                "SP500": float(\n                    sp500_target\n                ),\n                "NASDAQ100": float(\n                    nasdaq100_target\n                ),\n            })\n        else:\n            effective_date = pd.NaT\n        signal_rows.append({\n            "Signal_Date": signal_date,\n            "Effective_Date": effective_date,\n            "Mode": mode,\n            "Breadth": breadth,\n            "NASDAQ_SP500_RS6M": ndx_rs,\n            "NASDAQ_Strong": nasdaq_strong,\n            "SP500_DD252": (\n                sp500_dd252.loc[\n                    signal_date\n                ]\n            ),\n            "Final_Exposure": final_exposure,\n            "Cash_Exposure": max(\n                0.0,\n                1.0\n                - final_exposure\n            ),\n            "Selected": (\n                ", ".join(\n                    selected\n                )\n            ),\n            "RS3M_Top2": (\n                ", ".join(\n                    ranked_3m\n                    .head(ATTACK_TOP_N)\n                    .index\n                )\n            ),\n            "RS6M_Top3": (\n                ", ".join(\n                    ranked_6m\n                    .head(3)\n                    .index\n                )\n            ),\n            "NonTrend_Rank6M_Skip1M_Top3": (\n                ", ".join(\n                    ranked_nontrend\n                    .head(3)\n                    .index\n                )\n            ),\n        })\n        top3_history.append(\n            current_top3_6m\n        )\n    return (\n        pd.DataFrame(\n            signal_rows\n        ),\n        targets\n    )\n# ============================================================\n# 10. 백테스트\n\n# ============================================================\n\n#\n\n# 체결 규칙\n\n# ------------------------------------------------------------\n\n# 월말 t 종가로 신호 계산\n\n# -> 다음 거래일 t+1의 장중 움직임은 기존 포지션/현금이 보유\n\n# -> t+1 종가에서 목표 포트폴리오로 리밸런싱\n\n# -> 새 포지션 수익률은 t+2부터 반영\n\n#\n\n# 따라서 "월말 종가를 보고 같은 가격에 미리 매수"하는\n\n# Look-ahead / 체결 선반영을 방지한다.\n\n# ============================================================\n\nsignals, targets_list = (\n\n    build_targets()\n\n)\n\n# 실거래용 방어장치: 원래 코드의 비중 상한 표기와 실제 비중 합계가 달라지는 경우 차단\nfor _target in targets_list:\n    _gross = (\n        float(_target[\'Sector\'].sum()) +\n        float(_target[\'NASDAQ_Internal\'].sum()) +\n        float(_target[\'Real_Asset\'].sum()) +\n        float(_target[\'SP500\']) + float(_target[\'NASDAQ100\'])\n    )\n    if _gross > 1.00000001 or _gross < -1e-12:\n        raise ValueError(f"포트폴리오 비중 합 오류: {_target[\'Effective_Date\']} / {_gross:.2%}")\n\ntargets = {\n\n    x["Effective_Date"]: x\n\n    for x in targets_list\n\n}\n\nequity = pd.Series(\n\n    1.0,\n\n    index=dates\n\n)\n\nturnover = pd.Series(\n\n    0.0,\n\n    index=dates\n\n)\n\nsector_weights = pd.Series(\n\n    0.0,\n\n    index=sector_cols\n\n)\n\nnasdaq_internal_weights = pd.Series(\n\n    0.0,\n\n    index=available_nasdaq_internal\n\n)\n\nreal_asset_weights = pd.Series(\n\n    0.0,\n\n    index=available_real_assets\n\n)\n\nsp500_weight = 0.0\n\nnasdaq100_weight = 0.0\n\ndaily_rows = []\n\nfor i in range(\n\n    1,\n\n    len(dates)\n\n):\n\n    date = dates[i]\n\n    previous_equity = (\n\n        equity.iloc[\n\n            i - 1\n\n        ]\n\n    )\n\n    # --------------------------------------------------------\n\n    # 1. 오늘의 종가 수익률\n\n    #    아직 리밸런싱 전이므로 "기존 포지션"으로 먹는다.\n\n    # --------------------------------------------------------\n\n    sector_day = (\n\n        sector_returns.loc[\n\n            date\n\n        ]\n\n        .reindex(\n\n            sector_cols\n\n        )\n\n        .fillna(0.0)\n\n    )\n\n    nasdaq_internal_day = (\n\n        nasdaq_internal_returns.loc[\n\n            date\n\n        ]\n\n        .reindex(\n\n            available_nasdaq_internal\n\n        )\n\n        .fillna(0.0)\n\n    )\n\n    real_day = (\n\n        real_asset_returns.loc[\n\n            date\n\n        ]\n\n        .reindex(\n\n            available_real_assets\n\n        )\n\n        .fillna(0.0)\n\n    )\n\n    sp_day = (\n\n        sp500_returns.loc[\n\n            date\n\n        ]\n\n    )\n\n    ndx_day = (\n\n        nasdaq100_returns.loc[\n\n            date\n\n        ]\n\n    )\n\n    if pd.isna(sp_day):\n\n        sp_day = 0.0\n\n    if pd.isna(ndx_day):\n\n        ndx_day = 0.0\n\n    cash_weight = max(\n\n        0.0,\n\n        1.0\n\n        - sector_weights.sum()\n\n        - nasdaq_internal_weights.sum()\n\n        - real_asset_weights.sum()\n\n        - sp500_weight\n\n        - nasdaq100_weight\n\n    )\n\n    portfolio_multiple = (\n\n        cash_weight\n\n        + (\n\n            sector_weights\n\n            * (1 + sector_day)\n\n        ).sum()\n\n        + (\n\n            nasdaq_internal_weights\n\n            * (1 + nasdaq_internal_day)\n\n        ).sum()\n\n        + (\n\n            real_asset_weights\n\n            * (1 + real_day)\n\n        ).sum()\n\n        + sp500_weight\n\n        * (1 + sp_day)\n\n        + nasdaq100_weight\n\n        * (1 + ndx_day)\n\n    )\n\n    current_equity = (\n\n        previous_equity\n\n        * portfolio_multiple\n\n    )\n\n    # --------------------------------------------------------\n\n    # 2. 장 마감 직전까지 보유비중의 가격변동 반영\n\n    # --------------------------------------------------------\n\n    if portfolio_multiple > 0:\n\n        sector_weights = (\n\n            sector_weights\n\n            * (1 + sector_day)\n\n            / portfolio_multiple\n\n        )\n\n        nasdaq_internal_weights = (\n\n            nasdaq_internal_weights\n\n            * (\n\n                1\n\n                + nasdaq_internal_day\n\n            )\n\n            / portfolio_multiple\n\n        )\n\n        real_asset_weights = (\n\n            real_asset_weights\n\n            * (1 + real_day)\n\n            / portfolio_multiple\n\n        )\n\n        sp500_weight = (\n\n            sp500_weight\n\n            * (1 + sp_day)\n\n            / portfolio_multiple\n\n        )\n\n        nasdaq100_weight = (\n\n            nasdaq100_weight\n\n            * (1 + ndx_day)\n\n            / portfolio_multiple\n\n        )\n\n    # --------------------------------------------------------\n\n    # 3. 오늘이 리밸런싱 체결일이면 "오늘 종가"에 교체\n\n    #    거래비용도 종가 체결 시점에 반영한다.\n\n    # --------------------------------------------------------\n\n    rebalanced_today = False\n\n    if date in targets:\n\n        target = targets[\n\n            date\n\n        ]\n\n        target_sector = (\n\n            target["Sector"]\n\n            .reindex(\n\n                sector_cols\n\n            )\n\n            .fillna(0.0)\n\n        )\n\n        target_nasdaq_internal = (\n\n            target[\n\n                "NASDAQ_Internal"\n\n            ]\n\n            .reindex(\n\n                available_nasdaq_internal\n\n            )\n\n            .fillna(0.0)\n\n        )\n\n        target_real_asset = (\n\n            target[\n\n                "Real_Asset"\n\n            ]\n\n            .reindex(\n\n                available_real_assets\n\n            )\n\n            .fillna(0.0)\n\n        )\n\n        target_sp500 = float(\n\n            target["SP500"]\n\n        )\n\n        target_nasdaq100 = float(\n\n            target["NASDAQ100"]\n\n        )\n\n        trade_turnover = (\n\n            (\n\n                target_sector\n\n                - sector_weights\n\n            ).abs().sum()\n\n            + (\n\n                target_nasdaq_internal\n\n                - nasdaq_internal_weights\n\n            ).abs().sum()\n\n            + (\n\n                target_real_asset\n\n                - real_asset_weights\n\n            ).abs().sum()\n\n            + abs(\n\n                target_sp500\n\n                - sp500_weight\n\n            )\n\n            + abs(\n\n                target_nasdaq100\n\n                - nasdaq100_weight\n\n            )\n\n        )\n\n        turnover.loc[\n\n            date\n\n        ] = trade_turnover\n\n        current_equity *= max(\n\n            0.0,\n\n            1.0\n\n            - TRANSACTION_COST\n\n            * trade_turnover\n\n        )\n\n        sector_weights = (\n\n            target_sector.copy()\n\n        )\n\n        nasdaq_internal_weights = (\n\n            target_nasdaq_internal.copy()\n\n        )\n\n        real_asset_weights = (\n\n            target_real_asset.copy()\n\n        )\n\n        sp500_weight = (\n\n            target_sp500\n\n        )\n\n        nasdaq100_weight = (\n\n            target_nasdaq100\n\n        )\n\n        rebalanced_today = True\n\n    equity.loc[\n\n        date\n\n    ] = current_equity\n\n    # 일별보유 = 해당 거래일 종가 기준, 리밸런싱 이후 최종비중\n\n    daily_rows.append({\n\n        "Date": date,\n\n        "Rebalanced_At_Close": (\n\n            rebalanced_today\n\n        ),\n\n        "Sector_Exposure": (\n\n            sector_weights.sum()\n\n        ),\n\n        "NASDAQ_Internal_Exposure": (\n\n            nasdaq_internal_weights.sum()\n\n        ),\n\n        "Real_Asset_Exposure": (\n\n            real_asset_weights.sum()\n\n        ),\n\n        "SP500_Exposure": (\n\n            sp500_weight\n\n        ),\n\n        "NASDAQ100_Exposure": (\n\n            nasdaq100_weight\n\n        ),\n\n        "Cash_Exposure": max(\n\n            0.0,\n\n            1.0\n\n            - sector_weights.sum()\n\n            - nasdaq_internal_weights.sum()\n\n            - real_asset_weights.sum()\n\n            - sp500_weight\n\n            - nasdaq100_weight\n\n        ),\n\n    })\n\ndaily_holdings = (\n\n    pd.DataFrame(\n\n        daily_rows\n\n    )\n\n    .set_index("Date")\n\n)\n\n# ============================================================\n\n# 11. 실전 시작일\n\n# ============================================================\n\n#\n\n# 첫 실제 체결일의 "전 거래일 종가"를 공통 시작점으로 둔다.\n\n# 전략은 첫 체결일까지 현금이므로 그날 시장수익을 먹지 않고,\n\n# 벤치마크는 같은 기간 Buy & Hold 수익을 그대로 반영한다.\n\n# ============================================================\n\nactive = signals[\n\n    signals[\n\n        "Final_Exposure"\n\n    ] > 0\n\n][\n\n    "Effective_Date"\n\n].dropna()\n\nif len(active) == 0:\n\n    raise ValueError(\n\n        "투자 신호 없음"\n\n    )\n\nfirst_effective_date = pd.Timestamp(\n\n    active.min()\n\n)\n\nfirst_effective_loc = (\n\n    equity.index\n\n    .get_loc(\n\n        first_effective_date\n\n    )\n\n)\n\n# 준비기간 200거래일 이후 첫 실매수 신호 이전 종가부터 전체 데이터로 평가합니다.\n# 최근 2년 제한을 폐지하고 전략/벤치마크의 공통 시작점을 사용합니다.\nif first_effective_loc < 1:\n    raise ValueError(\'첫 투자 체결일 이전의 공통 기준일이 없습니다.\')\nlive_start = equity.index[first_effective_loc - 1]\n\nstrategy_live = (\n\n    equity.loc[\n\n        live_start:\n\n    ]\n\n    / equity.loc[\n\n        live_start\n\n    ]\n\n)\n\n# ============================================================\n\n# 12. 벤치마크\n\n# ============================================================\n\ndef make_buyhold(\n\n    price,\n\n    start_date\n\n):\n\n    base = (\n\n        price.loc[\n\n            start_date\n\n        ]\n\n    )\n\n    return (\n\n        price.loc[\n\n            start_date:\n\n        ]\n\n        / base\n\n    )\n\nsp500_live = make_buyhold(\n\n    sp500,\n\n    live_start\n\n)\n\nnasdaq100_live = make_buyhold(\n\n    nasdaq100,\n\n    live_start\n\n)\n\n# ============================================================\n\n# 13. 성과\n\n# ============================================================\n\ndef performance_stats(\n\n    name,\n\n    curve,\n\n    turnover_series=None\n\n):\n\n    years = (\n\n        curve.index[-1]\n\n        - curve.index[0]\n\n    ).days / 365.25\n\n    cagr = (\n\n        curve.iloc[-1]\n\n        / curve.iloc[0]\n\n    ) ** (\n\n        1 / years\n\n    ) - 1\n\n    drawdown = (\n\n        curve\n\n        / curve.cummax()\n\n        - 1\n\n    )\n\n    ret = (\n\n        curve\n\n        .pct_change()\n\n        .dropna()\n\n    )\n\n    std = ret.std(\n\n        ddof=1\n\n    )\n\n    sharpe = (\n\n        ret.mean()\n\n        / std\n\n        * np.sqrt(252)\n\n        if std > 0\n\n        else np.nan\n\n    )\n\n    downside = ret[\n\n        ret < 0\n\n    ]\n\n    sortino = (\n\n        ret.mean()\n\n        / downside.std(\n\n            ddof=1\n\n        )\n\n        * np.sqrt(252)\n\n        if len(downside) > 1\n\n        and downside.std(\n\n            ddof=1\n\n        ) > 0\n\n        else np.nan\n\n    )\n\n    annual_turnover = (\n\n        turnover_series.loc[\n\n            curve.index[0]:\n\n        ].sum()\n\n        / years\n\n        if turnover_series\n\n        is not None\n\n        else 0.0\n\n    )\n\n    return {\n\n        "Strategy": name,\n\n        "CAGR": cagr,\n\n        "MDD": drawdown.min(),\n\n        "Sharpe": sharpe,\n\n        "Sortino": sortino,\n\n        "Calmar": (\n\n            cagr / abs(drawdown.min())\n\n            if drawdown.min() < 0\n\n            else np.nan\n\n        ),\n\n        "Ending_Multiple": (\n\n            curve.iloc[-1]\n\n        ),\n\n        "Annual_Turnover": (\n\n            annual_turnover\n\n        ),\n\n    }\n\ncomparison = pd.DataFrame([\n\n    performance_stats(\n\n        "US V8.2 FINAL",\n\n        strategy_live,\n\n        turnover\n\n    ),\n\n    performance_stats(\n\n        "S&P500",\n\n        sp500_live\n\n    ),\n\n    performance_stats(\n\n        "NASDAQ100",\n\n        nasdaq100_live\n\n    ),\n\n])\n\nprint("\\n" + "=" * 100)\n\nprint("성과 비교")\n\nprint("=" * 100)\n\nprint(\n\n    "기간:",\n\n    live_start.date(),\n\n    "~",\n\n    dates[-1].date()\n\n)\n\ndisplay(\n\n    comparison.style.format({\n\n        "CAGR": "{:.2%}",\n\n        "MDD": "{:.2%}",\n\n        "Sharpe": "{:.3f}",\n\n        "Sortino": "{:.3f}",\n\n        "Calmar": "{:.3f}",\n\n        "Ending_Multiple": "{:.2f}x",\n\n        "Annual_Turnover": "{:.2f}x",\n\n    })\n\n)\n\n# ============================================================\n\n# 14. 연도별 수익률 / 아웃퍼폼 체크\n\n# ============================================================\n\ndef yearly_returns(\n\n    curve\n\n):\n\n    result = {}\n\n    for year in sorted(\n\n        curve.index.year.unique()\n\n    ):\n\n        year_curve = curve[\n\n            curve.index.year\n\n            == year\n\n        ]\n\n        if len(\n\n            year_curve\n\n        ) == 0:\n\n            continue\n\n        first_date = (\n\n            year_curve.index[0]\n\n        )\n\n        pos = (\n\n            curve.index\n\n            .get_loc(\n\n                first_date\n\n            )\n\n        )\n\n        start_value = (\n\n            curve.iloc[\n\n                pos - 1\n\n            ]\n\n            if pos > 0\n\n            else 1.0\n\n        )\n\n        result[year] = (\n\n            year_curve.iloc[-1]\n\n            / start_value\n\n            - 1\n\n        )\n\n    return pd.Series(\n\n        result,\n\n        dtype=float\n\n    )\n\nyearly_table = pd.concat({\n\n    "V8.1": yearly_returns(\n\n        strategy_live\n\n    ),\n\n    "S&P500": yearly_returns(\n\n        sp500_live\n\n    ),\n\n    "NASDAQ100": yearly_returns(\n\n        nasdaq100_live\n\n    ),\n\n}, axis=1)\n\nyearly_table[\n\n    "Beat_SP500"\n\n] = (\n\n    yearly_table[\n\n        "V8.1"\n\n    ]\n\n    >\n\n    yearly_table[\n\n        "S&P500"\n\n    ]\n\n)\n\nyearly_table[\n\n    "Beat_NASDAQ100"\n\n] = (\n\n    yearly_table[\n\n        "V8.1"\n\n    ]\n\n    >\n\n    yearly_table[\n\n        "NASDAQ100"\n\n    ]\n\n)\n\nprint(\n\n    "\\n연도별 수익률 / 시장 아웃퍼폼"\n\n)\n\nyearly_display = (\n\n    yearly_table.copy()\n\n)\n\nyearly_display[\n\n    "Beat_SP500"\n\n] = (\n\n    yearly_display[\n\n        "Beat_SP500"\n\n    ]\n\n    .map({\n\n        True: "O",\n\n        False: "X"\n\n    })\n\n)\n\nyearly_display[\n\n    "Beat_NASDAQ100"\n\n] = (\n\n    yearly_display[\n\n        "Beat_NASDAQ100"\n\n    ]\n\n    .map({\n\n        True: "O",\n\n        False: "X"\n\n    })\n\n)\n\ndisplay(\n\n    yearly_display.style.format({\n\n        "V8.1":\n\n            "{:.2%}",\n\n        "S&P500":\n\n            "{:.2%}",\n\n        "NASDAQ100":\n\n            "{:.2%}",\n\n    })\n\n)\n\nvalid_sp = (\n\n    yearly_table[\n\n        [\n\n            "V8.1",\n\n            "S&P500"\n\n        ]\n\n    ]\n\n    .dropna()\n\n)\n\nvalid_ndx = (\n\n    yearly_table[\n\n        [\n\n            "V8.1",\n\n            "NASDAQ100"\n\n        ]\n\n    ]\n\n    .dropna()\n\n)\n\nbeat_sp_count = int(\n\n    (\n\n        valid_sp[\n\n            "V8.1"\n\n        ]\n\n        >\n\n        valid_sp[\n\n            "S&P500"\n\n        ]\n\n    ).sum()\n\n)\n\nbeat_ndx_count = int(\n\n    (\n\n        valid_ndx[\n\n            "V8.1"\n\n        ]\n\n        >\n\n        valid_ndx[\n\n            "NASDAQ100"\n\n        ]\n\n    ).sum()\n\n)\n\nprint(\n\n    f"\\nS&P500 아웃퍼폼: "\n\n    f"{beat_sp_count}/"\n\n    f"{len(valid_sp)}개 연도"\n\n)\n\nprint(\n\n    f"NASDAQ100 아웃퍼폼: "\n\n    f"{beat_ndx_count}/"\n\n    f"{len(valid_ndx)}개 연도"\n\n)\n\n# ============================================================\n\n# 15. 최근 신호\n\n# ============================================================\n\nprint("\\n" + "=" * 100)\n\nprint("최근 15개 월말 신호")\n\nprint("=" * 100)\n\ndisplay(\n\n    signals.tail(\n\n        15\n\n    ).style.format({\n\n        "Breadth": "{:.2%}",\n\n        "NASDAQ_SP500_RS6M": "{:+.2%}",\n\n        "SP500_DD252": "{:.2%}",\n\n        "Final_Exposure": "{:.0%}",\n\n        "Cash_Exposure": "{:.0%}",\n\n    })\n\n)\n\n# ============================================================\n# 16. 이번달 확정 포지션 / 다음달 예상 포지션\n# ============================================================\n\nlatest_data_date = pd.Timestamp(dates[-1])\n\n# 행 번호(예: 116/117)는 계속 바뀌므로 사용하지 않습니다.\n# 이번달 확정 = Effective_Date가 실제 날짜이고 최신 데이터일까지 이미 적용된 가장 최근 신호\nconfirmed_candidates = signals[\n    signals["Effective_Date"].notna()\n    & (\n        pd.to_datetime(signals["Effective_Date"])\n        <= latest_data_date\n    )\n].copy()\n\nif len(confirmed_candidates) == 0:\n    raise ValueError(\n        "최신 데이터일까지 적용된 확정 신호가 없습니다."\n    )\n\nconfirmed = (\n    confirmed_candidates\n    .sort_values(\n        [\n            "Effective_Date",\n            "Signal_Date",\n        ]\n    )\n    .iloc[-1]\n)\n\n# 다음달 임시 = 최신 데이터일을 월말이라고 가정해 계산된\n# Effective_Date = NaT 상태의 가장 최근 신호\npreview_candidates = signals[\n    signals["Effective_Date"].isna()\n    & (\n        pd.to_datetime(signals["Signal_Date"])\n        <= latest_data_date\n    )\n].copy()\n\nif len(preview_candidates) > 0:\n    preview = (\n        preview_candidates\n        .sort_values("Signal_Date")\n        .iloc[-1]\n    )\nelse:\n    # 예외적으로 NaT 행이 없으면 최신 신호를 임시 체크용으로 표시\n    preview = signals.iloc[-1]\n\nconfirmed_effective = pd.Timestamp(\n    confirmed["Effective_Date"]\n)\nconfirmed_month = (\n    confirmed_effective.to_period("M")\n)\n\npreview_signal_date = pd.Timestamp(\n    preview["Signal_Date"]\n)\npreview_month = (\n    preview_signal_date.to_period("M")\n    + 1\n)\n\n\ndef print_us_signal_block(\n    row,\n    title,\n):\n    """Google Colab에서 각 항목을 한 줄씩 출력."""\n    effective = (\n        "NaT"\n        if pd.isna(\n            row["Effective_Date"]\n        )\n        else str(\n            pd.Timestamp(\n                row["Effective_Date"]\n            ).date()\n        )\n    )\n\n    print(\n        "\\n"\n        + "=" * 100\n    )\n    print(title)\n    print("=" * 100)\n\n    print(\n        "신호일:",\n        pd.Timestamp(\n            row["Signal_Date"]\n        ).date()\n    )\n    print(\n        "다음 거래일 종가 체결일:",\n        effective\n    )\n    print(\n        "모드:",\n        row["Mode"]\n    )\n    print(\n        f"Breadth: "\n        f"{row[\'Breadth\']:.2%}"\n    )\n    print(\n        f"NASDAQ/S&P RS 6M: "\n        f"{row[\'NASDAQ_SP500_RS6M\']:+.2%}"\n    )\n    print(\n        "NASDAQ 강세:",\n        row["NASDAQ_Strong"]\n    )\n    print(\n        f"최종 투자비중: "\n        f"{row[\'Final_Exposure\']:.0%}"\n    )\n    print(\n        f"현금비중: "\n        f"{row[\'Cash_Exposure\']:.0%}"\n    )\n    print(\n        "선택:",\n        (str(row["Selected"]).strip() if str(row["Selected"]).strip()\n         else f"현금 {float(row[\'Cash_Exposure\']):.0%}" if float(row[\'Final_Exposure\']) < 1e-9 else "미선정")\n    )\n    print(\n        "3M RS Top2:",\n        row["RS3M_Top2"]\n    )\n    print(\n        "6M RS Top3:",\n        row["RS6M_Top3"]\n    )\n    print(\n        "비추세 Rank Momentum Top3:",\n        row[\n            "NonTrend_Rank6M_Skip1M_Top3"\n        ]\n    )\n\n\n# ------------------------------------------------------------\n# 16-1. 이번달 실제 운용 포지션 · 확정\n# ------------------------------------------------------------\n\nprint_us_signal_block(\n    confirmed,\n    (\n        f"{confirmed_month.year}년 "\n        f"{confirmed_month.month}월 "\n        "실제 운용 포지션 · 확정"\n    ),\n)\n\nprint(\n    "※ 위 신호는 이미 적용일이 확인된 확정 신호이며, "\n    "해당 월의 실제 운용 기준입니다."\n)\n\n\n# ------------------------------------------------------------\n# 16-2. 다음달 예상 포지션 · 임시 체크\n# ------------------------------------------------------------\n\nprint_us_signal_block(\n    preview,\n    (\n        f"{preview_month.year}년 "\n        f"{preview_month.month}월 "\n        "예상 포지션 · 임시 체크"\n    ),\n)\n\nprint(\n    "※ 위 신호는 "\n    f"{latest_data_date.date()} 현재까지의 데이터를 "\n    "월말이라고 가정해 계산한 임시 결과입니다."\n)\nprint(\n    "※ Effective_Date가 NaT이므로 아직 실제 매매 신호가 아니며, "\n    "월말까지 데이터가 변하면 결과도 바뀔 수 있습니다."\n)\n\n\n# ------------------------------------------------------------\n# 16-3. 이번달 확정 → 다음달 예상 변화 해석\n# ------------------------------------------------------------\n\nprint(\n    "\\n"\n    + "=" * 100\n)\nprint(\n    "이번달 확정 → 다음달 예상 포지션 변화 해석"\n)\nprint(\n    "=" * 100\n)\n\nconfirmed_selected = str(confirmed["Selected"]).strip() or (\n    f"현금 {float(confirmed[\'Cash_Exposure\']):.0%}"\n    if float(confirmed[\'Final_Exposure\']) < 1e-9 else "미선정")\npreview_selected = str(preview["Selected"]).strip() or (\n    f"현금 {float(preview[\'Cash_Exposure\']):.0%}"\n    if float(preview[\'Final_Exposure\']) < 1e-9 else "미선정")\n\nconfirmed_exposure = float(\n    confirmed["Final_Exposure"]\n)\npreview_exposure = float(\n    preview["Final_Exposure"]\n)\n\nconfirmed_breadth = float(\n    confirmed["Breadth"]\n)\npreview_breadth = float(\n    preview["Breadth"]\n)\n\nconfirmed_rs = float(\n    confirmed["NASDAQ_SP500_RS6M"]\n)\npreview_rs = float(\n    preview["NASDAQ_SP500_RS6M"]\n)\n\nprint(\n    "이번달 확정 포지션:",\n    (f"{confirmed_selected} / 주식 {confirmed_exposure:.0%} / 현금 {1-confirmed_exposure:.0%}"\n     if confirmed_exposure > 1e-9 else "주식 0% / 현금 100%")\n)\nprint(\n    "다음달 임시 예상:",\n    (f"{preview_selected} / 주식 {preview_exposure:.0%} / 현금 {1-preview_exposure:.0%}"\n     if preview_exposure > 1e-9 else "주식 0% / 현금 100%")\n)\n\nif confirmed_selected == preview_selected:\n    print(\n        "포지션 변화:",\n        "현재 선택 종목/지수가 그대로 유지되는 모습입니다."\n    )\nelse:\n    print(\n        "포지션 변화:",\n        f"{confirmed_selected}"\n        " → "\n        f"{preview_selected}"\n    )\n\nexposure_change = (\n    preview_exposure\n    - confirmed_exposure\n)\n\nif abs(\n    exposure_change\n) < 1e-12:\n    print(\n        "투자비중 변화:",\n        f"{confirmed_exposure:.0%}"\n        " → "\n        f"{preview_exposure:.0%}"\n        " (변화 없음)"\n    )\nelif exposure_change > 0:\n    print(\n        "투자비중 변화:",\n        f"{confirmed_exposure:.0%}"\n        " → "\n        f"{preview_exposure:.0%}"\n        f" (+{exposure_change:.0%}p)"\n    )\nelse:\n    print(\n        "투자비중 변화:",\n        f"{confirmed_exposure:.0%}"\n        " → "\n        f"{preview_exposure:.0%}"\n        f" ({exposure_change:.0%}p)"\n    )\n\nbreadth_change_pp = (\n    preview_breadth\n    - confirmed_breadth\n) * 100\n\nprint(\n    "Breadth 변화:",\n    f"{confirmed_breadth:.2%}"\n    " → "\n    f"{preview_breadth:.2%}"\n    f" ({breadth_change_pp:+.2f}%p)"\n)\n\nrs_change_pp = (\n    preview_rs\n    - confirmed_rs\n) * 100\n\nprint(\n    "NASDAQ/S&P RS 6M 변화:",\n    f"{confirmed_rs:+.2%}"\n    " → "\n    f"{preview_rs:+.2%}"\n    f" ({rs_change_pp:+.2f}%p)"\n)\n\nif (\n    bool(\n        confirmed["NASDAQ_Strong"]\n    )\n    == bool(\n        preview["NASDAQ_Strong"]\n    )\n):\n    print(\n        "NASDAQ 강세 조건:",\n        (\n            "유지"\n            if bool(\n                preview["NASDAQ_Strong"]\n            )\n            else "비활성 상태 유지"\n        )\n    )\nelse:\n    print(\n        "NASDAQ 강세 조건:",\n        str(\n            bool(\n                confirmed["NASDAQ_Strong"]\n            )\n        )\n        + " → "\n        + str(\n            bool(\n                preview["NASDAQ_Strong"]\n            )\n        )\n    )\n\nprint(\n    "※ 다음달 예상은 월말 확정 전 참고용이며, "\n    "실제 적용 신호는 월말 이후 다음 거래일 체결일이 생겨야 확정됩니다."\n)\n\n# ============================================================\n\n# 17. 그래프\n\n# ============================================================\n\nplt.figure(\n\n    figsize=(14, 7)\n\n)\n\nplt.plot(\n\n    strategy_live.index,\n\n    strategy_live,\n\n    label="US V8.2 FINAL",\n\n    linewidth=2\n\n)\n\nplt.plot(\n\n    sp500_live.index,\n\n    sp500_live,\n\n    label="S&P500"\n\n)\n\nplt.plot(\n\n    nasdaq100_live.index,\n\n    nasdaq100_live,\n\n    label="NASDAQ100"\n\n)\n\nplt.yscale("log")\n\nplt.title(\n\n    "US V8.2 FINAL vs S&P500 vs NASDAQ100"\n\n)\n\nplt.grid(\n\n    True,\n\n    alpha=0.3\n\n)\n\nplt.legend()\n\nplt.tight_layout()\n\nplt.show()\n\n# ============================================================\n\n# ============================================================\n'

class _DashboardUploadFiles:
    """google.colab.files.upload()를 Streamlit 업로드 bytes로 대체."""
    def __init__(self, excel_bytes, excel_name):
        self.excel_bytes = excel_bytes
        self.excel_name = excel_name or "uploaded.xlsx"

    def upload(self):
        return {self.excel_name: self.excel_bytes}

    def download(self, *_args, **_kwargs):
        # 대시보드에서는 결과 Excel 자동다운로드를 사용하지 않는다.
        return None



# ============================================================
# v11.60 미국 인버스 혼용 전략: HTS Excel · 월말 신호 · 조건부 QLD/SOXX
# - 기존 QQQ/TIP 최종 연구안 로직 보존
# - 관리자 업로드 -> 기존 GitHub 저장 -> 방문자 조회
# ============================================================
US_INVERSE_MIXED_SRC = '# -*- coding: utf-8 -*-\n"""\nQQQ + TIP 6개월 / HYG·IEI 4개월 신용 안전핀 — 최종 전략 (2026.12.05)\n========================================================\n[입력] 2018년부터의 HTS 일별 종가 Excel (일자, TIP, QQQ, SOXX, QLD, PSQ, SPMO, HYG, IEI; GLD는 선택)\n       Google Colab: 실행 후 Excel 파일을 선택하여 업로드.\n       yfinance, 외부 다운로드 사용하지 않음.\n       2018년 최초 관측일부터 신호의 준비기간(월봉 6개)을 계산하며,\n       HYG/IEI 비율의 4개월선까지 준비된 첫 유효 신호의 다음 달부터 성과를 집계함.\n       HYG·IEI의 초기 결측만 허용하며, 이후 결측은 오류로 중단함.\n       준비기간까지 수익에 임의로 포함하지 않음.\n\n[운용] 월말 종가로만 신호 평가, 다음 달 고정 목표비중 (월중 신호에 따른 리밸런싱 없음)\n       최근 데이터월이 아직 진행 중이라면 해당 신호는 \'다음 달 임시 예비 신호\'로만 표시.\n\n[상승] QQQ 및 TIP 종가가 각각 월봉 6개월 이동평균 위\n       QQQ 최근 3개월 수익률 > 0    : QLD 20% 편입\n       SOXX 월말 종가 > SOXX 6개월선: SOXX 35% 편입\n       두 조건 모두 충족           : QQQ45/QLD20/SOXX35\n       SOXX만 탈락, QLD 조건 충족 : QQQ80/QLD20 (SOXX 미편입 잔여 현금20%를 QQQ로)\n       QLD만 탈락               : QQQ60/SOXX35/현금5\n       둘 다 탈락               : QQQ60/현금40\n       최우선 안전핀             : QQQ 20거래일 연율화 변동성 >=\n                                    (과거 3년간 VOL20 중앙값 x 2) -> QQQ50/현금50.\n                                    중앙값은 최근 63거래일을 제외한 756거래일.\n       신규 신용 안전핀         : 월말 HYG/IEI <= 비율 자체의 4개월 단순이동평균.\n       두 안전핀 중 하나라도 발동하면 QQQ50/현금50.\n       HYG·IEI는 신호용이며 직접 매매하지 않음. 하락장 판단 및 운용은 변경 없음.\n[하락] 기본 SPMO50/PSQ50\n       QQQ 252일 고점 대비 낙폭 <= -30% 및\n       현재 VOL20 < 직전 월말 VOL20 -> SPMO50/현금50 (PSQ 제거)\n\n[백테스트]\n       신호월말 종가를 다음 달 보유수익률의 출발점으로 가정한 월말 기준 백테스트.\n       편도 비용 0.1%, 월간 리밸런싱 시 0.5 * L1(현금 포함, 기말 드리프트 반영) 계산.\n       실제 월말 신호 확인과 같은 종가 체결을 가정하므로 체결 실현 가능성을 확인해야 함.\n       마지막 미완성 월은 성과에서 제외; 포지션 예비 신호에서만 사용.\n\n[출력] 최종 전략 및 QQQ 벤치마크, 연도별 성과, 누적성과 및 MDD 그래프,\n       최근 확정 포지션 흐름, 이번 달 확정 목표 및 다음 달 임시 목표,\n       결정 사유/비중 변화/변동성 안전핀 상세.\n"""\n\nimport io\nfrom pathlib import Path\nimport numpy as np\nimport pandas as pd\nimport matplotlib.pyplot as plt\n# display is injected by Streamlit\n\n# =====================================\n# 0. 입력 설정\n# =====================================\n# Colab 파일 업로드 창으로 입력하는 것이 기본값입니다.\n# 일반 Python에서는 로컬 xlsx의 경로를 지정합니다.\nLOCAL_EXCEL_PATH = None\nSHEET_NAME = 0\n# 과거 파일의 마지막 월이 월중에 끝난 경우 True, 완전한 월말이면 False, 자동 판단은 None.\nLAST_MONTH_PROVISIONAL = None\n# 데이터 시작일을 특정 연도로 강제하지 않고 입력 파일의 첫날부터 사용합니다.\n# 필요시 특정 날짜부터만 분석하려면 아래 값을 "2018-01-01"처럼 지정하세요.\nDATA_START_DATE = None\nTX_COST = 0.001            # 편도 0.1%\nCREDIT_MA_MONTHS = 4       # HYG/IEI 월말 비율의 단순이동평균\nVOL_LOOKBACK = 20         # 20거래일 연율화 실현변동성\nVOL_HISTORY_DAYS = 756    # 과거 3년(거래일)\nVOL_EXCLUDE_RECENT = 63   # 최근 63거래일 제외\nVOL_MULTIPLIER = 2.0\nVOL_MIN_HISTORY = 252     # 히스토리가 짧은 초기에는 안전핀 발동하지 않음\nMDD_LOOKBACK = 252\nDOWN_PSQ_DD_TRIGGER = -0.30\nETF = ["QQQ", "QLD", "SOXX", "SPMO", "PSQ"]\nASSETS = ETF + ["현금"]\n\n\ndef section(title):\n    print("\\n" + "=" * 76)\n    print(title)\n    print("=" * 76)\n\n\n# Streamlit: only use administrator-uploaded Excel bytes.\nraw = pd.read_excel(io.BytesIO(EXCEL_BYTES), sheet_name=SHEET_NAME)\nraw.columns = [str(c).strip().upper() for c in raw.columns]\nraw = raw.rename(columns={"일자":"DATE", "날짜":"DATE", "날 짜":"DATE", "DATETIME":"DATE"})\nif "DATE" not in raw.columns:\n    raw = raw.rename(columns={raw.columns[0]:"DATE"})\nbase_required = ["TIP"] + ETF\ncredit_required = ["HYG", "IEI"]\nrequired = base_required + credit_required\nmissing = [name for name in required if name not in raw.columns]\nif missing:\n    raise ValueError(f"Excel 필수 열이 없습니다: {missing} / 현재 열: {raw.columns.tolist()}")\n\nif pd.api.types.is_numeric_dtype(raw["DATE"]):\n    raw["DATE"] = pd.to_datetime(raw["DATE"], unit="D", origin="1899-12-30", errors="coerce")\nelse:\n    raw["DATE"] = pd.to_datetime(raw["DATE"], errors="coerce")\nfor key in required:\n    raw[key] = pd.to_numeric(raw[key], errors="coerce")\n    raw.loc[raw[key] <= 0, key] = np.nan\nraw = raw.dropna(subset=["DATE"]).sort_values("DATE")\nraw = raw.drop_duplicates("DATE", keep="last").set_index("DATE")\nif DATA_START_DATE is not None:\n    raw = raw.loc[raw.index >= pd.Timestamp(DATA_START_DATE)]\nif raw.empty:\n    raise ValueError("설정한 데이터 시작일 이후의 가격 자료가 없습니다.")\nprices = raw[required].copy()\nif prices[base_required].isna().any().any():\n    bad = prices[prices[base_required].isna().any(axis=1)]\n    raise ValueError(f"기존 필수 ETF 결측 시세: {bad.index[:8].tolist()}")\n# 신용 ETF의 초기 결측은 기존 ETF의 준비기간 보존을 위해 허용. 미래값으로 보정하지 않음.\nfor ticker in credit_required:\n    first = prices[ticker].first_valid_index()\n    if first is None:\n        raise ValueError(f"{ticker} 유효 시세가 없습니다.")\n    bad = prices.loc[first:, ticker].isna()\n    if bad.any():\n        raise ValueError(f"{ticker} 최초 관측 이후 결측: {bad[bad].index[:8].tolist()}")\ncredit_start = max(prices[ticker].first_valid_index() for ticker in credit_required)\nif len(prices) < 280:\n    raise ValueError("6개월 추세·252일 낙폭 판단을 위한 데이터가 부족합니다.")\n\n# 각 월 마지막 실제 거래일의 종가. 최종 데이터월은 월중일 수 있으므로 별도 표시.\nmonthly = prices.groupby(prices.index.to_period("M")).tail(1)\nmonthly.index = monthly.index.to_period("M")\nmonthly = monthly[~monthly.index.duplicated(keep="last")]\nif not monthly.index.equals(pd.period_range(monthly.index[0], monthly.index[-1], freq="M")):\n    raise ValueError("월봉 데이터에 누락된 월이 있습니다.")\nsignal_days = {x.to_period("M"): x for x in prices.groupby(prices.index.to_period("M")).tail(1).index}\n\n# 데이터 파일 최신월이 \'현재 달\'이면 아직 미완성 월로 처리.\n# 현재 날짜 이전으로 종료된 오래된 파일은 마지막 월까지 확정으로 간주.\ntoday_ny = pd.Timestamp.now(tz="America/New_York")\nlatest_month = monthly.index[-1]\nlatest_is_provisional = (latest_month >= today_ny.tz_localize(None).to_period("M")\n                         if LAST_MONTH_PROVISIONAL is None else bool(LAST_MONTH_PROVISIONAL))\n# 실제 미래 날짜 시세가 있는 잘못된 입력은 차단.\nif prices.index[-1].date() > today_ny.date():\n    raise ValueError("입력 엑셀 마지막 날짜가 미국 현지 현재 날짜보다 미래입니다.")\ncomplete_months = monthly.index[:-1] if latest_is_provisional else monthly.index\nif len(complete_months) < 12:\n    raise ValueError("완료된 월 데이터가 충분하지 않습니다.")\n\nsection("입력 데이터 및 월말 신호 기준")\nprint(f"일별 데이터: {prices.index[0].date()} ~ {prices.index[-1].date()} / {len(prices):,} 거래일")\nprint(f"마지막 확정 월봉: {complete_months[-1]} ({signal_days[complete_months[-1]].date()})")\nprint(f"최신 관측 월봉: {latest_month} ({prices.index[-1].date()}) " +\n      ("[월중 임시]" if latest_is_provisional else "[월말 확정]"))\nprint("거래: 월말 판단 -> 다음 달 목표비중. 월중 리밸런싱 없음")\nprint(f"HYG/IEI 공동 관측 시작: {credit_start.date()}")\nprint("신용 안전핀: HYG/IEI 4개월선 이하 → 상승장 QQQ50/현금50")\n\n# =====================================\n# 1. 추세 및 안전핀 지표\n# =====================================\nma6_qqq = monthly["QQQ"].rolling(6, min_periods=6).mean()\nma6_tip = monthly["TIP"].rolling(6, min_periods=6).mean()\nma6_soxx = monthly["SOXX"].rolling(6, min_periods=6).mean()\nqqq_3m = monthly["QQQ"].pct_change(periods=3, fill_method=None)\n# 비율의 이동평균: HYG의 MA / IEI의 MA가 아님.\ncredit_ratio = monthly["HYG"] / monthly["IEI"]\ncredit_ma = credit_ratio.rolling(CREDIT_MA_MONTHS, min_periods=CREDIT_MA_MONTHS).mean()\ncredit_gap = credit_ratio / credit_ma - 1\n\nqqq_daily_returns = prices["QQQ"].pct_change(fill_method=None)\nvol20 = qqq_daily_returns.rolling(VOL_LOOKBACK, min_periods=VOL_LOOKBACK).std() * np.sqrt(252)\nvol_median_3y = vol20.shift(VOL_EXCLUDE_RECENT).rolling(\n    VOL_HISTORY_DAYS, min_periods=VOL_MIN_HISTORY\n).median()\nvol_ratio = vol20 / vol_median_3y.replace(0, np.nan)\nqqq_dd252 = prices["QQQ"] / prices["QQQ"].rolling(MDD_LOOKBACK, min_periods=MDD_LOOKBACK).max() - 1\n\n# 현재 월말의 직전 월말 변동성과 비교 (월중 임시 신호도 직전 확정월 변동성과 비교)\nsignals = []\nfor m in monthly.index:\n    signal_date = signal_days[m]\n    prior_month = m - 1\n    previous_signal_date = signal_days.get(prior_month)\n    up_qqq = bool(monthly.loc[m, "QQQ"] > ma6_qqq.loc[m]) if pd.notna(ma6_qqq.loc[m]) else False\n    up_tip = bool(monthly.loc[m, "TIP"] > ma6_tip.loc[m]) if pd.notna(ma6_tip.loc[m]) else False\n    credit_ready = bool(pd.notna(credit_ma.loc[m]) and pd.notna(credit_ratio.loc[m]))\n    credit_risk = bool(credit_ready and credit_ratio.loc[m] <= credit_ma.loc[m])\n    valid = bool(pd.notna(ma6_qqq.loc[m]) and pd.notna(ma6_tip.loc[m]) and credit_ready)\n    up = bool(valid and up_qqq and up_tip)\n    qld_ok = bool(pd.notna(qqq_3m.loc[m]) and qqq_3m.loc[m] > 0)\n    soxx_ok = bool(pd.notna(ma6_soxx.loc[m]) and monthly.loc[m, "SOXX"] > ma6_soxx.loc[m])\n    v = float(vol20.loc[signal_date]) if pd.notna(vol20.loc[signal_date]) else np.nan\n    vm = float(vol_median_3y.loc[signal_date]) if pd.notna(vol_median_3y.loc[signal_date]) else np.nan\n    vr = float(vol_ratio.loc[signal_date]) if pd.notna(vol_ratio.loc[signal_date]) else np.nan\n    dd = float(qqq_dd252.loc[signal_date]) if pd.notna(qqq_dd252.loc[signal_date]) else np.nan\n    prior_v = (float(vol20.loc[previous_signal_date])\n               if previous_signal_date is not None and pd.notna(vol20.loc[previous_signal_date]) else np.nan)\n    vol_falling = bool(pd.notna(v) and pd.notna(prior_v) and v < prior_v)\n    vol_safety = bool(up and pd.notna(vr) and vr >= VOL_MULTIPLIER)\n    credit_safety = bool(up and credit_risk)\n    safety = vol_safety or credit_safety\n    psq_off = bool(valid and not up and pd.notna(dd) and dd <= DOWN_PSQ_DD_TRIGGER and vol_falling)\n    signals.append({\n        "월":m, "신호일":signal_date, "유효":valid, "상승":up,\n        "QQQ_6개월선_상회":up_qqq, "TIP_6개월선_상회":up_tip,\n        "QQQ_6개월선":ma6_qqq.loc[m], "TIP_6개월선":ma6_tip.loc[m],\n        "SOXX_6개월선":ma6_soxx.loc[m], "QQQ_3개월수익률":qqq_3m.loc[m],\n        "QLD조건":qld_ok, "SOXX조건":soxx_ok,\n        "VOL20":v, "과거3년VOL20중앙값":vm, "변동성배율":vr,\n        "직전월말VOL20":prior_v, "변동성하락":vol_falling,\n        "QQQ_DD252":dd, "상승안전핀":safety, "하락PSQ제거":psq_off,\n        "HYG_IEI":credit_ratio.loc[m], "HYG_IEI_4개월선":credit_ma.loc[m],\n        "HYG_IEI_이격률":credit_gap.loc[m], "신용위험":credit_risk,\n        "신용준비":credit_ready, "변동성안전핀":vol_safety, "신용안전핀":credit_safety,\n        "완료":m in complete_months,\n    })\nsignal_df = pd.DataFrame(signals).set_index("월")\n\n# =====================================\n# 2. 최종 전략 목표 포지션 생성\n# =====================================\ndef zero_weights():\n    return pd.Series(0.0, index=ASSETS, dtype=float)\n\n\ndef allocation(s):\n    w = zero_weights()\n    if not bool(s["유효"]):\n        w["현금"] = 1.0\n        return w, "추세 지표 준비 부족: 현금 대기"\n    if s["상승"]:\n        if s["상승안전핀"]:\n            w["QQQ"] = 0.50\n            w["현금"] = 0.50\n            reasons = []\n            if s["변동성안전핀"]: reasons.append("변동성 2배 충격")\n            if s["신용안전핀"]: reasons.append("HYG/IEI 4개월선 이하")\n            return w, "상승·" + " + ".join(reasons) + ": QLD/SOXX 중단, QQQ50/현금50"\n        if s["QLD조건"] and s["SOXX조건"]:\n            w[["QQQ","QLD","SOXX"]] = [0.45,0.20,0.35]\n            return w, "상승·QLD/SOXX 모두 적격: QQQ45/QLD20/SOXX35"\n        if s["QLD조건"] and not s["SOXX조건"]:\n            w[["QQQ","QLD"]] = [0.80,0.20]\n            return w, "상승·SOXX 탈락·QQQ 3M 플러스: 미편입 잔여 현금을 QQQ로 대체"\n        if not s["QLD조건"] and s["SOXX조건"]:\n            w[["QQQ","SOXX","현금"]] = [0.60,0.35,0.05]\n            return w, "상승·QLD 탈락·SOXX 적격: QQQ60/SOXX35/현금5"\n        w[["QQQ","현금"]] = [0.60,0.40]\n        return w, "상승·QLD/SOXX 모두 탈락: QQQ60/현금40"\n    if s["하락PSQ제거"]:\n        w[["SPMO","현금"]] = [0.50,0.50]\n        return w, "하락·QQQ DD -30% 이하 + 전월 대비 변동성 하락: PSQ 제거"\n    w[["SPMO","PSQ"]] = [0.50,0.50]\n    return w, "하락·깊은 DD/변동성 하락 조건 미충족: SPMO50/PSQ50"\n\nweights_final = {}\nfor m in signal_df.index:\n    w, why = allocation(signal_df.loc[m])\n    if not np.isclose(w.sum(),1.0):\n        raise AssertionError(f"월별 비중 합계 오류: {m}")\n    weights_final[m] = w\n    signal_df.loc[m,"판단근거"] = why\n\n# =====================================\n# 3. 백테스트: 완료 월만, 익월 수익 적용\n# =====================================\nmonthly_returns = monthly[ETF].pct_change(fill_method=None)\ncomplete_months_set = set(complete_months)\nvalid_test_months = [m for m in monthly.index if m in complete_months_set\n                     and (m - 1) in signal_df.index\n                     and bool(signal_df.loc[m-1, "유효"])\n                     and monthly_returns.loc[m].notna().all()]\n# 시작 연도를 고정하지 않습니다.\n# 6개월 월봉 신호가 처음 유효해지는 달의 다음 달부터 실제 운용수익을 평가합니다.\n# 예) 2018-12-07 첫 관측 -> 2019-05 월말 첫 유효 신호 -> 2019-06부터 성과 계산.\n# 가장 이른 원천 데이터부터 모두 신호 산출에 반영하되, 신호 준비기간은 수익에서 제외.\nif not valid_test_months:\n    raise ValueError("유효한 신호에 따른 백테스트 시작월이 없습니다.")\nfirst_valid_signal_month = next((m for m in signal_df.index if bool(signal_df.loc[m, "유효"])), None)\nif first_valid_signal_month is None:\n    raise ValueError("6개월 이동평균이 계산되는 유효 신호월이 없습니다.")\nprint(f"최초 유효 신호: {first_valid_signal_month} "\n      f"({signal_df.loc[first_valid_signal_month, \'신호일\'].date()})")\nprint(f"백테스트 시작월: {valid_test_months[0]} (첫 유효 신호의 다음 달)")\nprint(f"원천 데이터 최초일: {prices.index.min().date()} / 신호 준비기간은 성과에 미포함")\nif len(valid_test_months) < 12:\n    raise ValueError("백테스트에 필요한 완료월이 부족합니다.")\nif any(valid_test_months[j] != valid_test_months[j-1]+1 for j in range(1,len(valid_test_months))):\n    raise ValueError("월별 시계열이 연결되어 있지 않습니다. 중간에 빠진 월을 확인하세요.")\n\n\ndef backtest(weight_map, track_daily=False):\n    equity = 1.0\n    previous_post_return = zero_weights()\n    previous_post_return["현금"] = 1.0\n    output, mark_to_market = [], []\n    for month in valid_test_months:\n        signal_month = month - 1\n        w = weight_map[signal_month].copy()\n        # 현금을 포함한 전체 목표 비중의 거래 회전액: 매수·매도 한 방향 기준\n        turnover = 0.5 * float((w - previous_post_return).abs().sum())\n        fee = turnover * TX_COST\n        start_equity_after_fee = equity*(1-fee)\n        rets = monthly_returns.loc[month,ETF].astype(float)\n        gross = float(1.0 + (w[ETF]*rets).sum())\n        if gross <= 0: raise ValueError(f"ETF 월간 수익/비중 오류: {month}")\n        equity = start_equity_after_fee*gross\n        realized = (1-fee)*gross - 1.0\n        output.append({"적용월":str(month),"신호일":signal_df.loc[signal_month,"신호일"],\n                       **{a:float(w[a]) for a in ASSETS},\n                       "거래회전율":turnover,"거래비용":fee,"월수익률":realized,\n                       "누적배수":equity})\n        # 월중 평가액 검증: 월중 비중변경 없음, 각 ETF 가격의 보유수익 변화만 반영.\n        if track_daily:\n            anchor_date = signal_df.loc[signal_month,"신호일"]\n            anchor_prices = prices.loc[anchor_date,ETF]\n            sub = prices.loc[prices.index.to_period("M") == month, ETF]\n            for date,row in sub.iterrows():\n                factor = float(w["현금"] + (w[ETF]*(row/anchor_prices)).sum())\n                mark_to_market.append((date,start_equity_after_fee*factor))\n        previous_post_return = w.copy()\n        for a in ETF:\n            previous_post_return[a] *= (1+float(rets[a]))/gross\n        previous_post_return["현금"] /= gross\n        assert abs(float(previous_post_return.sum())-1.0) < 1e-8\n    result = pd.DataFrame(output).set_index("적용월")\n    return result, pd.Series(dict(mark_to_market),name="일별평가배수").sort_index()\n\nfinal_bt, final_daily = backtest(weights_final,track_daily=True)\nqqq_mrets = monthly_returns.loc[[pd.Period(x) for x in valid_test_months],"QQQ"]\nqqq_mrets.index = [str(x) for x in valid_test_months]\nqqq_curve = (1+qqq_mrets).cumprod()\n\n\ndef metrics(r, curve=None, daily=None):\n    if curve is None:curve=(1+r).cumprod()\n    n=len(r); years=n/12\n    cagr=float(curve.iloc[-1])**(1/years)-1\n    vals=np.r_[1.0,curve.values.astype(float)]\n    dd=vals/np.maximum.accumulate(vals)-1\n    annual_vol=float(r.std(ddof=1)*np.sqrt(12))\n    result={"CAGR":cagr,"월말 MDD":float(dd.min()),"연율화 변동성":annual_vol,\n            "누적배수":float(curve.iloc[-1]),"월승률":float((r>0).mean())}\n    if daily is not None and len(daily):\n        vals_d=np.r_[1.0,daily.values.astype(float)]\n        result["일별 평가 MDD"] = float((vals_d/np.maximum.accumulate(vals_d)-1).min())\n        result["칼마비율(일별 MDD)"] = cagr / abs(result["일별 평가 MDD"]) if result["일별 평가 MDD"] < 0 else np.nan\n    return result\n\nqqq_daily = prices.loc[final_daily.index,"QQQ"] / prices.loc[signal_days[valid_test_months[0]-1],"QQQ"]\nstats=pd.DataFrame({\n    "최종 전략 (신용 4M)":metrics(final_bt["월수익률"],final_bt["누적배수"],final_daily),\n    "QQQ Buy & Hold":metrics(qqq_mrets,qqq_curve,qqq_daily),\n}).T\nsection("백테스트 성과: 완료된 월만 반영")\nprint(f"평가기간: {valid_test_months[0]} ~ {valid_test_months[-1]} / {len(valid_test_months)}개월")\nprint("편도 거래비용 0.1% · 월말 목표비중 기준 · 월중 리밸런싱 없음")\ndisplay(stats.style.format({"CAGR":"{:.2%}","월말 MDD":"{:.2%}",\n                            "일별 평가 MDD":"{:.2%}","연율화 변동성":"{:.2%}",\n                            "누적배수":"{:.2f}배","월승률":"{:.2%}","칼마비율(일별 MDD)":"{:.2f}"}, na_rep="-"))\n\nannual=pd.DataFrame({\n    "최종 전략 (신용 4M)":final_bt["월수익률"],\n    "QQQ Buy & Hold":qqq_mrets,\n})\nannual.index=pd.Index([int(x[:4]) for x in annual.index],name="연도")\nannual=(1+annual).groupby(level=0).prod()-1\nannual["QQQ 대비 초과수익(%p)"] = (annual["최종 전략 (신용 4M)"]-annual["QQQ Buy & Hold"])*100\nsection("연도별 수익률 (첫해/마지막해는 부분기간)")\ndisplay(annual.style.format({"최종 전략 (신용 4M)":"{:+.2%}",\n                            "QQQ Buy & Hold":"{:+.2%}","QQQ 대비 초과수익(%p)":"{:+.2f}"}))\n\n# =====================================\n# 4. 누적성과 / 낙폭 그래프 (전략 vs QQQ)\n# =====================================\nplt.rcParams["axes.unicode_minus"] = False\nxdates=pd.to_datetime([f"{m}-01" for m in final_bt.index])\nfig,ax=plt.subplots(figsize=(13,5.5))\nax.plot(xdates,final_bt["누적배수"],label="Final conditional strategy",linewidth=2.2)\nax.plot(xdates,qqq_curve.values,label="QQQ buy & hold",linewidth=1.9,linestyle="--")\nax.set_title("Monthly rebalancing: Final Strategy vs QQQ")\nax.set_ylabel("Growth of 1.0")\nax.grid(alpha=.27);ax.legend();fig.tight_layout();plt.show()\n\nfig,ax=plt.subplots(figsize=(13,4.8))\nfor curve,label,style in [(final_daily,"Final strategy","-"),\n                           (qqq_daily,"QQQ buy & hold","--")]:\n    v=np.r_[1.0,curve.values.astype(float)]\n    d=(v/np.maximum.accumulate(v)-1)*100\n    ax.plot(curve.index,d[1:],linestyle=style,label=label,linewidth=1.9)\nax.set_title("Daily mark-to-market drawdown: Final Strategy vs QQQ")\nax.set_ylabel("Drawdown (%)")\nax.axhline(0,color="gray",linewidth=.8);ax.grid(alpha=.27);ax.legend();fig.tight_layout();plt.show()\n\n# =====================================\n# 5. 확정/임시 포지션 & 비중이 나온 이유\n# =====================================\ndef weight_string(w):\n    return " / ".join(f"{k} {float(v):.0%}" for k,v in w.items() if v > 1e-8)\n\n\ndef fmt(x,kind="pct"):\n    if pd.isna(x):return "자료 준비 중"\n    if kind == "pct":return f"{float(x):.2%}"\n    if kind == "ratio":return f"{float(x):.2f}배"\n    return f"{float(x):,.2f}"\n\n\ndef print_reason(m, label):\n    s=signal_df.loc[m];w=weights_final[m]\n    section(f"{label} | {m+1} 운용 포지션")\n    print("신호 관측일     :",pd.Timestamp(s["신호일"]).date())\n    print("적용 월         :",m+1)\n    print("확정 여부       :","확정" if s["완료"] else "임시 예비 신호 (월말 변경 가능)")\n    print("시장 상태       :","상승추세" if s["상승"] else "하락추세" if s["유효"] else "신호 준비중")\n    print("최종 목표비중   :",weight_string(w))\n    print("판단 이유       :",s["판단근거"])\n    print("QQQ 종가/6M선  :",f"{monthly.loc[m,\'QQQ\']:.2f} / {fmt(s[\'QQQ_6개월선\'],\'number\')}",\n          "(상회)" if s["QQQ_6개월선_상회"] else "(미달)")\n    print("TIP 종가/6M선  :",f"{monthly.loc[m,\'TIP\']:.2f} / {fmt(s[\'TIP_6개월선\'],\'number\')}",\n          "(상회)" if s["TIP_6개월선_상회"] else "(미달)")\n    print("QQQ 최근 3M    :",fmt(s["QQQ_3개월수익률"]),\n          "→ QLD 적격" if s["상승"] and s["QLD조건"] else\n          "→ QLD 제외" if s["상승"] else "→ 하락장: QLD 투자 대상 아님")\n    print("SOXX 종가/6M선 :",f"{monthly.loc[m,\'SOXX\']:.2f} / {fmt(s[\'SOXX_6개월선\'],\'number\')}",\n          "→ SOXX 적격" if s["상승"] and s["SOXX조건"] else\n          "→ SOXX 제외" if s["상승"] else "→ 하락장: SOXX 투자 대상 아님")\n    print("HYG / IEI      :", f"{s[\'HYG_IEI\']:.6f} / 4M선 {s[\'HYG_IEI_4개월선\']:.6f}")\n    print("신용 이격률    :",fmt(s["HYG_IEI_이격률"]),\n          "→ 위험" if s["신용위험"] else "→ 정상" if s["신용준비"] else "→ 준비 중")\n    print("신용 안전핀    :", "발동" if s["신용안전핀"] else\n          "하락장이라 비적용" if not s["상승"] else "미발동")\n    print("QQQ VOL20      :",fmt(s["VOL20"]),"/ 3년 중앙값",fmt(s["과거3년VOL20중앙값"]),\n          "/ 충격배율",fmt(s["변동성배율"],"ratio"))\n    print("변동성 안전핀  :",\n          "발동 (QQQ 50% + 현금 50%)" if s["변동성안전핀"] else\n          "변동성 2배이지만 하락장이라 비적용" if (not s["상승"] and pd.notna(s["변동성배율"])\n                                       and s["변동성배율"] >= VOL_MULTIPLIER) else "미발동")\n    print("최종 상승 안전핀:", "발동 (QQQ 50% + 현금 50%)" if s["상승안전핀"] else "미발동")\n    print("QQQ 252일 DD   :",fmt(s["QQQ_DD252"]),\n          "/ 직전월말 VOL20",fmt(s["직전월말VOL20"]))\n    print("변동성 전월대비 :","하락" if s["변동성하락"] else "하락 아님")\n    print("하락 PSQ 제거  :","발동 (SPMO 50% + 현금 50%)" if s["하락PSQ제거"] else "미발동")\n    if not s["상승"]:\n        fails=[]\n        if not bool(s["QQQ_6개월선_상회"]):fails.append("QQQ가 6개월선 아래")\n        if not s["TIP_6개월선_상회"]:fails.append("TIP이 6개월선 아래")\n        if fails:print("하락 판단 근거 :",", ".join(fails))\n        if not s["하락PSQ제거"]:\n            x = ("QQQ 낙폭이 -30%에 미달" if pd.isna(s["QQQ_DD252"]) or s["QQQ_DD252"] > DOWN_PSQ_DD_TRIGGER\n                 else "20일 변동성이 전월말보다 하락하지 않음")\n            print("PSQ 유지 이유  :",x)\n\nconfirmed_m = complete_months[-1]\ncurrent_m = confirmed_m + 1\npreview_m = latest_month\n\nprint_reason(confirmed_m,"이번 달 확정")\nif latest_is_provisional:\n    print_reason(preview_m,"다음 달 임시 예비")\nelse:\n    section("다음 달 예비 포지션")\n    print("현재 파일에는 최신 월중 관측치가 없어 예비 신호를 별도로 계산할 수 없습니다.")\n    print("마지막 완료 월말 기준 다음 운용월 목표:", weight_string(weights_final[confirmed_m]))\n\n# 월말 종가 신호의 \'목표 비중\'은 월중 시가 변동을 반영한 실제 보유비중과 다름.\nsection("현재 확정 목표 / 다음 달 예비 목표 비교")\nnew_weights=weights_final[preview_m] if latest_is_provisional else weights_final[confirmed_m]\ncompare=pd.DataFrame({\n    "이번 달 확정 목표":weights_final[confirmed_m],\n    "다음 달 월중 예비 목표":new_weights if latest_is_provisional else np.nan,\n})\nif latest_is_provisional:\n    compare["변화(%p)"]=(compare["다음 달 월중 예비 목표"]-compare["이번 달 확정 목표"])*100\nelse:compare["변화(%p)"]=np.nan\ndisplay(compare.style.format({"이번 달 확정 목표":"{:.0%}","다음 달 월중 예비 목표":"{:.0%}",\n                              "변화(%p)":"{:+.0f}"},na_rep="—"))\n\nif latest_is_provisional and latest_month == current_m:\n    # 현재 보유한 \'목표 비중\'이 가격변동으로 얼마나 달라졌는지 추정.\n    # 이는 해당 월중 거래하지 않았다는 가정의 모델 추정치입니다.\n    last_m_end=signal_df.loc[confirmed_m,"신호일"]\n    growth=prices.loc[prices.index[-1],ETF]/prices.loc[last_m_end,ETF]\n    target=weights_final[confirmed_m]\n    vals=pd.Series({k:float(target[k]*growth[k]) for k in ETF})\n    vals["현금"]=float(target["현금"])\n    drifted=vals/vals.sum()\n    section(f"{current_m} 월중 실제 보유비중 추정 (리밸런싱 없음)")\n    print(f"{pd.Timestamp(last_m_end).date()} 월말 목표비중을 유지하고 {prices.index[-1].date()} 종가로 평가")\n    print("현재 비중 추정:",weight_string(drifted))\n    print("※ 포트폴리오 입출금·슬리피지·개별 체결가를 반영하지 않은 모델 추정입니다.")\n\n# =====================================\n# 6. 최근 월별 포지션 동향 및 상세 신호\n# =====================================\nhistory=[]\nfor m in signal_df.index:\n    if not bool(signal_df.loc[m,"유효"]):continue\n    if m not in complete_months_set and not (latest_is_provisional and m==latest_month):continue\n    w=weights_final[m]\n    s=signal_df.loc[m]\n    history.append({"신호월말":str(s["신호일"].date()),"운용월":str(m+1),\n                    "구분":"확정" if s["완료"] else "임시",\n                    "시장":"상승" if s["상승"] else "하락",\n                    **{k:float(w[k]) for k in ASSETS},\n                    "변동성배율":s["변동성배율"],"QQQ_DD252":s["QQQ_DD252"],\n                    "HYG/IEI":s["HYG_IEI"],"신용4M이격":s["HYG_IEI_이격률"],\n                    "신용안전핀":"발동" if s["신용안전핀"] else "—",\n                    "변동성안전핀":"발동" if s["변동성안전핀"] else "—",\n                    "의사결정":s["판단근거"]})\nhistory_df=pd.DataFrame(history)\nsection("최근 12개월 월말 신호 및 포지션 흐름")\nif len(history_df):\n    show=history_df.tail(13).copy()\n    display(show.style.format({**{k:"{:.0%}" for k in ASSETS},\n                               "변동성배율":"{:.2f}배","QQQ_DD252":"{:.1%}","HYG/IEI":"{:.5f}","신용4M이격":"{:+.2%}"},na_rep="—"))\nprint("\\n[해석] \'확정\'은 월말 신호에 따른 운용월 목표 비중, \'임시\'는 최신 월중 관측치로 계산한 다음 달 예비 비중입니다.")\nprint("[주의] 과거 변동성 중앙값이 충분하지 않은 초기 기간에는 적응형 변동성 안전핀이 발동하지 않습니다.")\nprint("[주의] 배당·분할 반영 시세 사용 권장. 입력 가격을 임의로 수정하지 않습니다.")\nprint("[주의] 월말 종가 신호 및 동일 종가 체결 가정, 현금 수익률 0%, 기존 거래비용 산식 유지.")\n\n\n# Common summary for the risk indicator and the strategy page.\ndef _dashboard_signal(month):\n    d = signal_df.loc[month].to_dict()\n    d["QQQ_종가"] = float(monthly.loc[month, "QQQ"])\n    d["TIP_종가"] = float(monthly.loc[month, "TIP"])\n    return d\n\ndashboard_inverse_summary = {\n    "method": "credit_ratio_ma4_v1",\n    "latest_data_date": pd.Timestamp(prices.index[-1]),\n    "latest_is_provisional": bool(latest_is_provisional),\n    "confirmed_month": str(confirmed_m),\n    "preview_month": str(preview_m),\n    "current_allocation": weights_final[confirmed_m].copy(),\n    "next_allocation": weights_final[preview_m].copy() if latest_is_provisional else None,\n    "confirmed_signal": _dashboard_signal(confirmed_m),\n    "preview_signal": _dashboard_signal(preview_m),\n    "metrics": stats.copy(),\n}\n'

def run_us_inverse_mixed(excel_bytes):
    # Colab 출력 순서/표/그래프를 이벤트로 수집해 원본 화면 양식에 맞게 표시.
    return run_colab_source(
        US_INVERSE_MIXED_SRC,
        figure_mode="png",
        extra_ns={"EXCEL_BYTES": excel_bytes},
        capture_names=["dashboard_inverse_summary"],
    )



def _inverse_current_summary(result):
    if not isinstance(result, (tuple, list)) or len(result) < 2 or not result[0] or not isinstance(result[1], dict):
        return None
    summary = result[1].get("dashboard_inverse_summary")
    if not isinstance(summary, dict) or summary.get("method") != "credit_ratio_ma4_v1":
        return None
    return summary


def _shared_inverse_update(page_key):
    """One Excel upload, one calculation, one persisted result for both menus."""
    if not IS_ADMIN:
        st.caption("회원에게는 최신 저장 결과만 표시합니다. Excel 업로드·계산은 관리자 전용입니다.")
        return
    uploaded = st.file_uploader(
        "미국 위험신호 · 인버스 혼용 공통 HTS Excel 업로드",
        type=["xlsx", "xls"], key=f"shared_inverse_excel_{page_key}",
        help="첫 시트: 일자/DATE, QQQ, TIP, QLD, SOXX, SPMO, PSQ, HYG, IEI 필수. GLD 선택.",
    )
    if st.button("📥 공통 Excel 계산 및 두 메뉴 업데이트", key=f"shared_inverse_run_{page_key}", disabled=uploaded is None):
        with st.spinner("HTS Excel로 두 메뉴의 공통 결과를 계산 중입니다..."):
            try:
                result = run_us_inverse_mixed(uploaded.getvalue())
                if _inverse_current_summary(result) is None:
                    st.error("계산 실패: 기존 저장 결과는 유지됩니다.")
                    if isinstance(result, (tuple, list)) and len(result) > 2:
                        with st.expander("오류 상세"):
                            st.code(str(result[2])[-12000:], language="text")
                    return
                updated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                ok, msg = github_save_result("us_inverse", result, updated)
                if ok:
                    st.session_state.us_inverse_result = result
                    st.session_state.us_inverse_updated = updated
                    st.success("미국 위험신호 및 미국 인버스 혼용 전략 업데이트 완료 · 공통 GitHub 결과 저장")
                else:
                    st.error("계산 완료, GitHub 저장 실패: 기존 결과 유지 · " + str(msg))
            except Exception as e:
                st.error(f"공통 Excel 업데이트 오류: {e}")


def _fmt_signal_date(v):
    try:
        if pd.isna(v):
            return "NaT"
        return pd.Timestamp(v).strftime("%Y-%m-%d")
    except Exception:
        return str(v)


def _render_credit_risk_signal(signal, allocation, heading):
    d = signal
    st.markdown("### " + heading)
    if not d.get("유효"):
        st.info("신호 준비기간: QQQ/TIP 6개월 및 HYG/IEI 4개월 월봉이 필요합니다.")
        return
    up = bool(d.get("상승"))
    mode = "방어 모드" if not up else "공격 제한 모드" if d.get("상승안전핀") else "공격 모드"
    a,b,c,e = st.columns(4)
    with a: card("시장 신호", mode, f"기준 {_fmt_signal_date(d.get('신호일'))}")
    with b: card("QQQ 6개월선 이격률", f"{d['QQQ_종가']/d['QQQ_6개월선']-1:+.2%}", f"종가 {d['QQQ_종가']:.2f} / 6개월선 {d['QQQ_6개월선']:.2f}")
    with c: card("TIP 6개월선 이격률", f"{d['TIP_종가']/d['TIP_6개월선']-1:+.2%}", f"종가 {d['TIP_종가']:.2f} / 6개월선 {d['TIP_6개월선']:.2f}")
    with e: card("HYG/IEI 4개월선 이격률", f"{d['HYG_IEI_이격률']:+.2%}", f"비율 {d['HYG_IEI']:.6f} / 4개월선 {d['HYG_IEI_4개월선']:.6f}")
    credit = "위험" if d.get("신용위험") else "정상"
    vol = _inverse_number(d.get("변동성배율"))
    st.caption(f"신용시장: {credit} · 변동성 배율: {vol} · 신용 안전핀: {'발동' if d.get('신용안전핀') else '미발동' if up else '하락장 비적용'} · 변동성 안전핀: {'발동' if d.get('변동성안전핀') else '미발동' if up else '하락장 비적용'}")
    if isinstance(allocation, (pd.Series, dict)):
        st.write("**목표 포지션:** " + " / ".join(f"{k} {float(v):.0%}" for k,v in allocation.items() if float(v)>1e-8))
    st.caption(str(d.get("판단근거", "")))

def _inverse_pct(v, digits=2):
    """인버스 혼용 신호의 수치만 보기 좋게 표시. 원 계산값은 변경하지 않는다."""
    try:
        x = float(v)
        return f"{x:.{digits}%}" if np.isfinite(x) else "자료 준비 중"
    except (TypeError, ValueError):
        return "자료 준비 중"


def _inverse_number(v, digits=2):
    try:
        x = float(v)
        return f"{x:,.{digits}f}" if np.isfinite(x) else "자료 준비 중"
    except (TypeError, ValueError):
        return "자료 준비 중"


def _render_inverse_position_box(title, subtitle, allocation, signal, status="confirmed"):
    """미국 월단위 리밸런싱과 동일한 확정/임시 박스 UI. GitHub 기존 저장 결과도 호환."""
    import html as _html
    if not isinstance(allocation, (pd.Series, dict)):
        return False
    d = signal if isinstance(signal, dict) else {}
    w = pd.Series(allocation, dtype=float).reindex(
        ["QQQ", "QLD", "SOXX", "SPMO", "PSQ", "현금"], fill_value=0.0
    )
    up = bool(d.get("상승", False))
    valid = bool(d.get("유효", True))
    cap = bool(d.get("변동성안전핀", False))
    psq_off = bool(d.get("하락PSQ제거", False))
    ratio = d.get("변동성배율", np.nan)
    try:
        shock_in_down = (not up and np.isfinite(float(ratio)) and float(ratio) >= 2.0)
    except (TypeError, ValueError):
        shock_in_down = False

    invested = sum(float(w.get(t, 0)) for t in ["QQQ", "QLD", "SOXX", "SPMO", "PSQ"])
    position = " / ".join(
        f"{t} {_inverse_pct(w[t], 0)}"
        for t in ["QQQ", "QLD", "SOXX", "SPMO", "PSQ", "현금"]
        if float(w[t]) > 1e-8
    ) or "현금 100%"
    rows = [
        ("신호 관측일", _fmt_signal_date(d.get("신호일"))),
        ("시장 상태", "신호 준비 중" if not valid else "상승추세" if up else "하락추세"),
        ("최종 목표 포지션", position),
        ("투자비중 / 현금비중", f"{_inverse_pct(invested, 0)} / {_inverse_pct(w['현금'], 0)}"),
        ("포지션 선정 이유", d.get("판단근거", "-")),
        ("QQQ 6개월선", f"{_inverse_number(d.get('QQQ_6개월선'))} / " + ("상회" if d.get("QQQ_6개월선_상회") else "이탈")),
        ("TIP 6개월선", f"{_inverse_number(d.get('TIP_6개월선'))} / " + ("상회" if d.get("TIP_6개월선_상회") else "이탈")),
        ("HYG/IEI 비율 / 4개월선", f"{_inverse_number(d.get('HYG_IEI'), 6)} / {_inverse_number(d.get('HYG_IEI_4개월선'), 6)}"),
        ("HYG/IEI 4개월선 이격률", _inverse_pct(d.get("HYG_IEI_이격률"))),
        ("신용시장 안전핀", "발동 · QQQ 50% / 현금 50%" if d.get("신용안전핀") else "하락장에는 적용 안 함" if not up else "미발동"),
        ("QQQ 최근 3개월 수익률", _inverse_pct(d.get("QQQ_3개월수익률"))),
        ("QLD / SOXX 편입 조건", ("적격" if d.get("QLD조건") else "미충족") + " / " + ("적격" if d.get("SOXX조건") else "미충족")),
        ("SOXX 6개월선", _inverse_number(d.get("SOXX_6개월선"))),
        ("QQQ 20일 연율화 변동성", _inverse_pct(d.get("VOL20"))),
        ("과거 3년 VOL20 중앙값", _inverse_pct(d.get("과거3년VOL20중앙값"))),
        ("변동성 충격 배율", _inverse_number(ratio, 2) + "배" if pd.notna(ratio) else "자료 준비 중"),
        ("상승장 변동성 안전핀", "발동 · QQQ 50% / 현금 50%" if cap else "하락장에는 적용 안 함" if shock_in_down else "미발동"),
        ("QQQ 252일 고점 대비 낙폭", _inverse_pct(d.get("QQQ_DD252"))),
        ("직전 월말 20일 변동성", _inverse_pct(d.get("직전월말VOL20"))),
        ("20일 변동성 전월 대비", "하락" if d.get("변동성하락") else "하락 조건 미충족"),
        ("하락장 PSQ 제거", "발동 · SPMO 50% / 현금 50%" if psq_off else "미발동"),
    ]
    if not up and not psq_off and valid:
        dd = d.get("QQQ_DD252", np.nan)
        try:
            sufficient_dd = np.isfinite(float(dd)) and float(dd) <= -0.30
        except (TypeError, ValueError):
            sufficient_dd = False
        rows.append(("PSQ 유지 이유", "QQQ 낙폭 -30% 조건 미달" if not sufficient_dd else "전월 말 대비 변동성 하락 조건 미달"))

    row_html = "".join(
        '<div class="td-monthly-row">'
        f'<div class="td-monthly-label">{_html.escape(str(label))}</div>'
        f'<div class="td-monthly-value">{_html.escape(str(value))}</div>'
        '</div>'
        for label, value in rows
    )
    status_class = "confirmed" if status == "confirmed" else "preview"
    badge = "이번달 실제 운용 · 확정" if status == "confirmed" else "다음달 예상 · 임시"
    st.markdown(
        f'<div class="td-monthly-panel {status_class}">'
        f'<div class="td-monthly-head">'
        f'<div class="td-monthly-badge">{_html.escape(badge)}</div>'
        f'<div class="td-monthly-title">{_html.escape(str(title))}</div>'
        f'<div class="td-monthly-sub">{_html.escape(str(subtitle))}</div>'
        '</div>'
        f'<div class="td-monthly-grid">{row_html}</div>'
        '</div>',
        unsafe_allow_html=True,
    )
    return True


def _inverse_console_sections(text):
    """Colab section() 헤더 기준으로 텍스트를 구획한다. 원본 표/그림은 건드리지 않는다."""
    pat = re.compile(r"(?m)^={30,}[ \t]*\n([^\n]+)\n={30,}[ \t]*(?:\n|$)")
    found = list(pat.finditer(str(text)))
    if not found:
        return [(None, str(text))] if str(text).strip() else []
    sections = []
    before = str(text)[:found[0].start()].strip()
    if before:
        sections.append((None, before))
    for i, hit in enumerate(found):
        end = found[i + 1].start() if i + 1 < len(found) else len(text)
        sections.append((hit.group(1).strip(), str(text)[hit.end():end].strip()))
    return sections


def _render_inverse_text_panel(heading, body):
    """인버스 혼용 텍스트 결과를 제목/설명/수치 행으로 나눈 가독성 패널로 표시."""
    import html as _html

    def esc(val):
        return _html.escape(str(val), quote=True)

    lines = [str(line).strip() for line in str(body).splitlines() if str(line).strip()]
    rows = []
    for line in lines:
        # 분리된 콘솔 표의 구분선은 시각적 노이즈라 숨김.
        if re.fullmatch(r"[=\-─]{20,}", line):
            continue
        # '[해석]', '[주의]'는 레이블이 문장 앞에 오는 주석으로 표시.
        mm = re.match(r"^\[([^\]]{1,20})\]\s*(.+)$", line)
        if mm:
            rows.append(
                '<div class="td-inverse-note-line"><span class="td-inverse-note-tag">'
                + esc(mm.group(1)) + '</span> ' + esc(mm.group(2)) + '</div>'
            )
            continue
        # ':', '：' 로 구분된 신호명/값은 두 칸으로 정돈.
        kv = re.match(r"^([^:：]{1,45})\s*[:：]\s*(.+)$", line)
        if kv:
            rows.append(
                '<div class="td-inverse-info-row">'
                '<div class="td-inverse-info-label">' + esc(kv.group(1).strip()) + '</div>'
                '<div class="td-inverse-info-value">' + esc(kv.group(2).strip()) + '</div>'
                '</div>'
            )
        else:
            rows.append('<div class="td-inverse-prose">' + esc(line) + '</div>')

    title_html = '<div class="td-inverse-text-heading">' + esc(heading) + '</div>' if heading else ''
    body_html = ''.join(rows)
    if not (title_html or body_html):
        return
    compact = ' compact' if not rows else ''
    st.markdown(
        '<section class="td-inverse-text-panel' + compact + '">' + title_html + body_html + '</section>',
        unsafe_allow_html=True,
    )


def _render_inverse_existing_tables_graphs(result):
    """인버스 혼용의 모든 설명 텍스트를 카드화, 기존 표·그래프의 내용과 순서는 유지."""
    if not isinstance(result, tuple) or len(result) < 2:
        render_colab_result(result)
        return
    payload = result[1]
    if not isinstance(payload, dict) or payload.get("colab_events") is None:
        render_colab_result(result)
        return

    st.markdown("""
    <style>
    .td-inverse-text-panel{
      margin:10px 0 16px 0;padding:15px 18px;
      background:#0b1628;border:1px solid #2b3d5e;border-radius:13px;
      color:#f5f7fc;overflow-wrap:anywhere;
    }
    .td-inverse-text-panel.compact{padding:11px 17px;margin-top:14px;margin-bottom:9px;}
    .td-inverse-text-heading{
      font-size:1.04rem;font-weight:800;line-height:1.4;color:#f4f7fd;
      margin:0 0 10px 0;
    }
    .td-inverse-text-panel.compact .td-inverse-text-heading{margin-bottom:0;}
    .td-inverse-info-row{
      display:grid;grid-template-columns:minmax(130px,210px) minmax(0,1fr);
      border-top:1px solid rgba(160,180,210,.13);padding:8px 3px;gap:12px;
    }
    .td-inverse-info-label{font-size:.88rem;font-weight:700;color:#aebed5;}
    .td-inverse-info-value{font-size:.91rem;line-height:1.55;color:#f5f7fc;min-width:0;}
    .td-inverse-prose{font-size:.91rem;line-height:1.6;color:#e2eaf7;padding:4px 3px;}
    .td-inverse-note-line{font-size:.88rem;line-height:1.6;color:#bdcbe0;margin:6px 3px;}
    .td-inverse-note-tag{font-weight:800;color:#9fc9ff;}
    @media (max-width:768px){
      .td-inverse-text-panel{padding:12px 11px;max-width:100%;}
      .td-inverse-text-heading{font-size:.96rem;}
      .td-inverse-info-row{grid-template-columns:1fr;gap:1px;padding:8px 2px;}
      .td-inverse-info-label{font-size:.80rem;}
      .td-inverse-info-value,.td-inverse-prose{font-size:.87rem;}
      .td-inverse-note-line{font-size:.83rem;}
    }
    .colab-table-wrap{overflow-x:auto;margin:4px 0 18px 0}
    table.colab-static-table{border-collapse:collapse;font-size:.88rem;white-space:nowrap;background:transparent}
    table.colab-static-table th,table.colab-static-table td{border:1px solid rgba(128,128,128,.28);
      padding:5px 8px;text-align:right}
    table.colab-static-table th{font-weight:700;background:rgba(128,128,128,.08)}
    </style>
    """, unsafe_allow_html=True)

    for ev in payload.get("colab_events") or []:
        typ = ev.get("type") if isinstance(ev, dict) else None
        if typ == "text":
            t = ev.get("text", "")
            if not str(t).strip():
                continue
            for heading, body in _inverse_console_sections(t):
                if heading:
                    # 확정·예비 포지션 본문은 위의 자세한 두 박스가 대체.
                    if (heading.startswith("이번 달 확정 |")
                            or heading.startswith("다음 달 임시 예비 |")
                            or heading == "다음 달 예비 포지션"):
                        continue
                label = heading or "해석 및 유의사항"
                _render_inverse_text_panel(label, body)
        elif typ == "table":
            _render_static_df(ev.get("data"))
        elif typ == "html":
            h = ev.get("html", "")
            if h:
                st.markdown(f'<div class="colab-table-wrap">{h}</div>', unsafe_allow_html=True)
        elif typ == "figure":
            _render_saved_fig(ev.get("figure"))


def render_us_inverse_mixed(result):
    """인버스 혼용 전략: 미국 월단위 전략과 동일한 확정/임시 상세 박스 + 기존 표/그래프."""
    if not result or not result[0]:
        render_colab_result(result)
        return
    payload = result[1] if len(result) > 1 and isinstance(result[1], dict) else {}
    summary = payload.get("dashboard_inverse_summary", {})
    if not isinstance(summary, dict) or not summary:
        st.info("이전 저장 결과에는 포지션 상세 데이터가 없습니다. 관리자에서 최신 Excel로 다시 계산·저장하면 상세 박스가 표시됩니다.")
        render_colab_result(result)
        return

    confirmed = summary.get("current_allocation")
    preview = summary.get("next_allocation")
    cur_m = summary.get("confirmed_month")
    pre_m = summary.get("preview_month")
    if cur_m is not None:
        try:
            cur_m = pd.Period(cur_m, freq="M") + 1
        except Exception:
            cur_m = None
    if pre_m is not None:
        try:
            pre_m = pd.Period(pre_m, freq="M") + 1
        except Exception:
            pre_m = None

    if isinstance(confirmed, (pd.Series, dict)):
        cur_signal = summary.get("confirmed_signal", {})
        obs = _fmt_signal_date(cur_signal.get("신호일")) if isinstance(cur_signal, dict) else "-"
        _render_inverse_position_box(
            f"{_month_label(cur_m) if cur_m is not None else '이번 달'} 실제 운용 포지션 · 확정",
            f"{obs} 월말 신호로 확정된 이번 달 목표비중 · 월중 매매 없음",
            confirmed, cur_signal, status="confirmed",
        )
    if isinstance(preview, (pd.Series, dict)):
        pre_signal = summary.get("preview_signal", {})
        obs = _fmt_signal_date(pre_signal.get("신호일")) if isinstance(pre_signal, dict) else "-"
        _render_inverse_position_box(
            f"{_month_label(pre_m) if pre_m is not None else '다음 달'} 예상 포지션 · 임시 체크",
            f"{obs} 현재 데이터로 계산한 예비 비중 · 월말 확정 전까지 변경 가능",
            preview, pre_signal, status="preview",
        )
    else:
        st.info("최신 월이 이미 마감된 데이터인 경우 다음 달 월중 임시 신호는 별도로 생성되지 않습니다.")

    if isinstance(confirmed, (pd.Series, dict)) and isinstance(preview, (pd.Series, dict)):
        a = pd.Series(confirmed, dtype=float).reindex(["QQQ","QLD","SOXX","SPMO","PSQ","현금"], fill_value=0)
        b = pd.Series(preview, dtype=float).reindex(a.index, fill_value=0)
        same = bool(np.allclose(a.values, b.values, atol=1e-10))
        current_txt = " / ".join(f"{k} {v:.0%}" for k,v in a.items() if v > 1e-10)
        next_txt = " / ".join(f"{k} {v:.0%}" for k,v in b.items() if v > 1e-10)
        st.markdown("### 현재 포지션 → 다음 달 예상 포지션 해석")
        st.markdown(
            f"현재 데이터 기준 **{next_txt} 유지 예상**" if same
            else f"현재 **{current_txt}** → 다음 달 임시 **{next_txt}**"
        )
        cs = summary.get("confirmed_signal", {})
        ps = summary.get("preview_signal", {})
        if isinstance(cs, dict) and isinstance(ps, dict):
            st.caption(
                f"QQQ 252일 DD {_inverse_pct(cs.get('QQQ_DD252'),1)} → {_inverse_pct(ps.get('QQQ_DD252'),1)} · "
                f"변동성 충격 {_inverse_number(cs.get('변동성배율'))}배 → {_inverse_number(ps.get('변동성배율'))}배 · "
                "임시 신호는 실제 매매 신호가 아닙니다."
            )

    st.markdown("---")
    st.markdown("### 기존 백테스트 표 · 연도별 수익률 · QQQ 비교 그래프")
    _render_inverse_existing_tables_graphs(result)

def run_monthly_rebalance(source, excel_bytes, excel_name, market):
    upload_files = _DashboardUploadFiles(excel_bytes, excel_name)
    if market == "KR":
        summary_append = r"""

# === Dashboard monthly summary (KR) ===
dashboard_monthly_summary = {
    "market": "KR",
    "latest_data_date": pd.Timestamp(dates[-1]),
    "signals": final_v26["Signals"].tail(6).copy(),
}
"""
    else:
        summary_append = r"""

# === Dashboard monthly summary (US) ===
dashboard_monthly_summary = {
    "market": "US",
    "latest_data_date": pd.Timestamp(dates[-1]),
    "signals": signals.tail(6).copy(),
}
"""
    return run_colab_source(
        source + summary_append,
        figure_mode="png",
        extra_ns={"files": upload_files},
        capture_names=["dashboard_monthly_summary"],
    )


def run_kr_monthly_rebalance(excel_bytes, excel_name):
    return run_monthly_rebalance(KR_MONTHLY_REBALANCE_SRC, excel_bytes, excel_name, "KR")


def run_us_monthly_rebalance(excel_bytes, excel_name):
    return run_monthly_rebalance(US_MONTHLY_REBALANCE_SRC, excel_bytes, excel_name, "US")


# 세 분석은 원본 Colab source를 거의 그대로 실행하고 출력 순서까지 저장한다.
def run_ai():
    # AI 하드웨어는 계산에 필요한 전체 코드는 실행하되 GitHub에는 그래프만 저장한다.
    result = run_colab_source(AI_SRC, figure_mode="png")
    try:
        ok, payload, diagnostics, _shown, _figs = result
        events = payload.get("colab_events", []) if isinstance(payload, dict) else []
        figure_events = [
            ev for ev in events
            if isinstance(ev, dict) and ev.get("type") == "figure" and ev.get("figure") is not None
        ]
        compact_payload = {
            "colab_events": figure_events,
            "event_count": len(figure_events),
            "graphs_only": True,
        }
        return ok, compact_payload, (diagnostics if not ok else ""), [], []
    except Exception:
        return result


def run_jp_tw_market():
    # barh 카테고리명/축/범례까지 Colab 그래프 모양 그대로 보존
    return run_colab_source(JP_TW_MARKET_SRC, figure_mode="png")



# ============================================================
# v11.57 미국 ETF 공통 Excel 입력
# - DB 시트: 일자/날짜/DATE + SPY + QQQ + ETF 수정종가
# - 52주 신고가 개선전략 / 미국 ETF RS·Sortino가 같은 파일 구조 사용
# - 이 두 메뉴에서는 Yahoo Finance 호출 없음
# ============================================================
US_ETF_52W_FILE_SRC = 'def run_52w(uploaded_prices):\n    # 미국 업종 ETF 52W + Rotation_B / 야후 분할가격 오류 방어 버전\n    # 수정일: 2026-11-06\n    # 원래 전략 규칙 / MA 민감도 분석 / 기존 출력 모두 유지\n    # 공식 확인: SOXX, ITA 2026-11-05 3:1 주식분할\n    # 위험한 원시 가격은 매수 신호에 반영하지 않도록 검증\n\n    # ============================================================\n    # 미국 업종 ETF MASTER\n    # 52W FIXED + Rotation_B FIXED\n    #\n    # 목적\n    # ① 순수 52주 신고가 전략 (BUG FIX)\n    # ② 52주 신고가 + Weak Regime Rotation_B (BUG FIX)\n    # ③ SPY Buy & Hold\n    #\n    # ------------------------------------------------------------\n    # 공통 52W 전략\n    # - 6개월 SPY 대비 RS Top20\n    # - 종가 > 직전 252거래일 종가 최고치\n    # - 최대 4종목\n    # - 종목당 최대 25%\n    # - Close < 설정된 매도 이동평균(SELL_MA_DAYS) 이면 매도\n    # - 그룹 제한 유지\n    #\n    # ------------------------------------------------------------\n    # Rotation_B\n    #\n    # Weak Regime 판단:\n    # - "순수 52W FIXED 전략"의 최근 20거래일 수익률을\n    #   SPY와 QQQ 두 기준지수에 각각 비교\n    # - SPY 대비 초과수익 <= -1% AND QQQ 대비 초과수익 <= -1%\n    #   두 조건을 동시에 만족할 때만 WEAK_ROTATION\n    # - 둘 중 하나라도 -1%보다 양호하면 NORMAL_52W\n    # - 6개월 RS 및 Rotation_B 후보 계산 기준은 기존처럼 SPY 유지\n    #\n    # WEAK_ROTATION에서 신규매수 후보:\n    # - 5D 수익률이 SPY 5D보다 강함\n    # - 20D RS 순위가 10거래일 전보다 10등 이상 개선\n    # - 당일 종가가 직전 20거래일 종가 최고치 돌파\n    #\n    # 후보 우선순위:\n    # 1) 10일간 RS순위 개선폭 큰 순\n    # 2) 5D SPY 대비 RS 강한 순\n    # 3) 현재 20D RS 순위 좋은 순\n    #\n    # 중요:\n    # - Regime이 바뀌어도 기존 보유종목은 강제매도하지 않음.\n    # - 기존 보유종목은 설정된 매도 이동평균(SELL_MA_DAYS) 이탈 때만 매도.\n    # - Regime은 "빈 슬롯에 무엇을 새로 살지"만 결정.\n    #\n    # ------------------------------------------------------------\n    # ★ BUG FIX\n    #\n    # 과거 문제:\n    # 신규종목을 무조건 25% 추가하면서\n    # 기존 보유 비중 drift 때문에 총 투자비중이 100%를 넘을 수 있었음.\n    #\n    # 이번 버전:\n    # available_cash = 1 - 현재 투자비중\n    # buy_weight = min(25%, available_cash)\n    #\n    # → 52W와 Rotation_B 모두 동일하게 수정\n    # → 총 투자비중은 절대 100% 초과 불가\n    #\n    # ------------------------------------------------------------\n    # 체결 가정\n    # - signal_date 종가에서 신호 확인\n    # - signal_date 종가 체결 가정\n    # - 다음 거래일부터 수익률 반영\n    #\n    # 최신일 신호는 성과에 소급하지 않고\n    # Final_Weights에만 즉시 반영\n    # ============================================================\n\n\n    # ============================================================\n    # 0. 설치 / Import\n    # ============================================================\n\n\n    import time\n    import numpy as np\n    import pandas as pd\n\n    import matplotlib.pyplot as plt\n\n    display = globals().get("display", lambda *args, **kwargs: None)\n\n\n    # ============================================================\n    # 1. 기본 설정\n    # ============================================================\n\n    DOWNLOAD_PERIOD = "3y"\n    DOWNLOAD_INTERVAL = "1d"\n\n    BATCH_SIZE = 10\n    MAX_RETRIES = 3\n    RETRY_WAIT_SECONDS = 4\n    BATCH_WAIT_SECONDS = 2\n\n    BENCHMARK = "SPY"\n    REGIME_BENCHMARK = "QQQ"  # Weak Regime 보조 기준지수\n\n    # 52W 전략\n    RS_LOOKBACK = 126\n    HIGH_LOOKBACK = 252\n    SELL_MA_DAYS = 20  # 기본 실행값. 아래 민감도 테스트에서 20/40/60일선을 모두 비교\n    RS_TOP_N = 20\n\n    MAX_HOLDINGS = 4\n    MAX_WEIGHT_PER_ETF = 0.25\n\n    TRANSACTION_COST = 0.001\n\n    USE_GROUP_LIMIT = True\n\n    # Rotation_B / Regime\n    WEAK_LOOKBACK = 20\n    WEAK_THRESHOLD = -0.01\n\n    ROT_RS_SHORT = 5\n    ROT_RS_MEDIUM = 20\n\n    ROT_RANK_LOOKBACK = 10\n    ROT_RANK_IMPROVE = 10\n\n    ROT_BREAKOUT = 20\n\n    EPS = 1e-10\n\n\n    # ============================================================\n    # 가격 데이터 신뢰성 검증 설정 (2026-11 SOXX / ITA 3:1 split)\n    # ------------------------------------------------------------\n    # 1) Yahoo의 자동 가격 복구(repair=True)를 우선 시도\n    # 2) 분할일 인접한 3배/1/3배 불연속을 명시된 분할 비율로 보정\n    # 3) 그래도 일간 50% 초과 급등락이 있으면 ETF를 매매 대상에서 제외\n    #    (임의로 수익률을 0으로 바꾸거나 비정상 가격으로 매수하지 않음)\n    # ============================================================\n\n    USE_YFINANCE_REPAIR = True\n    KNOWN_FORWARD_SPLITS = {\n        "SOXX": {"effective_date": "2026-11-05", "ratio": 3.0},\n        "ITA": {"effective_date": "2026-11-05", "ratio": 3.0},\n    }\n    SPLIT_SCAN_DAYS_BEFORE = 14\n    SPLIT_SCAN_DAYS_AFTER = 7\n    SPLIT_RATIO_TOLERANCE = (0.65, 1.35)\n    ABNORMAL_DAILY_RETURN_LIMIT = 0.50\n    PRICE_VALIDATION_REPORT_ROWS = 10\n\n    # ============================================================\n    # 2. 미국 업종 ETF 유니버스\n    # ============================================================\n\n    industry_etfs = {\n\n        "SPY": "S&P 500",\n\n        "XLK": "Technology",\n        "XLC": "Communication Services",\n        "XLY": "Consumer Discretionary",\n        "XLP": "Consumer Staples",\n        "XLI": "Industrials",\n        "XLB": "Materials",\n        "XLE": "Energy",\n        "XLF": "Financials",\n        "XLV": "Health Care",\n        "XLU": "Utilities",\n        "XLRE": "Real Estate",\n\n        "SOXX": "Semiconductors",\n        "IGV": "Software",\n        "SKYY": "Cloud Computing",\n        "FDN": "Internet",\n        "BUG" : "Cybersecurity",\n\n        "XOP": "Oil & Gas Exploration",\n        "OIH": "Oil Services",\n        "CRAK": "Oil Refining",\n        "AMLP": "Energy Infrastructure",\n        "URA": "Uranium",\n\n        "KRE": "Regional Banks",\n        "IAI": "Broker Dealers & Exchanges",\n        "KIE": "Insurance",\n        "BIZD": "Business Development Companies",\n\n        "IBB": "Biotechnology",\n        "IHI": "Medical Devices",\n        "IHF": "Health Care Providers",\n        "IHE": "Pharmaceuticals",\n        "ARKG": "Genomic Revolution",\n        "GNOM": "Genomics & Biotechnology",\n\n        "XRT": "Retail",\n        "XHB": "Homebuilders",\n        "PEJ": "Leisure & Entertainment",\n        "PBJ": "Food & Beverage",\n\n        "ITA": "Aerospace & Defense",\n        "IYT": "Transportation",\n        "TOLZ": "Global Infrastructure",\n        "CGW": "Global Water",\n        "AIRR": "US Industrial Renaissance",\n\n        "GDX": "Gold Miners",\n        "SIL": "Silver Miners",\n        "SLX": "Steel",\n        "COPX": "Copper Miners",\n        "REMX": "Rare Earth & Strategic Metals",\n        "MOO": "Agribusiness",\n        "WOOD": "Timber & Forestry",\n\n        "ICLN": "Global Clean Energy",\n        "TAN": "Solar Energy",\n        "FAN": "Wind Energy",\n        "GRID": "Smart Grid",\n\n        "IYZ": "Telecom",\n        "LIT": "Lithium & Battery Tech",\n        "SEA": "Shipping",\n        "CARZ": "Global Auto",\n        "UFO": "Space & Satellite",\n        "ROBO": "Robotics & Automation",\n    }\n\n\n    # ============================================================\n    # 3. 그룹 제한\n    # ============================================================\n\n    GROUP_MAP = {\n\n        "GDX": "Mining",\n        "SIL": "Mining",\n        "COPX": "Mining",\n        "REMX": "Mining",\n\n        "ICLN": "Clean_Energy",\n        "TAN": "Clean_Energy",\n        "FAN": "Clean_Energy",\n        "GRID": "Clean_Energy",\n    }\n\n\n    for ticker in industry_etfs:\n\n        GROUP_MAP.setdefault(\n            ticker,\n            ticker\n        )\n\n\n    all_tickers = list(\n        dict.fromkeys(\n            list(industry_etfs.keys())\n            + [REGIME_BENCHMARK]\n        )\n    )\n\n\n    # ============================================================\n    # 4. 업로드 파일 파일 인식\n    # ============================================================\n\n    def repair_declared_splits(raw_prices):\n        """공식적으로 확인된 분할일 주변의 \'가격 단위 혼재\'만 보정.\n\n        최신(분할 이후) 종가를 1배 가격 기준으로 삼아 이전 날짜를 역방향\n        검사한다. 정상 분할조정 가격이라면 아무 것도 수정하지 않는다.\n        중간 3배 가격 구간만 존재하면 해당 구간만 1/3로 복구한다.\n        """\n        corrected = raw_prices.copy()\n        events = []\n        blocked = {}\n        all_market_date = pd.Timestamp(raw_prices.index.max()).normalize()\n\n        for ticker, rule in KNOWN_FORWARD_SPLITS.items():\n            if ticker not in corrected.columns:\n                continue\n\n            s = pd.to_numeric(corrected[ticker], errors="coerce").dropna()\n            if s.empty:\n                continue\n\n            split_date = pd.Timestamp(rule["effective_date"])\n            ratio = float(rule["ratio"])\n            latest_ticker_date = pd.Timestamp(s.index[-1]).normalize()\n\n            # 분할 이후 시장 데이터는 있지만 해당 ETF의 분할 이후 종가가 없다면\n            # 수동 보정을 강행하지 않고 해당 ETF를 제외한다.\n            if all_market_date >= split_date and latest_ticker_date < split_date:\n                blocked[ticker] = (\n                    f"분할일 {split_date.date()} 이후 유효 종가 없음 "\n                    f"(마지막 종가: {latest_ticker_date.date()})"\n                )\n                continue\n\n            # 분할 이후 종가를 확인할 수 없는 실행에서는 3배 단위가 어느 쪽인지\n            # 확정할 수 없다. 데이터는 그대로 두고 이상급등락 검사에 맡긴다.\n            if latest_ticker_date < split_date:\n                continue\n\n            raw_values = s.to_numpy(dtype=float)\n            dates_this = pd.DatetimeIndex(s.index)\n            factors = np.ones(len(s), dtype=float)\n            applied_factor = 1.0\n            first_day = split_date - pd.Timedelta(days=SPLIT_SCAN_DAYS_BEFORE)\n            last_day = split_date + pd.Timedelta(days=SPLIT_SCAN_DAYS_AFTER)\n\n            # 분할 이후 가격에서 과거로 이동하며, 분할 조정 여부가 바뀐 경계를\n            # 만나면 보정 배율(×3 또는 ÷3)을 변경한다.\n            for i in range(len(s) - 2, -1, -1):\n                prev_raw, next_raw = raw_values[i], raw_values[i + 1]\n                prev_date, next_date = dates_this[i], dates_this[i + 1]\n                previous_factor = applied_factor\n\n                nearby_split = (\n                    first_day <= next_date.normalize() <= last_day\n                    and (next_date - prev_date).days <= 7\n                )\n                if nearby_split and prev_raw > 0 and next_raw > 0:\n                    raw_ratio = prev_raw / next_raw\n                    candidate_divide = raw_ratio / ratio\n                    candidate_multiply = raw_ratio * ratio\n                    lower, upper = SPLIT_RATIO_TOLERANCE\n\n                    if raw_ratio > 2.0 and lower <= candidate_divide <= upper:\n                        # 이전 날짜가 약 3배 높게 기재됨\n                        previous_factor = applied_factor / ratio\n                    elif raw_ratio < 0.5 and lower <= candidate_multiply <= upper:\n                        # 이전 날짜가 약 1/3로 기재됨\n                        previous_factor = applied_factor * ratio\n\n                if not np.isclose(previous_factor, applied_factor):\n                    events.append({\n                        "Ticker": ticker,\n                        "Boundary": str(next_date.date()),\n                        "Prev_Raw": round(float(prev_raw), 4),\n                        "Next_Raw": round(float(next_raw), 4),\n                        "Raw_Ratio": round(float(prev_raw / next_raw), 4),\n                        "Previous_Factor": round(float(previous_factor), 6),\n                        "Next_Factor": round(float(applied_factor), 6),\n                    })\n\n                factors[i] = previous_factor\n                applied_factor = previous_factor\n\n            repaired = s * factors\n            corrected.loc[s.index, ticker] = repaired.to_numpy()\n\n            changed = ~np.isclose(factors, 1.0)\n            if changed.any():\n                change_count = int(changed.sum())\n                print(\n                    f"[분할 보정] {ticker}: {change_count}개 날짜 가격 배율 변경 "\n                    f"(예: {s.index[np.flatnonzero(changed)[-1]].date()})"\n                )\n\n            # 이번 분할 주변에 가격 불연속이 남았다면 매수 판단에 사용하지 않는다.\n            # 50% 기준은 전체 ETF에 대한 후속 검증에서도 동일하게 사용한다.\n            window = repaired.loc[\n                (repaired.index >= first_day) & (repaired.index <= last_day)\n            ]\n            jumps = window.pct_change(fill_method=None).abs() > ABNORMAL_DAILY_RETURN_LIMIT\n            if jumps.any():\n                blocked[ticker] = (\n                    "분할 보정 후에도 분할일 주변에 비정상적 일간 변동 존재: "\n                    + ", ".join(str(x.date()) for x in jumps[jumps].index)\n                )\n\n        return corrected, pd.DataFrame(events), blocked\n\n\n    def audit_all_etf_prices(price_data, preblocked=None):\n        """보정 불가능한 비정상 가격이 있는 ETF는 거래 후보에서 제외.\n\n        일간 절대수익률 50% 초과를 \'잠재적 데이터오류\'로 처리한다.\n        진짜 급등락일 수도 있으므로 가격을 임의 보간하지 않는다.\n        """\n        blocked = dict(preblocked or {})\n        for ticker in price_data.columns:\n            valid = pd.to_numeric(price_data[ticker], errors="coerce").dropna()\n            if valid.empty:\n                blocked[ticker] = "유효 가격 없음"\n                continue\n            if (valid <= 0).any():\n                blocked[ticker] = "0 이하 가격 존재"\n                continue\n            returns = valid.pct_change(fill_method=None)\n            bad = returns[returns.abs() > ABNORMAL_DAILY_RETURN_LIMIT]\n            if not bad.empty:\n                info = ", ".join(\n                    f"{idx.date()} {ret:+.1%}" for idx, ret in bad.iloc[:3].items()\n                )\n                blocked[ticker] = (\n                    f"절대 일간 수익률 {ABNORMAL_DAILY_RETURN_LIMIT:.0%} 초과: {info}"\n                )\n        return blocked\n\n\n    # ============================================================\n    # 5. 파일 인식 실행\n    # ============================================================\n\n    prices = uploaded_prices.copy()\n\n    failed_tickers = [t for t in all_tickers if t not in prices.columns]\n\n    # 최우선: 분할 오류 검증은 ffill / 상대강도 / 신고가 계산 전에 수행\n    raw_prices_before_split_fix = prices.copy()\n    prices, split_repair_log, quarantined_tickers = repair_declared_splits(prices)\n    quarantined_tickers = audit_all_etf_prices(prices, quarantined_tickers)\n\n    print("\\n" + "=" * 90)\n    print("★ 가격 품질 검사 및 분할 조정 결과")\n    print("=" * 90)\n    if not split_repair_log.empty:\n        display(split_repair_log)\n    else:\n        print("공식 분할일 부근에서 추가 보정이 필요한 3배 가격 불연속 없음")\n\n    for diagnostic_ticker in ("SOXX", "ITA"):\n        if diagnostic_ticker in prices.columns:\n            diagnostic_window = pd.DataFrame({\n                "File_Original": raw_prices_before_split_fix[diagnostic_ticker],\n                "Verified_Close": prices[diagnostic_ticker],\n            }).loc["2026-10-28":"2026-11-06"].dropna(how="all")\n            if not diagnostic_window.empty:\n                print(f"\\n[{diagnostic_ticker}] 분할 전후 가격 확인:")\n                display(diagnostic_window.round(4))\n\n    if quarantined_tickers:\n        print("\\n[주의] 데이터 신뢰성 검증 실패 → 매수/매도 대상에서 제외:")\n        for ticker, reason in sorted(quarantined_tickers.items()):\n            print(f"  {ticker}: {reason}")\n\n    # SPY, QQQ가 비정상이면 상대강도 / Regime / 성과 모두 신뢰할 수 없음\n    for benchmark_ticker in (BENCHMARK, REGIME_BENCHMARK):\n        if benchmark_ticker in quarantined_tickers:\n            raise RuntimeError(\n                f"기준지수 {benchmark_ticker} 가격 오류: "\n                + quarantined_tickers[benchmark_ticker]\n            )\n\n\n    if (\n        BENCHMARK\n        not in prices.columns\n    ):\n\n        raise ValueError(\n            "SPY 파일 인식 실패"\n        )\n\n    if (\n        REGIME_BENCHMARK\n        not in prices.columns\n    ):\n\n        raise ValueError(\n            "QQQ 파일 인식 실패"\n        )\n\n\n    dates = (\n\n        prices[\n            BENCHMARK\n        ]\n\n        .dropna()\n\n        .index\n    )\n\n\n    prices = (\n\n        prices\n\n        .reindex(\n            dates\n        )\n\n        .ffill(\n            limit=3\n        )\n    )\n\n\n    sector_cols = [\n\n        ticker\n\n        for ticker\n        in industry_etfs\n\n        if (\n\n            ticker\n            != BENCHMARK\n\n            and\n\n            ticker not in quarantined_tickers\n\n            and\n\n            ticker\n            in prices.columns\n\n            and\n\n            prices[\n                ticker\n            ].notna().sum()\n            >= HIGH_LOOKBACK + 5\n        )\n    ]\n\n\n    print(\n        "\\n"\n        + "=" * 90\n    )\n\n    print(\n        "파일 인식 결과"\n    )\n\n    print(\n        "=" * 90\n    )\n\n\n    print(\n\n        f"데이터 기간: "\n        f"{dates.min().date()} "\n        f"~ "\n        f"{dates.max().date()}"\n    )\n\n\n    print(\n\n        f"사용 업종 ETF 수: "\n        f"{len(sector_cols)}"\n    )\n\n\n    if failed_tickers:\n\n        print(\n            "파일 인식 실패:",\n            failed_tickers\n        )\n\n    print("가격검증 제외 ETF 수:", len(quarantined_tickers))\n    if not sector_cols:\n        raise RuntimeError("가격검증 통과 업종 ETF가 없습니다.")\n\n\n    # ============================================================\n    # 6. 공통 지표\n    # ============================================================\n\n    sector_prices = prices[\n        sector_cols\n    ]\n\n\n    spy = prices[\n        BENCHMARK\n    ]\n\n    qqq = prices[\n        REGIME_BENCHMARK\n    ]\n\n\n    sector_returns = (\n\n        sector_prices\n\n        .pct_change(\n            fill_method=None\n        )\n    )\n\n\n    spy_returns = (\n\n        spy\n\n        .pct_change(\n            fill_method=None\n        )\n    )\n\n\n    # ------------------------------------------------------------\n    # 6-1. 6개월 SPY 대비 RS\n    # ------------------------------------------------------------\n\n    relative_ratio = (\n\n        sector_prices\n\n        .div(\n            spy,\n            axis=0\n        )\n    )\n\n\n    relative_momentum = (\n\n        relative_ratio\n\n        / relative_ratio.shift(\n            RS_LOOKBACK\n        )\n\n        - 1\n    )\n\n\n    # ------------------------------------------------------------\n    # 6-2. 52주 신고가\n    # 오늘 제외, 직전 252거래일 종가 최고치\n    # ------------------------------------------------------------\n\n    previous_52w_high = (\n\n        sector_prices\n\n        .shift(1)\n\n        .rolling(\n            HIGH_LOOKBACK,\n            min_periods=HIGH_LOOKBACK\n        )\n\n        .max()\n    )\n\n\n    breakout_signal = (\n\n        sector_prices\n\n        > previous_52w_high\n    )\n\n\n    # ------------------------------------------------------------\n    # 6-3. 매도 이동평균 (SELL_MA_DAYS)\n    # ------------------------------------------------------------\n\n    sell_ma = (\n\n        sector_prices\n\n        .rolling(\n            SELL_MA_DAYS,\n            min_periods=SELL_MA_DAYS\n        )\n\n        .mean()\n    )\n\n\n    below_sell_ma = (\n\n        sector_prices\n\n        < sell_ma\n    )\n\n\n    # ============================================================\n    # 7. Rotation_B 지표\n    # ============================================================\n\n    # ------------------------------------------------------------\n    # 7-1. 5D SPY 대비 RS\n    # ------------------------------------------------------------\n\n    rot_ret_5d = (\n\n        sector_prices\n\n        / sector_prices.shift(\n            ROT_RS_SHORT\n        )\n\n        - 1\n    )\n\n\n    rot_spy_ret_5d = (\n\n        spy\n\n        / spy.shift(\n            ROT_RS_SHORT\n        )\n\n        - 1\n    )\n\n\n    rot_rs_5d = (\n\n        rot_ret_5d\n\n        .sub(\n            rot_spy_ret_5d,\n            axis=0\n        )\n    )\n\n\n    # ------------------------------------------------------------\n    # 7-2. 20D SPY 대비 RS\n    # ------------------------------------------------------------\n\n    rot_ret_20d = (\n\n        sector_prices\n\n        / sector_prices.shift(\n            ROT_RS_MEDIUM\n        )\n\n        - 1\n    )\n\n\n    rot_spy_ret_20d = (\n\n        spy\n\n        / spy.shift(\n            ROT_RS_MEDIUM\n        )\n\n        - 1\n    )\n\n\n    rot_rs_20d = (\n\n        rot_ret_20d\n\n        .sub(\n            rot_spy_ret_20d,\n            axis=0\n        )\n    )\n\n\n    # 현재 20D RS 순위\n    rot_rs20_rank = (\n\n        rot_rs_20d\n\n        .rank(\n            axis=1,\n            ascending=False,\n            method="min"\n        )\n    )\n\n\n    # 10거래일 전 순위 - 현재 순위\n    # 양수일수록 순위가 개선됨\n    rot_rank_improve_10d = (\n\n        rot_rs20_rank.shift(\n            ROT_RANK_LOOKBACK\n        )\n\n        - rot_rs20_rank\n    )\n\n\n    # ------------------------------------------------------------\n    # 7-3. 직전 20거래일 종가 최고치\n    # ------------------------------------------------------------\n\n    rot_prev_high_20 = (\n\n        sector_prices\n\n        .shift(1)\n\n        .rolling(\n            ROT_BREAKOUT,\n            min_periods=ROT_BREAKOUT\n        )\n\n        .max()\n    )\n\n\n    rot_breakout_20 = (\n\n        sector_prices\n\n        > rot_prev_high_20\n    )\n\n\n    # ------------------------------------------------------------\n    # 7-4. Rotation_B 최종 신호\n    # ------------------------------------------------------------\n\n    rotation_b_signal = (\n\n        (\n            rot_rs_5d\n            > 0\n        )\n\n        &\n\n        (\n            rot_rank_improve_10d\n            >= ROT_RANK_IMPROVE\n        )\n\n        &\n\n        rot_breakout_20\n    )\n\n\n    # ============================================================\n    # 8. 공통 안전 함수\n    # ============================================================\n\n    def check_exposure(\n        weights,\n        date,\n        label\n    ):\n\n\n        exposure = float(\n            weights.sum()\n        )\n\n\n        if (\n            exposure\n            > 1.0 + 1e-8\n        ):\n\n            raise RuntimeError(\n\n                f"[{label}] "\n                f"투자비중 100% 초과 | "\n                f"{pd.Timestamp(date).date()} | "\n                f"{exposure:.4%}"\n            )\n\n\n        return exposure\n\n\n    def get_available_cash(\n        weights\n    ):\n\n\n        return max(\n\n            0.0,\n\n            1.0\n\n            - float(\n                weights.sum()\n            )\n        )\n\n\n    # ============================================================\n    # 9. 순수 52W FIXED 백테스트\n    #\n    # 이 Equity가 Rotation_B의 Weak Regime 기준이 됨.\n    # ============================================================\n\n    def run_52w_fixed():\n\n\n        equity = pd.Series(\n            1.0,\n            index=dates,\n            dtype=float\n        )\n\n\n        weights = pd.Series(\n            0.0,\n            index=sector_cols,\n            dtype=float\n        )\n\n\n        turnover_series = pd.Series(\n            0.0,\n            index=dates,\n            dtype=float\n        )\n\n\n        trade_rows = []\n\n        daily_rows = []\n\n\n        first_signal_position = max(\n\n            RS_LOOKBACK,\n\n            HIGH_LOOKBACK,\n\n            SELL_MA_DAYS\n        )\n\n\n        for i in range(\n            1,\n            len(dates)\n        ):\n\n\n            date = dates[i]\n\n            signal_date = dates[\n                i - 1\n            ]\n\n\n            previous_equity = (\n                equity.iloc[\n                    i - 1\n                ]\n            )\n\n\n            if (\n                i - 1\n                >= first_signal_position\n            ):\n\n\n                old_weights = (\n                    weights.copy()\n                )\n\n\n                # ========================================================\n                # SELL\n                # ========================================================\n\n                holdings = (\n\n                    weights[\n                        weights > EPS\n                    ]\n\n                    .index\n\n                    .tolist()\n                )\n\n\n                sell_tickers = [\n\n                    ticker\n\n                    for ticker\n                    in holdings\n\n                    if bool(\n\n                        below_sell_ma.loc[\n                            signal_date,\n                            ticker\n                        ]\n                    )\n                ]\n\n\n                for ticker in sell_tickers:\n\n\n                    old_weight = float(\n                        weights.loc[\n                            ticker\n                        ]\n                    )\n\n\n                    weights.loc[\n                        ticker\n                    ] = 0.0\n\n\n                    trade_rows.append({\n\n                        "Signal_Date":\n                            signal_date,\n\n                        "Execution_Date":\n                            date,\n\n                        "Ticker":\n                            ticker,\n\n                        "Industry":\n                            industry_etfs.get(\n                                ticker,\n                                ""\n                            ),\n\n                        "Strategy":\n                            "52W",\n\n                        "Action":\n                            "SELL",\n\n                        "Reason":\n                            f"Close below MA{SELL_MA_DAYS}",\n\n                        "Trade_Weight":\n                            -old_weight,\n\n                        "RS_Rank":\n                            np.nan,\n                    })\n\n\n                remaining = (\n\n                    weights[\n                        weights > EPS\n                    ]\n\n                    .index\n\n                    .tolist()\n                )\n\n\n                # ========================================================\n                # RS Top20\n                # ========================================================\n\n                rs_today = (\n\n                    relative_momentum\n\n                    .loc[\n                        signal_date\n                    ]\n\n                    .dropna()\n\n                    .sort_values(\n                        ascending=False\n                    )\n                )\n\n\n                rs_top = (\n\n                    rs_today\n\n                    .head(\n                        RS_TOP_N\n                    )\n                )\n\n\n                rank_map = {\n\n                    ticker:\n                        rank\n\n                    for rank, ticker\n\n                    in enumerate(\n                        rs_today.index,\n                        start=1\n                    )\n                }\n\n\n                candidates = [\n\n                    ticker\n\n                    for ticker\n                    in rs_top.index\n\n                    if (\n\n                        ticker\n                        not in remaining\n\n                        and\n\n                        ticker\n                        not in sell_tickers\n\n                        and\n\n                        bool(\n\n                            breakout_signal.loc[\n                                signal_date,\n                                ticker\n                            ]\n                        )\n                    )\n                ]\n\n\n                candidates = sorted(\n\n                    candidates,\n\n                    key=lambda ticker:\n\n                        rank_map.get(\n                            ticker,\n                            999\n                        )\n                )\n\n\n                used_groups = {\n\n                    GROUP_MAP[\n                        ticker\n                    ]\n\n                    for ticker\n                    in remaining\n                }\n\n\n                available_slots = max(\n\n                    0,\n\n                    MAX_HOLDINGS\n\n                    - len(\n                        remaining\n                    )\n                )\n\n\n                buys = []\n\n\n                for ticker in candidates:\n\n\n                    if (\n                        len(\n                            buys\n                        )\n                        >= available_slots\n                    ):\n\n                        break\n\n\n                    group = (\n                        GROUP_MAP[\n                            ticker\n                        ]\n                    )\n\n\n                    if (\n\n                        USE_GROUP_LIMIT\n\n                        and\n\n                        group\n                        in used_groups\n                    ):\n\n                        continue\n\n\n                    # ====================================================\n                    # ★ BUG FIX\n                    # 남은 현금까지만 매수\n                    # ====================================================\n\n                    available_cash = (\n                        get_available_cash(\n                            weights\n                        )\n                    )\n\n\n                    buy_weight = min(\n\n                        MAX_WEIGHT_PER_ETF,\n\n                        available_cash\n                    )\n\n\n                    if (\n                        buy_weight\n                        <= EPS\n                    ):\n\n                        break\n\n\n                    weights.loc[\n                        ticker\n                    ] = buy_weight\n\n\n                    buys.append(\n                        ticker\n                    )\n\n\n                    used_groups.add(\n                        group\n                    )\n\n\n                    trade_rows.append({\n\n                        "Signal_Date":\n                            signal_date,\n\n                        "Execution_Date":\n                            date,\n\n                        "Ticker":\n                            ticker,\n\n                        "Industry":\n                            industry_etfs.get(\n                                ticker,\n                                ""\n                            ),\n\n                        "Strategy":\n                            "52W",\n\n                        "Action":\n                            "BUY",\n\n                        "Reason":\n                            "RS Top20 + 52W breakout",\n\n                        "Trade_Weight":\n                            buy_weight,\n\n                        "RS_Rank":\n                            rank_map.get(\n                                ticker,\n                                np.nan\n                            ),\n                    })\n\n\n                check_exposure(\n                    weights,\n                    signal_date,\n                    "52W FIXED after signal"\n                )\n\n\n                # ========================================================\n                # 거래비용\n                # ========================================================\n\n                turnover = (\n\n                    weights\n\n                    - old_weights\n\n                ).abs().sum()\n\n\n                if (\n                    turnover\n                    > 0\n                ):\n\n\n                    previous_equity *= max(\n\n                        0.0,\n\n                        1.0\n\n                        - TRANSACTION_COST\n                        * turnover\n                    )\n\n\n                    turnover_series.loc[\n                        date\n                    ] = turnover\n\n\n            # ============================================================\n            # 오늘 수익률\n            # ============================================================\n\n            day_returns = (\n\n                sector_returns\n\n                .loc[\n                    date\n                ]\n\n                .reindex(\n                    sector_cols\n                )\n\n                .fillna(\n                    0.0\n                )\n            )\n\n\n            exposure = (\n                check_exposure(\n                    weights,\n                    date,\n                    "52W FIXED before return"\n                )\n            )\n\n\n            cash_weight = max(\n\n                0.0,\n\n                1.0\n\n                - exposure\n            )\n\n\n            portfolio_multiple = (\n\n                cash_weight\n\n                +\n\n                (\n                    weights\n\n                    * (\n                        1\n                        + day_returns\n                    )\n\n                ).sum()\n            )\n\n\n            equity.loc[\n                date\n            ] = (\n\n                previous_equity\n\n                * portfolio_multiple\n            )\n\n\n            # ============================================================\n            # 비중 Drift\n            # ============================================================\n\n            if (\n                portfolio_multiple\n                > 0\n            ):\n\n\n                weights = (\n\n                    weights\n\n                    * (\n                        1\n                        + day_returns\n                    )\n\n                    / portfolio_multiple\n                )\n\n\n            check_exposure(\n                weights,\n                date,\n                "52W FIXED after drift"\n            )\n\n\n            held = (\n\n                weights[\n                    weights > EPS\n                ]\n\n                .sort_values(\n                    ascending=False\n                )\n            )\n\n\n            daily_rows.append({\n\n                "Date":\n                    date,\n\n                "Regime":\n                    "52W",\n\n                "Holding_Count":\n                    len(held),\n\n                "Invested_Exposure":\n                    float(\n                        held.sum()\n                    ),\n\n                "Cash_Exposure":\n                    max(\n                        0.0,\n                        1.0\n                        - float(\n                            held.sum()\n                        )\n                    ),\n\n                "Holdings":\n                    " | ".join(\n\n                        f"{t}:{w:.1%}"\n\n                        for t, w\n                        in held.items()\n                    ),\n            })\n\n\n        # ------------------------------------------------------------\n        # 최신일 신호를 Final_Weights에만 즉시 반영\n        # 과거 Equity에는 소급하지 않음\n        # ------------------------------------------------------------\n\n        live_date = dates[-1]\n\n        live_weights = (\n            weights.copy()\n        )\n\n\n        live_rows = []\n\n\n        # 최신 SELL\n        live_holdings = (\n\n            live_weights[\n                live_weights > EPS\n            ]\n\n            .index\n\n            .tolist()\n        )\n\n\n        live_sells = [\n\n            ticker\n\n            for ticker\n            in live_holdings\n\n            if bool(\n\n                below_sell_ma.loc[\n                    live_date,\n                    ticker\n                ]\n            )\n        ]\n\n\n        for ticker in live_sells:\n\n\n            old_weight = float(\n                live_weights.loc[\n                    ticker\n                ]\n            )\n\n\n            live_weights.loc[\n                ticker\n            ] = 0.0\n\n\n            live_rows.append({\n\n                "Signal_Date":\n                    live_date,\n\n                "Execution_Date":\n                    live_date,\n\n                "Ticker":\n                    ticker,\n\n                "Industry":\n                    industry_etfs.get(\n                        ticker,\n                        ""\n                    ),\n\n                "Strategy":\n                    "52W",\n\n                "Action":\n                    "SELL",\n\n                "Reason":\n                    f"Close below MA{SELL_MA_DAYS} (latest/live)",\n\n                "Trade_Weight":\n                    -old_weight,\n\n                "RS_Rank":\n                    np.nan,\n            })\n\n\n        remaining = (\n\n            live_weights[\n                live_weights > EPS\n            ]\n\n            .index\n\n            .tolist()\n        )\n\n\n        rs_today = (\n\n            relative_momentum\n\n            .loc[\n                live_date\n            ]\n\n            .dropna()\n\n            .sort_values(\n                ascending=False\n            )\n        )\n\n\n        rs_top = (\n\n            rs_today\n\n            .head(\n                RS_TOP_N\n            )\n        )\n\n\n        rank_map = {\n\n            ticker:\n                rank\n\n            for rank, ticker\n\n            in enumerate(\n                rs_today.index,\n                start=1\n            )\n        }\n\n\n        candidates = [\n\n            ticker\n\n            for ticker\n            in rs_top.index\n\n            if (\n\n                ticker\n                not in remaining\n\n                and\n\n                ticker\n                not in live_sells\n\n                and\n\n                bool(\n\n                    breakout_signal.loc[\n                        live_date,\n                        ticker\n                    ]\n                )\n            )\n        ]\n\n\n        candidates = sorted(\n\n            candidates,\n\n            key=lambda ticker:\n\n                rank_map.get(\n                    ticker,\n                    999\n                )\n        )\n\n\n        used_groups = {\n\n            GROUP_MAP[\n                ticker\n            ]\n\n            for ticker\n            in remaining\n        }\n\n\n        slots = max(\n\n            0,\n\n            MAX_HOLDINGS\n\n            - len(\n                remaining\n            )\n        )\n\n\n        live_buys = []\n\n\n        for ticker in candidates:\n\n\n            if (\n                len(\n                    live_buys\n                )\n                >= slots\n            ):\n\n                break\n\n\n            group = (\n                GROUP_MAP[\n                    ticker\n                ]\n            )\n\n\n            if (\n\n                USE_GROUP_LIMIT\n\n                and\n\n                group\n                in used_groups\n            ):\n\n                continue\n\n\n            available_cash = (\n                get_available_cash(\n                    live_weights\n                )\n            )\n\n\n            buy_weight = min(\n\n                MAX_WEIGHT_PER_ETF,\n\n                available_cash\n            )\n\n\n            if (\n                buy_weight\n                <= EPS\n            ):\n\n                break\n\n\n            live_weights.loc[\n                ticker\n            ] = buy_weight\n\n\n            live_buys.append(\n                ticker\n            )\n\n\n            used_groups.add(\n                group\n            )\n\n\n            live_rows.append({\n\n                "Signal_Date":\n                    live_date,\n\n                "Execution_Date":\n                    live_date,\n\n                "Ticker":\n                    ticker,\n\n                "Industry":\n                    industry_etfs.get(\n                        ticker,\n                        ""\n                    ),\n\n                "Strategy":\n                    "52W",\n\n                "Action":\n                    "BUY",\n\n                "Reason":\n                    "RS Top20 + 52W breakout (latest/live)",\n\n                "Trade_Weight":\n                    buy_weight,\n\n                "RS_Rank":\n                    rank_map.get(\n                        ticker,\n                        np.nan\n                    ),\n            })\n\n\n        check_exposure(\n            live_weights,\n            live_date,\n            "52W FIXED live"\n        )\n\n\n        all_trades = pd.DataFrame(\n            trade_rows\n            + live_rows\n        )\n\n\n        return {\n\n            "Equity":\n                equity,\n\n            "Trades":\n                all_trades,\n\n            "Turnover":\n                turnover_series,\n\n            "Daily_Holdings":\n                pd.DataFrame(\n                    daily_rows\n                ).set_index(\n                    "Date"\n                ),\n\n            "Final_Weights":\n                live_weights.copy(),\n\n            "Live_Date":\n                live_date,\n\n            "Live_SELL":\n                live_sells,\n\n            "Live_BUY":\n                live_buys,\n        }\n\n\n    # ============================================================\n    # 10. 순수 52W FIXED 실행\n    # ============================================================\n\n    baseline_result = (\n        run_52w_fixed()\n    )\n\n\n    baseline_equity = (\n        baseline_result[\n            "Equity"\n        ]\n    )\n\n\n    # ============================================================\n    # 11. Weak Regime 계산\n    #\n    # 기준은 반드시 "버그 수정된 52W FIXED" Equity\n    # SPY와 QQQ 대비 최근 20거래일 초과수익이 모두 -1% 이하일 때만\n    # WEAK_ROTATION으로 전환한다.\n    # ============================================================\n\n    baseline_20d = (\n\n        baseline_equity\n\n        / baseline_equity.shift(\n            WEAK_LOOKBACK\n        )\n\n        - 1\n    )\n\n\n    spy_20d = (\n\n        spy\n\n        / spy.shift(\n            WEAK_LOOKBACK\n        )\n\n        - 1\n    )\n\n\n    qqq_20d = (\n\n        qqq\n\n        / qqq.shift(\n            WEAK_LOOKBACK\n        )\n\n        - 1\n    )\n\n\n    baseline_excess_20d_spy = (\n\n        baseline_20d\n\n        - spy_20d\n    )\n\n\n    baseline_excess_20d_qqq = (\n\n        baseline_20d\n\n        - qqq_20d\n    )\n\n\n    # 호환용 별칭: 기존 출력/분석에서 SPY 초과수익을 가리킴\n    baseline_excess_20d = baseline_excess_20d_spy\n\n\n    weak_regime = (\n\n        (baseline_excess_20d_spy <= WEAK_THRESHOLD)\n\n        &\n\n        (baseline_excess_20d_qqq <= WEAK_THRESHOLD)\n    )\n\n\n    # ============================================================\n    # 12. Rotation_B 후보 정렬\n    # ============================================================\n\n    def sort_rotation_candidates(\n        signal_date,\n        candidates\n    ):\n\n\n        def key(ticker):\n\n\n            improve = (\n                rot_rank_improve_10d.loc[\n                    signal_date,\n                    ticker\n                ]\n            )\n\n\n            rs5 = (\n                rot_rs_5d.loc[\n                    signal_date,\n                    ticker\n                ]\n            )\n\n\n            rank_now = (\n                rot_rs20_rank.loc[\n                    signal_date,\n                    ticker\n                ]\n            )\n\n\n            improve = (\n\n                float(\n                    improve\n                )\n\n                if pd.notna(\n                    improve\n                )\n\n                else -999.0\n            )\n\n\n            rs5 = (\n\n                float(\n                    rs5\n                )\n\n                if pd.notna(\n                    rs5\n                )\n\n                else -999.0\n            )\n\n\n            rank_now = (\n\n                float(\n                    rank_now\n                )\n\n                if pd.notna(\n                    rank_now\n                )\n\n                else 999.0\n            )\n\n\n            return (\n\n                -improve,\n\n                -rs5,\n\n                rank_now\n            )\n\n\n        return sorted(\n            candidates,\n            key=key\n        )\n\n\n    # ============================================================\n    # 13. Regime / 신규매수 후보 함수\n    # ============================================================\n\n    def get_regime(\n        signal_date\n    ):\n\n\n        excess_spy = (\n\n            baseline_excess_20d_spy.loc[\n                signal_date\n            ]\n        )\n\n\n        excess_qqq = (\n\n            baseline_excess_20d_qqq.loc[\n                signal_date\n            ]\n        )\n\n\n        is_weak = bool(\n\n            pd.notna(\n                excess_spy\n            )\n\n            and\n\n            pd.notna(\n                excess_qqq\n            )\n\n            and\n\n            excess_spy\n            <= WEAK_THRESHOLD\n\n            and\n\n            excess_qqq\n            <= WEAK_THRESHOLD\n        )\n\n\n        regime_name = (\n\n            "WEAK_ROTATION"\n\n            if is_weak\n\n            else "NORMAL_52W"\n        )\n\n\n        # 세 번째 반환값은 기존 코드 호환을 위해 SPY 초과수익 유지\n        return (\n            is_weak,\n            regime_name,\n            excess_spy\n        )\n\n\n    def get_final_candidates(\n        signal_date,\n        remaining,\n        sold_today=None\n    ):\n\n\n        sold_today = set(\n            sold_today\n            or []\n        )\n\n\n        is_weak, regime_name, excess = (\n            get_regime(\n                signal_date\n            )\n        )\n\n\n        # ========================================================\n        # NORMAL = 52W\n        # ========================================================\n\n        if (\n            not is_weak\n        ):\n\n\n            rs_today = (\n\n                relative_momentum\n\n                .loc[\n                    signal_date\n                ]\n\n                .dropna()\n\n                .sort_values(\n                    ascending=False\n                )\n            )\n\n\n            rs_top = (\n\n                rs_today\n\n                .head(\n                    RS_TOP_N\n                )\n            )\n\n\n            rank_map = {\n\n                ticker:\n                    rank\n\n                for rank, ticker\n\n                in enumerate(\n                    rs_today.index,\n                    start=1\n                )\n            }\n\n\n            candidates = [\n\n                ticker\n\n                for ticker\n                in rs_top.index\n\n                if (\n\n                    ticker\n                    not in remaining\n\n                    and\n\n                    ticker\n                    not in sold_today\n\n                    and\n\n                    bool(\n\n                        breakout_signal.loc[\n                            signal_date,\n                            ticker\n                        ]\n                    )\n                )\n            ]\n\n\n            candidates = sorted(\n\n                candidates,\n\n                key=lambda ticker:\n\n                    rank_map.get(\n                        ticker,\n                        999\n                    )\n            )\n\n\n            origin = (\n                "52W"\n            )\n\n\n        # ========================================================\n        # WEAK = Rotation_B\n        # ========================================================\n\n        else:\n\n\n            candidates = [\n\n                ticker\n\n                for ticker\n                in sector_cols\n\n                if (\n\n                    ticker\n                    not in remaining\n\n                    and\n\n                    ticker\n                    not in sold_today\n\n                    and\n\n                    bool(\n\n                        rotation_b_signal.loc[\n                            signal_date,\n                            ticker\n                        ]\n                    )\n                )\n            ]\n\n\n            candidates = (\n                sort_rotation_candidates(\n                    signal_date,\n                    candidates\n                )\n            )\n\n\n            origin = (\n                "ROTATION_B"\n            )\n\n\n        return (\n\n            candidates,\n\n            origin,\n\n            regime_name,\n\n            excess\n        )\n\n\n    # ============================================================\n    # 14. 한 날짜 신호 적용\n    #\n    # 52W / Rotation_B 동일하게 BUG FIX 적용\n    # ============================================================\n\n    def apply_final_signal(\n        signal_date,\n        weights,\n        origins,\n        execution_date,\n        record_trades=True\n    ):\n\n\n        target = (\n            weights.copy()\n        )\n\n\n        origins = (\n            origins.copy()\n        )\n\n\n        rows = []\n\n\n        # ========================================================\n        # 14-1. SELL\n        # Regime과 무관하게 설정된 매도 이동평균 이탈\n        # ========================================================\n\n        holdings = (\n\n            target[\n                target > EPS\n            ]\n\n            .index\n\n            .tolist()\n        )\n\n\n        sell_tickers = [\n\n            ticker\n\n            for ticker\n            in holdings\n\n            if (\n\n                pd.notna(\n\n                    sell_ma.loc[\n                        signal_date,\n                        ticker\n                    ]\n                )\n\n                and\n\n                sector_prices.loc[\n                    signal_date,\n                    ticker\n                ]\n\n                <\n\n                sell_ma.loc[\n                    signal_date,\n                    ticker\n                ]\n            )\n        ]\n\n\n        for ticker in sell_tickers:\n\n\n            old_origin = (\n                origins.pop(\n                    ticker,\n                    ""\n                )\n            )\n\n\n            old_weight = float(\n                target.loc[\n                    ticker\n                ]\n            )\n\n\n            target.loc[\n                ticker\n            ] = 0.0\n\n\n            if record_trades:\n\n\n                rows.append({\n\n                    "Signal_Date":\n                        signal_date,\n\n                    "Execution_Date":\n                        execution_date,\n\n                    "Ticker":\n                        ticker,\n\n                    "Industry":\n                        industry_etfs.get(\n                            ticker,\n                            ""\n                        ),\n\n                    "Strategy":\n                        old_origin,\n\n                    "Action":\n                        "SELL",\n\n                    "Reason":\n                        f"Close below MA{SELL_MA_DAYS}",\n\n                    "Trade_Weight":\n                        -old_weight,\n\n                    "Regime":\n                        None,\n                })\n\n\n        remaining = (\n\n            target[\n                target > EPS\n            ]\n\n            .index\n\n            .tolist()\n        )\n\n\n        slots = max(\n\n            0,\n\n            MAX_HOLDINGS\n\n            - len(\n                remaining\n            )\n        )\n\n\n        # ========================================================\n        # 14-2. Regime에 따른 신규매수 후보\n        # ========================================================\n\n        (\n            candidates,\n            origin,\n            regime_name,\n            excess\n        ) = get_final_candidates(\n\n            signal_date,\n            remaining,\n            sell_tickers\n        )\n\n\n        used_groups = {\n\n            GROUP_MAP[\n                ticker\n            ]\n\n            for ticker\n            in remaining\n        }\n\n\n        buys = []\n\n\n        for ticker in candidates:\n\n\n            if (\n                len(\n                    buys\n                )\n                >= slots\n            ):\n\n                break\n\n\n            group = (\n                GROUP_MAP[\n                    ticker\n                ]\n            )\n\n\n            if (\n\n                USE_GROUP_LIMIT\n\n                and\n\n                group\n                in used_groups\n            ):\n\n                continue\n\n\n            # ====================================================\n            # ★ BUG FIX\n            # 52W든 Rotation_B든 무조건 남은 현금까지만 매수\n            # ====================================================\n\n            available_cash = (\n                get_available_cash(\n                    target\n                )\n            )\n\n\n            buy_weight = min(\n\n                MAX_WEIGHT_PER_ETF,\n\n                available_cash\n            )\n\n\n            if (\n                buy_weight\n                <= EPS\n            ):\n\n                break\n\n\n            target.loc[\n                ticker\n            ] = buy_weight\n\n\n            origins[\n                ticker\n            ] = origin\n\n\n            buys.append(\n                ticker\n            )\n\n\n            used_groups.add(\n                group\n            )\n\n\n            if record_trades:\n\n\n                rows.append({\n\n                    "Signal_Date":\n                        signal_date,\n\n                    "Execution_Date":\n                        execution_date,\n\n                    "Ticker":\n                        ticker,\n\n                    "Industry":\n                        industry_etfs.get(\n                            ticker,\n                            ""\n                        ),\n\n                    "Strategy":\n                        origin,\n\n                    "Action":\n                        "BUY",\n\n                    "Reason":\n\n                        (\n                            "RS Top20 + 52W breakout"\n\n                            if origin\n                            == "52W"\n\n                            else\n                            (\n                                "20D breakout + "\n                                "RS5>SPY + "\n                                "RS rank improve 10D >=10"\n                            )\n                        ),\n\n                    "Trade_Weight":\n                        buy_weight,\n\n                    "Regime":\n                        regime_name,\n                })\n\n\n        check_exposure(\n            target,\n            signal_date,\n            "FINAL after signal"\n        )\n\n\n        return (\n\n            target,\n\n            origins,\n\n            rows,\n\n            sell_tickers,\n\n            buys,\n\n            regime_name,\n\n            excess,\n\n            origin\n        )\n\n\n    # ============================================================\n    # 15. FINAL 52W + Rotation_B FIXED 백테스트\n    # ============================================================\n\n    def run_final_rotation_fixed():\n\n\n        equity = pd.Series(\n            1.0,\n            index=dates,\n            dtype=float\n        )\n\n\n        weights = pd.Series(\n            0.0,\n            index=sector_cols,\n            dtype=float\n        )\n\n\n        turnover_series = pd.Series(\n            0.0,\n            index=dates,\n            dtype=float\n        )\n\n\n        origins = {}\n\n\n        trade_rows = []\n\n        daily_rows = []\n\n\n        first_signal_position = max(\n\n            HIGH_LOOKBACK,\n\n            RS_LOOKBACK,\n\n            SELL_MA_DAYS,\n\n            WEAK_LOOKBACK,\n\n            ROT_RS_MEDIUM\n            + ROT_RANK_LOOKBACK,\n\n            ROT_BREAKOUT\n        )\n\n\n        for i in range(\n            1,\n            len(dates)\n        ):\n\n\n            date = dates[i]\n\n            signal_date = dates[\n                i - 1\n            ]\n\n\n            previous_equity = (\n                equity.iloc[\n                    i - 1\n                ]\n            )\n\n\n            regime_name = (\n                "WARMUP"\n            )\n\n\n            excess = (\n                np.nan\n            )\n\n\n            # ========================================================\n            # 신호 적용\n            # ========================================================\n\n            if (\n                i - 1\n                >= first_signal_position\n            ):\n\n\n                old_weights = (\n                    weights.copy()\n                )\n\n\n                (\n                    weights,\n                    origins,\n                    rows,\n                    _,\n                    _,\n                    regime_name,\n                    excess,\n                    _\n                ) = apply_final_signal(\n\n                    signal_date,\n                    weights,\n                    origins,\n                    execution_date=date,\n                    record_trades=True\n                )\n\n\n                trade_rows.extend(\n                    rows\n                )\n\n\n                turnover = (\n\n                    weights\n\n                    - old_weights\n\n                ).abs().sum()\n\n\n                if (\n                    turnover\n                    > 0\n                ):\n\n\n                    previous_equity *= max(\n\n                        0.0,\n\n                        1.0\n\n                        - TRANSACTION_COST\n                        * turnover\n                    )\n\n\n                    turnover_series.loc[\n                        date\n                    ] = turnover\n\n\n            # ========================================================\n            # 오늘 수익률\n            # ========================================================\n\n            day_returns = (\n\n                sector_returns\n\n                .loc[\n                    date\n                ]\n\n                .reindex(\n                    sector_cols\n                )\n\n                .fillna(\n                    0.0\n                )\n            )\n\n\n            exposure = (\n                check_exposure(\n                    weights,\n                    date,\n                    "FINAL before return"\n                )\n            )\n\n\n            cash_weight = max(\n\n                0.0,\n\n                1.0\n\n                - exposure\n            )\n\n\n            portfolio_multiple = (\n\n                cash_weight\n\n                +\n\n                (\n                    weights\n\n                    * (\n                        1\n                        + day_returns\n                    )\n\n                ).sum()\n            )\n\n\n            equity.loc[\n                date\n            ] = (\n\n                previous_equity\n\n                * portfolio_multiple\n            )\n\n\n            # ========================================================\n            # 비중 drift\n            # ========================================================\n\n            if (\n                portfolio_multiple\n                > 0\n            ):\n\n\n                weights = (\n\n                    weights\n\n                    * (\n                        1\n                        + day_returns\n                    )\n\n                    / portfolio_multiple\n                )\n\n\n            check_exposure(\n                weights,\n                date,\n                "FINAL after drift"\n            )\n\n\n            held = (\n\n                weights[\n                    weights > EPS\n                ]\n\n                .sort_values(\n                    ascending=False\n                )\n            )\n\n\n            # ========================================================\n            # ★ 날짜 정렬 FIX\n            # Regime은 전일(signal_date) 종가 신호로 결정되어 오늘(date) 포지션에 적용됨.\n            # 따라서 Regime과 함께 표시하는 20D 초과수익도 반드시 signal_date 기준으로 맞춘다.\n            # Date        = 포지션/수익률 적용일\n            # Signal_Date = Regime 판단에 실제 사용한 신호일\n            # ========================================================\n\n            daily_rows.append({\n\n                "Date":\n                    date,\n\n                "Signal_Date":\n                    signal_date,\n\n                "Regime":\n                    regime_name,\n\n                "52W_20D_Excess_vs_SPY":\n                    baseline_excess_20d_spy.loc[\n                        signal_date\n                    ],\n\n                "52W_20D_Excess_vs_QQQ":\n                    baseline_excess_20d_qqq.loc[\n                        signal_date\n                    ],\n\n                "Holding_Count":\n                    len(\n                        held\n                    ),\n\n                "Invested_Exposure":\n                    float(\n                        held.sum()\n                    ),\n\n                "Cash_Exposure":\n                    max(\n                        0.0,\n                        1.0\n                        - float(\n                            held.sum()\n                        )\n                    ),\n\n                "Holdings":\n                    " | ".join(\n\n                        f"{ticker}:{weight:.1%}"\n                        f"[{origins.get(ticker, \'\')}]"\n\n                        for ticker, weight\n\n                        in held.items()\n                    ),\n            })\n\n\n        # ========================================================\n        # 최신일 신호 즉시 반영\n        # Equity에는 소급하지 않고 Final_Weights만 갱신\n        # ========================================================\n\n        live_date = dates[-1]\n\n\n        (\n            live_weights,\n            live_origins,\n            live_rows,\n            live_sells,\n            live_buys,\n            live_regime,\n            live_excess,\n            live_origin\n        ) = apply_final_signal(\n\n            live_date,\n            weights,\n            origins,\n            execution_date=live_date,\n            record_trades=True\n        )\n\n\n        # 중복 최신일 거래 방지\n        existing_keys = {\n\n            (\n                row.get(\n                    "Signal_Date"\n                ),\n\n                row.get(\n                    "Execution_Date"\n                ),\n\n                row.get(\n                    "Ticker"\n                ),\n\n                row.get(\n                    "Action"\n                )\n            )\n\n            for row\n            in trade_rows\n        }\n\n\n        for row in live_rows:\n\n\n            key = (\n\n                row.get(\n                    "Signal_Date"\n                ),\n\n                row.get(\n                    "Execution_Date"\n                ),\n\n                row.get(\n                    "Ticker"\n                ),\n\n                row.get(\n                    "Action"\n                )\n            )\n\n\n            if (\n                key\n                not in existing_keys\n            ):\n\n\n                trade_rows.append(\n                    row\n                )\n\n\n                existing_keys.add(\n                    key\n                )\n\n\n        check_exposure(\n            live_weights,\n            live_date,\n            "FINAL live"\n        )\n\n\n        return {\n\n            "Equity":\n                equity,\n\n            "Trades":\n                pd.DataFrame(\n                    trade_rows\n                ),\n\n            "Turnover":\n                turnover_series,\n\n            "Daily_Holdings":\n                pd.DataFrame(\n                    daily_rows\n                ).set_index(\n                    "Date"\n                ),\n\n            "Final_Weights":\n                live_weights.copy(),\n\n            "Origins":\n                live_origins.copy(),\n\n            "Live_Date":\n                live_date,\n\n            "Live_Regime":\n                live_regime,\n\n            # 기존 키는 하위호환을 위해 SPY 기준으로 유지\n            "Live_Excess_20D":\n                live_excess,\n\n            "Live_Excess_20D_SPY":\n                baseline_excess_20d_spy.loc[\n                    live_date\n                ],\n\n            "Live_Excess_20D_QQQ":\n                baseline_excess_20d_qqq.loc[\n                    live_date\n                ],\n\n            "Live_SELL":\n                live_sells,\n\n            "Live_BUY":\n                live_buys,\n\n            "Live_Origin":\n                live_origin,\n        }\n\n\n    # ============================================================\n    # 16. FINAL 실행\n    # ============================================================\n\n    final_result = (\n        run_final_rotation_fixed()\n    )\n\n\n    final_equity = (\n        final_result[\n            "Equity"\n        ]\n    )\n\n\n    # ============================================================\n    # 17. 동일 시작일 비교\n    # ============================================================\n\n    baseline_trades = (\n        baseline_result[\n            "Trades"\n        ]\n    )\n\n\n    final_trades = (\n        final_result[\n            "Trades"\n        ]\n    )\n\n\n    historical_baseline_trades = (\n\n        baseline_trades[\n            pd.to_datetime(\n                baseline_trades[\n                    "Execution_Date"\n                ]\n            )\n\n            < pd.Timestamp(\n                dates[-1]\n            )\n        ]\n    )\n\n\n    historical_final_trades = (\n\n        final_trades[\n            pd.to_datetime(\n                final_trades[\n                    "Execution_Date"\n                ]\n            )\n\n            < pd.Timestamp(\n                dates[-1]\n            )\n        ]\n    )\n\n\n    candidate_starts = []\n\n\n    if (\n        not historical_baseline_trades.empty\n    ):\n\n        candidate_starts.append(\n\n            pd.Timestamp(\n\n                historical_baseline_trades[\n                    "Execution_Date"\n                ].min()\n            )\n        )\n\n\n    if (\n        not historical_final_trades.empty\n    ):\n\n        candidate_starts.append(\n\n            pd.Timestamp(\n\n                historical_final_trades[\n                    "Execution_Date"\n                ].min()\n            )\n        )\n\n\n    if not candidate_starts:\n\n        raise RuntimeError(\n            "비교 가능한 거래가 없습니다."\n        )\n\n\n    comparison_start = max(\n        candidate_starts\n    )\n\n\n    def normalize_from(\n        curve,\n        start_date\n    ):\n\n\n        pos = (\n            curve.index.get_loc(\n                start_date\n            )\n        )\n\n\n        base = (\n\n            curve.iloc[\n                pos - 1\n            ]\n\n            if (\n                pos > 0\n            )\n\n            else curve.iloc[\n                pos\n            ]\n        )\n\n\n        return (\n\n            curve.loc[\n                start_date:\n            ]\n\n            / base\n        )\n\n\n    baseline_live = (\n        normalize_from(\n            baseline_equity,\n            comparison_start\n        )\n    )\n\n\n    final_live = (\n        normalize_from(\n            final_equity,\n            comparison_start\n        )\n    )\n\n\n    spy_full = (\n\n        1\n\n        + spy_returns.fillna(\n            0.0\n        )\n\n    ).cumprod()\n\n\n    spy_live = (\n        normalize_from(\n            spy_full,\n            comparison_start\n        )\n    )\n\n\n    # ============================================================\n    # 18. 성과 계산\n    # ============================================================\n\n    def calc_stats(\n        curve\n    ):\n\n\n        curve = (\n            curve\n            .dropna()\n        )\n\n\n        returns = (\n\n            curve\n\n            .pct_change()\n\n            .dropna()\n        )\n\n\n        years = (\n\n            (\n                curve.index[-1]\n\n                - curve.index[0]\n            ).days\n\n            / 365.25\n        )\n\n\n        cagr = (\n\n            curve.iloc[-1]\n\n            / curve.iloc[0]\n\n        ) ** (\n\n            1 / years\n\n        ) - 1\n\n\n        drawdown = (\n\n            curve\n\n            / curve.cummax()\n\n            - 1\n        )\n\n\n        mdd = (\n            drawdown.min()\n        )\n\n\n        sharpe = (\n\n            np.sqrt(\n                252\n            )\n\n            * returns.mean()\n\n            / returns.std()\n\n            if (\n                returns.std()\n                > 0\n            )\n\n            else np.nan\n        )\n\n\n        downside = (\n\n            returns[\n                returns < 0\n            ].std()\n        )\n\n\n        sortino = (\n\n            np.sqrt(\n                252\n            )\n\n            * returns.mean()\n\n            / downside\n\n            if (\n\n                pd.notna(\n                    downside\n                )\n\n                and\n\n                downside > 0\n            )\n\n            else np.nan\n        )\n\n\n        calmar = (\n\n            cagr\n\n            / abs(\n                mdd\n            )\n\n            if (\n                mdd < 0\n            )\n\n            else np.nan\n        )\n\n\n        return {\n\n            "CAGR":\n                cagr,\n\n            "MDD":\n                mdd,\n\n            "Sharpe":\n                sharpe,\n\n            "Sortino":\n                sortino,\n\n            "Calmar":\n                calmar,\n\n            "Ending_Multiple":\n                curve.iloc[-1]\n\n                / curve.iloc[0],\n        }\n\n\n    summary = pd.DataFrame([\n\n        {\n            "Strategy":\n                "52W FIXED",\n\n            **calc_stats(\n                baseline_live\n            )\n        },\n\n        {\n            "Strategy":\n                "52W + Rotation_B FIXED",\n\n            **calc_stats(\n                final_live\n            )\n        },\n\n        {\n            "Strategy":\n                "SPY Buy & Hold",\n\n            **calc_stats(\n                spy_live\n            )\n        },\n    ])\n\n\n    print(\n        "\\n"\n        + "=" * 120\n    )\n\n    print(\n        "★ BUG FIX 후 전략 성과 비교"\n    )\n\n    print(\n        f"공통 비교 시작일: "\n        f"{comparison_start.date()}"\n    )\n\n    print(\n        "=" * 120\n    )\n\n\n    display(\n\n        summary.style.format({\n\n            "CAGR":\n                "{:.2%}",\n\n            "MDD":\n                "{:.2%}",\n\n            "Sharpe":\n                "{:.2f}",\n\n            "Sortino":\n                "{:.2f}",\n\n            "Calmar":\n                "{:.2f}",\n\n            "Ending_Multiple":\n                "{:.2f}x",\n        })\n    )\n\n\n    # ============================================================\n    # 19. 연도별 수익률\n    # ============================================================\n\n    def yearly_return(\n        curve\n    ):\n\n\n        returns = (\n\n            curve\n\n            .pct_change()\n\n            .fillna(\n                0.0\n            )\n        )\n\n\n        return (\n\n            (\n                1\n                + returns\n            )\n\n            .groupby(\n                returns.index.year\n            )\n\n            .prod()\n\n            - 1\n        )\n\n\n    yearly = pd.concat(\n\n        [\n\n            yearly_return(\n                baseline_live\n            ),\n\n            yearly_return(\n                final_live\n            ),\n\n            yearly_return(\n                spy_live\n            ),\n        ],\n\n        axis=1\n    )\n\n\n    yearly.columns = [\n\n        "52W_FIXED",\n\n        "52W_ROTATION_B_FIXED",\n\n        "SPY"\n    ]\n\n\n    print(\n        "\\n연도별 수익률"\n    )\n\n\n    display(\n\n        yearly.style.format(\n            "{:.2%}"\n        )\n    )\n\n\n    # ============================================================\n    # 20. Exposure Audit\n    # ============================================================\n\n    def exposure_audit(\n        name,\n        daily_df\n    ):\n\n\n        if (\n            daily_df.empty\n        ):\n\n            return\n\n\n        max_exposure = float(\n\n            daily_df[\n                "Invested_Exposure"\n            ].max()\n        )\n\n\n        min_cash = float(\n\n            daily_df[\n                "Cash_Exposure"\n            ].min()\n        )\n\n\n        over_count = int(\n\n            (\n                daily_df[\n                    "Invested_Exposure"\n                ]\n\n                > 1.0 + 1e-8\n            ).sum()\n        )\n\n\n        print(\n            f"\\n[{name}]"\n        )\n\n\n        print(\n            f"최대 투자비중 : "\n            f"{max_exposure:.4%}"\n        )\n\n\n        print(\n            f"최소 현금비중 : "\n            f"{min_cash:.4%}"\n        )\n\n\n        print(\n            f"100% 초과 일수 : "\n            f"{over_count}일"\n        )\n\n\n        if (\n            over_count\n            == 0\n        ):\n\n            print(\n                "✅ 정상"\n            )\n\n        else:\n\n            print(\n                "❌ 오류"\n            )\n\n\n    print(\n        "\\n"\n        + "=" * 120\n    )\n\n    print(\n        "★ EXPOSURE BUG AUDIT"\n    )\n\n    print(\n        "=" * 120\n    )\n\n\n    exposure_audit(\n\n        "52W FIXED",\n\n        baseline_result[\n            "Daily_Holdings"\n        ].loc[\n            comparison_start:\n        ]\n    )\n\n\n    exposure_audit(\n\n        "52W + Rotation_B FIXED",\n\n        final_result[\n            "Daily_Holdings"\n        ].loc[\n            comparison_start:\n        ]\n    )\n\n\n    # ============================================================\n    # 21. Rotation_B Regime 비중\n    # ============================================================\n\n    regime_df = (\n\n        final_result[\n            "Daily_Holdings"\n        ]\n\n        .loc[\n            comparison_start:\n        ]\n    )\n\n\n    regime_counts = (\n\n        regime_df[\n            "Regime"\n        ]\n\n        .value_counts()\n\n        .rename(\n            "Days"\n        )\n\n        .to_frame()\n    )\n\n\n    regime_counts[\n        "Pct"\n    ] = (\n\n        regime_counts[\n            "Days"\n        ]\n\n        / regime_counts[\n            "Days"\n        ].sum()\n    )\n\n\n    print(\n        "\\n"\n        + "=" * 120\n    )\n\n    print(\n        "Rotation_B Regime 비중"\n    )\n\n    print(\n        "=" * 120\n    )\n\n\n    display(\n\n        regime_counts.style.format({\n\n            "Pct":\n                "{:.2%}"\n        })\n    )\n\n\n    # ============================================================\n    # 22. 현재 FINAL Regime\n    # ============================================================\n\n    print(\n        "\\n"\n        + "=" * 120\n    )\n\n    print(\n        "★ 현재 FINAL Regime"\n    )\n\n    print(\n        "=" * 120\n    )\n\n\n    print(\n        "Yahoo 최신 기준일 :",\n        final_result[\n            "Live_Date"\n        ].date()\n    )\n\n\n    print(\n\n        "52W 최근 20일 SPY 대비 초과수익 :",\n\n        (\n            f"{final_result[\'Live_Excess_20D_SPY\']:+.2%}"\n\n            if pd.notna(\n                final_result[\n                    "Live_Excess_20D_SPY"\n                ]\n            )\n\n            else "NaN"\n        )\n    )\n\n\n    print(\n\n        "52W 최근 20일 QQQ 대비 초과수익 :",\n\n        (\n            f"{final_result[\'Live_Excess_20D_QQQ\']:+.2%}"\n\n            if pd.notna(\n                final_result[\n                    "Live_Excess_20D_QQQ"\n                ]\n            )\n\n            else "NaN"\n        )\n    )\n\n\n    print(\n        "Weak 조건 : SPY와 QQQ 대비 초과수익이 모두 "\n        f"{WEAK_THRESHOLD:.1%} 이하일 때만 WEAK_ROTATION"\n    )\n\n\n    print(\n\n        "현재 Regime :",\n\n        final_result[\n            "Live_Regime"\n        ]\n    )\n\n\n    print(\n\n        "현재 신규매수 방식 :",\n\n        final_result[\n            "Live_Origin"\n        ]\n    )\n\n\n    print(\n\n        "SELL TODAY :",\n\n        (\n            ", ".join(\n                final_result[\n                    "Live_SELL"\n                ]\n            )\n\n            if final_result[\n                "Live_SELL"\n            ]\n\n            else "없음"\n        )\n    )\n\n\n    print(\n\n        "BUY TODAY :",\n\n        (\n            ", ".join(\n                final_result[\n                    "Live_BUY"\n                ]\n            )\n\n            if final_result[\n                "Live_BUY"\n            ]\n\n            else "없음"\n        )\n    )\n\n\n    # ============================================================\n    # 23. 현재 FINAL 포트\n    # ============================================================\n\n    final_weights = (\n\n        final_result[\n            "Final_Weights"\n        ]\n\n        .loc[\n            lambda x:\n                x > EPS\n        ]\n\n        .sort_values(\n            ascending=False\n        )\n    )\n\n\n    origins = (\n        final_result[\n            "Origins"\n        ]\n    )\n\n\n    current_rows = []\n\n\n    for ticker, weight in final_weights.items():\n\n\n        current_rows.append({\n\n            "Ticker":\n                ticker,\n\n            "Industry":\n                industry_etfs.get(\n                    ticker,\n                    ""\n                ),\n\n            "Origin":\n                origins.get(\n                    ticker,\n                    ""\n                ),\n\n            "Weight":\n                weight,\n        })\n\n\n    current_df = pd.DataFrame(\n        current_rows\n    )\n\n\n    print(\n        "\\n"\n        + "=" * 120\n    )\n\n    print(\n        "★ 현재 FINAL 포트폴리오"\n    )\n\n    print(\n        "=" * 120\n    )\n\n\n    if (\n        current_df.empty\n    ):\n\n        print(\n            "보유종목 없음"\n        )\n\n    else:\n\n        display(\n\n            current_df.style.format({\n\n                "Weight":\n                    "{:.2%}"\n            })\n        )\n\n\n    print(\n\n        "투자비중 :",\n\n        f"{final_weights.sum():.2%}"\n    )\n\n\n    print(\n\n        "현금비중 :",\n\n        f"{max(0.0, 1.0-final_weights.sum()):.2%}"\n    )\n\n\n    print(\n        "※ Origin은 해당 종목의 최초 매수 방식입니다. "\n        "현재 Regime이 바뀌어도 기존 보유종목은 MA 이탈 전까지 유지됩니다."\n    )\n\n\n    # ============================================================\n    # 24. 최근 거래 비교\n    # ============================================================\n\n    print(\n        "\\n"\n        + "=" * 120\n    )\n\n    print(\n        "최근 거래 - 52W FIXED"\n    )\n\n    print(\n        "=" * 120\n    )\n\n\n    display(\n\n        baseline_result[\n            "Trades"\n        ]\n\n        .tail(\n            30\n        )\n    )\n\n\n    print(\n        "\\n"\n        + "=" * 120\n    )\n\n    print(\n        "최근 거래 - 52W + Rotation_B FIXED"\n    )\n\n    print(\n        "=" * 120\n    )\n\n\n    display(\n\n        final_result[\n            "Trades"\n        ]\n\n        .tail(\n            40\n        )\n    )\n\n\n    # ============================================================\n    # 25. 최근 FINAL 보유현황\n    # ============================================================\n\n    print(\n        "\\n"\n        + "=" * 120\n    )\n\n    print(\n        "최근 30거래일 FINAL 포지션 (Date=적용일 / Signal_Date=Regime 판단일)"\n    )\n\n    print(\n        "=" * 120\n    )\n\n\n    display(\n\n        final_result[\n            "Daily_Holdings"\n        ]\n\n        .loc[\n            comparison_start:\n        ]\n\n        .tail(\n            30\n        )\n\n        .style.format({\n\n            "52W_20D_Excess_vs_SPY":\n                "{:+.2%}",\n\n            "52W_20D_Excess_vs_QQQ":\n                "{:+.2%}",\n\n            "Invested_Exposure":\n                "{:.2%}",\n\n            "Cash_Exposure":\n                "{:.2%}",\n        })\n    )\n\n\n    # ============================================================\n    # 26. Equity Curve\n    # ============================================================\n\n    plt.figure(\n        figsize=(\n            15,\n            7\n        )\n    )\n\n\n    plt.plot(\n\n        baseline_live.index,\n\n        baseline_live,\n\n        label="52W FIXED"\n    )\n\n\n    plt.plot(\n\n        final_live.index,\n\n        final_live,\n\n        label="52W + Rotation_B FIXED"\n    )\n\n\n    plt.plot(\n\n        spy_live.index,\n\n        spy_live,\n\n        label="SPY"\n    )\n\n\n    plt.title(\n        "52W Fixed vs Rotation_B Fixed"\n    )\n\n\n    plt.ylabel(\n        "Growth of $1"\n    )\n\n\n    plt.grid(\n        alpha=0.3\n    )\n\n\n    plt.legend()\n\n\n    plt.show()\n\n\n    # ============================================================\n    # 27. Drawdown 비교\n    # ============================================================\n\n    baseline_dd = (\n\n        baseline_live\n\n        / baseline_live.cummax()\n\n        - 1\n    )\n\n\n    final_dd = (\n\n        final_live\n\n        / final_live.cummax()\n\n        - 1\n    )\n\n\n    spy_dd = (\n\n        spy_live\n\n        / spy_live.cummax()\n\n        - 1\n    )\n\n\n    plt.figure(\n        figsize=(\n            15,\n            6\n        )\n    )\n\n\n    plt.plot(\n\n        baseline_dd.index,\n\n        baseline_dd,\n\n        label="52W FIXED"\n    )\n\n\n    plt.plot(\n\n        final_dd.index,\n\n        final_dd,\n\n        label="52W + Rotation_B FIXED"\n    )\n\n\n    plt.plot(\n\n        spy_dd.index,\n\n        spy_dd,\n\n        label="SPY"\n    )\n\n\n    plt.title(\n        "Drawdown Comparison"\n    )\n\n\n    plt.ylabel(\n        "Drawdown"\n    )\n\n\n    plt.grid(\n        alpha=0.3\n    )\n\n\n    plt.legend()\n\n\n    plt.show()\n\n\n    print(\n        "\\n=== FINISHED ==="\n    )\n\n\n    # ============================================================\n    # 99. 매도 이동평균 민감도 테스트\n    #     MA20 / MA40 / MA60\n    #\n    # 목적\n    # ------------------------------------------------------------\n    # - 진입 로직은 완전히 동일하게 유지\n    # - 52W / Rotation_B 모두 동일한 매도 이동평균 적용\n    # - 오직 SELL MA만 20 / 40 / 60으로 바꿔서 비교\n    #\n    # 비교 항목\n    # - CAGR / MDD / Sharpe / Sortino / Calmar / Ending Multiple\n    # - 연도별 수익률\n    # - 회전율\n    # - 현재 Regime / 현재 보유 포지션\n    #\n    # 주의\n    # - Weak Regime은 각 SELL MA별 "순수 52W 전략" 성과를 다시 계산해\n    #   그 결과를 기준으로 새로 산출함.\n    # - 즉 MA20/40/60 각각 독립적인 완전 백테스트임.\n    # ============================================================\n\n    SELL_MA_TESTS = [20, 40, 60]\n\n    ma_test_summary_rows = []\n    ma_test_yearly_parts = []\n    ma_test_current_rows = []\n\n    # 결과 보관용\n    ma_test_results = {}\n\n    for test_ma in SELL_MA_TESTS:\n\n        print(\n            "\\n"\n            + "=" * 120\n        )\n        print(\n            f"★ SELL MA{test_ma} 백테스트 시작"\n        )\n        print(\n            "=" * 120\n        )\n\n        # --------------------------------------------------------\n        # 1) 매도 이동평균 재계산\n        # --------------------------------------------------------\n        SELL_MA_DAYS = test_ma\n\n        sell_ma = (\n            sector_prices\n            .rolling(\n                SELL_MA_DAYS,\n                min_periods=SELL_MA_DAYS\n            )\n            .mean()\n        )\n\n        below_sell_ma = (\n            sector_prices\n            < sell_ma\n        )\n\n        # --------------------------------------------------------\n        # 2) 순수 52W 재실행\n        # --------------------------------------------------------\n        baseline_result_test = (\n            run_52w_fixed()\n        )\n\n        baseline_equity_test = (\n            baseline_result_test[\n                "Equity"\n            ]\n        )\n\n        # --------------------------------------------------------\n        # 3) Weak Regime 재계산\n        # --------------------------------------------------------\n        baseline_20d_test = (\n            baseline_equity_test\n            / baseline_equity_test.shift(\n                WEAK_LOOKBACK\n            )\n            - 1\n        )\n\n        spy_20d_test = (\n            spy\n            / spy.shift(\n                WEAK_LOOKBACK\n            )\n            - 1\n        )\n\n        qqq_20d_test = (\n            qqq\n            / qqq.shift(\n                WEAK_LOOKBACK\n            )\n            - 1\n        )\n\n        baseline_excess_20d_spy = (\n            baseline_20d_test\n            - spy_20d_test\n        )\n\n        baseline_excess_20d_qqq = (\n            baseline_20d_test\n            - qqq_20d_test\n        )\n\n        # 기존 코드 호환용 별칭\n        baseline_excess_20d = baseline_excess_20d_spy\n\n        weak_regime = (\n            (baseline_excess_20d_spy <= WEAK_THRESHOLD)\n            &\n            (baseline_excess_20d_qqq <= WEAK_THRESHOLD)\n        )\n\n        # --------------------------------------------------------\n        # 4) 52W + Rotation_B 최종전략 재실행\n        # --------------------------------------------------------\n        final_result_test = (\n            run_final_rotation_fixed()\n        )\n\n        final_equity_test = (\n            final_result_test[\n                "Equity"\n            ]\n        )\n\n        # --------------------------------------------------------\n        # 5) 동일 시작일 계산\n        # --------------------------------------------------------\n        baseline_trades_test = (\n            baseline_result_test[\n                "Trades"\n            ]\n        )\n\n        final_trades_test = (\n            final_result_test[\n                "Trades"\n            ]\n        )\n\n        historical_baseline_test = (\n            baseline_trades_test[\n                pd.to_datetime(\n                    baseline_trades_test[\n                        "Execution_Date"\n                    ]\n                )\n                < pd.Timestamp(\n                    dates[-1]\n                )\n            ]\n            if not baseline_trades_test.empty\n            else pd.DataFrame()\n        )\n\n        historical_final_test = (\n            final_trades_test[\n                pd.to_datetime(\n                    final_trades_test[\n                        "Execution_Date"\n                    ]\n                )\n                < pd.Timestamp(\n                    dates[-1]\n                )\n            ]\n            if not final_trades_test.empty\n            else pd.DataFrame()\n        )\n\n        candidate_starts_test = []\n\n        if not historical_baseline_test.empty:\n            candidate_starts_test.append(\n                pd.Timestamp(\n                    historical_baseline_test[\n                        "Execution_Date"\n                    ].min()\n                )\n            )\n\n        if not historical_final_test.empty:\n            candidate_starts_test.append(\n                pd.Timestamp(\n                    historical_final_test[\n                        "Execution_Date"\n                    ].min()\n                )\n            )\n\n        if not candidate_starts_test:\n            print(\n                f"MA{test_ma}: 비교 가능한 거래가 없어 건너뜀"\n            )\n            continue\n\n        comparison_start_test = max(\n            candidate_starts_test\n        )\n\n        # normalize_from 함수는 기존 코드 그대로 사용\n        baseline_live_test = (\n            normalize_from(\n                baseline_equity_test,\n                comparison_start_test\n            )\n        )\n\n        final_live_test = (\n            normalize_from(\n                final_equity_test,\n                comparison_start_test\n            )\n        )\n\n        spy_live_test = (\n            normalize_from(\n                spy_full,\n                comparison_start_test\n            )\n        )\n\n        # --------------------------------------------------------\n        # 6) 성과\n        # --------------------------------------------------------\n        baseline_stats_test = (\n            calc_stats(\n                baseline_live_test\n            )\n        )\n\n        final_stats_test = (\n            calc_stats(\n                final_live_test\n            )\n        )\n\n        spy_stats_test = (\n            calc_stats(\n                spy_live_test\n            )\n        )\n\n        # 회전율\n        baseline_turnover_test = (\n            baseline_result_test[\n                "Turnover"\n            ]\n            .loc[\n                comparison_start_test:\n            ]\n            .sum()\n        )\n\n        final_turnover_test = (\n            final_result_test[\n                "Turnover"\n            ]\n            .loc[\n                comparison_start_test:\n            ]\n            .sum()\n        )\n\n        ma_test_summary_rows.append(\n            {\n                "Sell_MA": f"MA{test_ma}",\n                "Strategy": "52W_ONLY",\n                **baseline_stats_test,\n                "Total_Turnover": baseline_turnover_test,\n                "Comparison_Start": comparison_start_test,\n            }\n        )\n\n        ma_test_summary_rows.append(\n            {\n                "Sell_MA": f"MA{test_ma}",\n                "Strategy": "52W + Rotation_B",\n                **final_stats_test,\n                "Total_Turnover": final_turnover_test,\n                "Comparison_Start": comparison_start_test,\n            }\n        )\n\n        ma_test_summary_rows.append(\n            {\n                "Sell_MA": f"MA{test_ma}",\n                "Strategy": "SPY Buy & Hold",\n                **spy_stats_test,\n                "Total_Turnover": 0.0,\n                "Comparison_Start": comparison_start_test,\n            }\n        )\n\n        # --------------------------------------------------------\n        # 7) 연도별 수익률\n        # --------------------------------------------------------\n        yr = pd.concat(\n            [\n                yearly_return(\n                    baseline_live_test\n                ).rename(\n                    f"MA{test_ma}_52W"\n                ),\n                yearly_return(\n                    final_live_test\n                ).rename(\n                    f"MA{test_ma}_52W_ROT_B"\n                ),\n                yearly_return(\n                    spy_live_test\n                ).rename(\n                    f"MA{test_ma}_SPY"\n                ),\n            ],\n            axis=1\n        )\n\n        ma_test_yearly_parts.append(\n            yr\n        )\n\n        # --------------------------------------------------------\n        # 8) 현재 상태 / 보유 포지션\n        # --------------------------------------------------------\n        live_regime_test = (\n            final_result_test.get(\n                "Live_Regime",\n                ""\n            )\n        )\n\n        live_excess_spy_test = (\n            final_result_test.get(\n                "Live_Excess_20D_SPY",\n                np.nan\n            )\n        )\n\n        live_excess_qqq_test = (\n            final_result_test.get(\n                "Live_Excess_20D_QQQ",\n                np.nan\n            )\n        )\n\n        live_weights_test = (\n            final_result_test[\n                "Final_Weights"\n            ]\n            .loc[\n                lambda x:\n                    x > EPS\n            ]\n            .sort_values(\n                ascending=False\n            )\n        )\n\n        origins_test = (\n            final_result_test.get(\n                "Origins",\n                {}\n            )\n        )\n\n        if live_weights_test.empty:\n\n            ma_test_current_rows.append(\n                {\n                    "Sell_MA": f"MA{test_ma}",\n                    "Live_Regime": live_regime_test,\n                    "Excess_20D_vs_SPY": live_excess_spy_test,\n                    "Excess_20D_vs_QQQ": live_excess_qqq_test,\n                    "Ticker": "CASH",\n                    "Industry": "Cash",\n                    "Weight": 1.0,\n                    "Origin": "",\n                }\n            )\n\n        else:\n\n            for ticker, weight in live_weights_test.items():\n\n                ma_test_current_rows.append(\n                    {\n                        "Sell_MA": f"MA{test_ma}",\n                        "Live_Regime": live_regime_test,\n                        "Excess_20D_vs_SPY": live_excess_spy_test,\n                    "Excess_20D_vs_QQQ": live_excess_qqq_test,\n                        "Ticker": ticker,\n                        "Industry": industry_etfs.get(\n                            ticker,\n                            ""\n                        ),\n                        "Weight": weight,\n                        "Origin": origins_test.get(\n                            ticker,\n                            ""\n                        ),\n                    }\n                )\n\n        ma_test_results[\n            test_ma\n        ] = {\n            "Baseline": baseline_result_test,\n            "Final": final_result_test,\n            "Comparison_Start": comparison_start_test,\n            "Baseline_Stats": baseline_stats_test,\n            "Final_Stats": final_stats_test,\n        }\n\n\n    # ============================================================\n    # 100. MA20 / MA40 / MA60 비교 결과 출력\n    # ============================================================\n\n    ma_test_summary = (\n        pd.DataFrame(\n            ma_test_summary_rows\n        )\n    )\n\n    print(\n        "\\n"\n        + "=" * 140\n    )\n\n    print(\n        "★ 매도 이동평균 MA20 / MA40 / MA60 최종 비교"\n    )\n\n    print(\n        "=" * 140\n    )\n\n    display(\n        ma_test_summary\n        .style\n        .format(\n            {\n                "CAGR": "{:.2%}",\n                "MDD": "{:.2%}",\n                "Sharpe": "{:.2f}",\n                "Sortino": "{:.2f}",\n                "Calmar": "{:.2f}",\n                "Ending_Multiple": "{:.2f}x",\n                "Total_Turnover": "{:.2f}",\n            }\n        )\n    )\n\n\n    # 52W + Rotation_B만 따로 보기\n    final_only_ma_compare = (\n        ma_test_summary[\n            ma_test_summary[\n                "Strategy"\n            ]\n            == "52W + Rotation_B"\n        ]\n        .copy()\n        .sort_values(\n            by=[\n                "Calmar",\n                "Sharpe",\n                "CAGR",\n            ],\n            ascending=False\n        )\n    )\n\n    print(\n        "\\n"\n        + "=" * 140\n    )\n\n    print(\n        "★ 52W + Rotation_B 전략만 비교"\n    )\n\n    print(\n        "=" * 140\n    )\n\n    display(\n        final_only_ma_compare\n        .style\n        .format(\n            {\n                "CAGR": "{:.2%}",\n                "MDD": "{:.2%}",\n                "Sharpe": "{:.2f}",\n                "Sortino": "{:.2f}",\n                "Calmar": "{:.2f}",\n                "Ending_Multiple": "{:.2f}x",\n                "Total_Turnover": "{:.2f}",\n            }\n        )\n    )\n\n\n    # ============================================================\n    # 101. 연도별 수익률 비교\n    # ============================================================\n\n    if ma_test_yearly_parts:\n\n        ma_test_yearly = pd.concat(\n            ma_test_yearly_parts,\n            axis=1\n        )\n\n        print(\n            "\\n"\n            + "=" * 140\n        )\n\n        print(\n            "★ MA20 / MA40 / MA60 연도별 수익률"\n        )\n\n        print(\n            "=" * 140\n        )\n\n        display(\n            ma_test_yearly\n            .style\n            .format(\n                "{:.2%}"\n            )\n        )\n\n    else:\n\n        ma_test_yearly = pd.DataFrame()\n\n\n    # ============================================================\n    # 102. 현재 포지션 비교\n    # ============================================================\n\n    ma_test_current = (\n        pd.DataFrame(\n            ma_test_current_rows\n        )\n    )\n\n    print(\n        "\\n"\n        + "=" * 140\n    )\n\n    print(\n        "★ MA20 / MA40 / MA60 현재 레짐 및 보유 포지션 비교"\n    )\n\n    print(\n        "=" * 140\n    )\n\n    if ma_test_current.empty:\n\n        print(\n            "현재 포지션 데이터 없음"\n        )\n\n    else:\n\n        display(\n            ma_test_current\n            .style\n            .format(\n                {\n                    "Excess_20D_vs_SPY": "{:.2%}",\n                    "Excess_20D_vs_QQQ": "{:.2%}",\n                    "Weight": "{:.2%}",\n                }\n            )\n        )\n\n\n    # ============================================================\n    # 103. 가장 좋은 매도 이동평균 자동 표시\n    # ============================================================\n\n    if not final_only_ma_compare.empty:\n\n        best_row = (\n            final_only_ma_compare\n            .iloc[\n                0\n            ]\n        )\n\n        print(\n            "\\n"\n            + "=" * 140\n        )\n\n        print(\n            "★ 자동 우선 후보"\n        )\n\n        print(\n            "=" * 140\n        )\n\n        print(\n            f"우선 후보: "\n            f"{best_row[\'Sell_MA\']} | "\n            f"CAGR {best_row[\'CAGR\']:.2%} | "\n            f"MDD {best_row[\'MDD\']:.2%} | "\n            f"Sharpe {best_row[\'Sharpe\']:.2f} | "\n            f"Calmar {best_row[\'Calmar\']:.2f}"\n        )\n\n        print(\n            "※ 자동순위는 Calmar → Sharpe → CAGR 순입니다."\n        )\n\n\n    # ============================================================\n\n\n    # ============================================================\n    # 104. [추가] 52W+Rotation_B ↔ 성장 ETF 전환 개선 전략\n    # ============================================================\n    # 기존 1~103번 분석/출력과 상대강도/모멘텀/소르티노/정배열은 변경 없음.\n    # 기존 52W 및 MA20/40/60 결과는 비교용으로 그대로 유지한다.\n    #\n    # 시장 분류: QQQ 90거래일 수익률 > SPY 90거래일 수익률\n    #           AND (Breadth60 < 65% OR QQQ 60D - 순수52W 60D > +5%p)\n    #           → GROWTH, 아니면 52W. 순수52W는 독립 기준 포트폴리오.\n    # 시장 모드 전환 간격: 최소 15거래일\n    # GROWTH: QQQ, SOXX, XLK, XLC 중 QQQ 대비 60D 수익률 +5%p\n    #         이상이며 MA60 위인 ETF 중 최강 1개, 없으면 QQQ\n    #         60거래일마다 정기 재선정\n    #         SOXX/XLK/XLC는 종가가 MA40 아래 2일 연속일 때\n    #         정기일 이전이라도 즉시 다른 적격 ETF로 교체\n    #         (QQQ는 MA40 손절 적용하지 않음)\n    # 52W: 기존 MA20 + Rotation_B 및 최대 4개/각 25%/그룹제한\n    #      52W 포트폴리오의 남는 비중은 원칙적으로 QQQ로 채움\n    #      단, QQQ 20일 실현변동성 / 과거 3년 평상시 20일 변동성 중앙값 >= 2.0배이면\n    #      남는 비중의 50%만 QQQ로 채우고 나머지는 현금 유지\n    #      (평상시 중앙값은 최근 63거래일 제외, 최소 252거래일 역사 필요)\n    #      GROWTH 모드에는 이 변동성 제한을 적용하지 않음\n    # 밴드: 목표 대비 최대 비중차 1.5%p 미만이면 정기 리밸런싱 생략\n    # 체결: t 종가에서 신호 확정 → t+1 종가 주문 체결\n    #       신규 보유 ETF 수익률은 t+2 종가부터 반영 (미래정보 없음)\n    # 비용: 매수/매도 거래금액 0.1%, 원본과 동일\n    # ============================================================\n\n    def run_enhanced_52w_growth():\n        GROWTH_ETFS = ["QQQ", "SOXX", "XLK", "XLC"]\n        BREADTH_MA = 60\n        BREADTH_THRESHOLD = 0.65\n        QQQ_52W_RS_LOOKBACK = 60\n        QQQ_52W_RS_THRESHOLD = 0.05\n        GROWTH_RS_LOOKBACK = 90\n        GROWTH_RANK_LOOKBACK = 60\n        GROWTH_EXCESS_MARGIN = 0.05\n        GROWTH_REVIEW_INTERVAL = 60      # 거래일 수 (MA60과 별개)\n        GROWTH_EXIT_MA = 40              # 이평선 기간\n        GROWTH_EXIT_CONFIRM = 2          # 연속 2거래일 확인\n        MODE_MIN_HOLD_DAYS = 15\n        REBALANCE_BAND = 0.015           # 최대 목표비중 차 1.5%p\n        SHADOW_52W_SELL_MA = 20          # 기존 52W는 MA20 그대로\n\n        # 52W 모드 잔여 QQQ 변동성 안전장치\n        # - QQQ 20일 연율화 실현변동성이 과거 3년 평상시 중앙값의 2배 이상이면\n        #   52W 잔여 비중의 50%만 QQQ로 채우고 나머지는 현금 유지\n        # - 과거 3년 평상시 중앙값 계산 시 최근 63거래일은 제외\n        # - 초기 데이터가 부족하면 제한하지 않고 기존처럼 QQQ 100% 채움\n        QQQ_FILL_VOL_WINDOW = 20\n        QQQ_FILL_VOL_BASE_LOOKBACK = 756\n        QQQ_FILL_VOL_SKIP_RECENT = 63\n        QQQ_FILL_VOL_MIN_HISTORY = 252\n        QQQ_FILL_VOL_SHOCK_THRESHOLD = 2.0\n        QQQ_FILL_ON_SHOCK = 0.50\n\n        # 성장 ETF 4개 중 2개 이상 변동성 충격 시 집중 비중 제한\n        # 4개: QQQ, SOXX, XLK, XLC. 각 ETF 자체 충격배율을 사용한다.\n        # 충격배율 = 20일 실현변동성 / (최근 63일 제외) 이전 756일 중앙값\n        # 성장 모드에서 선택 ETF가 QQQ라면 QQQ 100% 유지.\n        GROWTH_VOL_SHOCK_THRESHOLD = 2.0\n        GROWTH_VOL_SHOCK_MIN_COUNT = 2\n        GROWTH_VOL_ON_SHOCK = 0.50\n\n        growth_names = [t for t in GROWTH_ETFS if t in prices.columns]\n        if "QQQ" not in growth_names:\n            raise ValueError("성장 ETF 전략은 QQQ 가격 열이 필요합니다.")\n        growth_prices = prices.reindex(columns=growth_names)\n        asset_names = list(dict.fromkeys(sector_cols + growth_names))\n        asset_daily_returns = prices.reindex(columns=asset_names).pct_change(fill_method=None)\n        asset_daily_returns = asset_daily_returns.replace([np.inf, -np.inf], np.nan)\n\n        sector_ma60 = sector_prices.rolling(60, min_periods=60).mean()\n        breadth_valid = sector_ma60.notna() & sector_prices.notna()\n        breadth_up = (sector_prices > sector_ma60) & breadth_valid\n        breadth60 = (breadth_up.sum(axis=1) / breadth_valid.sum(axis=1).replace(0, np.nan))\n        qqq_spy_rs90 = (qqq / qqq.shift(GROWTH_RS_LOOKBACK) - 1) - (spy / spy.shift(GROWTH_RS_LOOKBACK) - 1)\n        growth_return60 = growth_prices / growth_prices.shift(GROWTH_RANK_LOOKBACK) - 1\n        growth_ma60 = growth_prices.rolling(60, min_periods=60).mean()\n        growth_ma40 = growth_prices.rolling(GROWTH_EXIT_MA, min_periods=GROWTH_EXIT_MA).mean()\n        shadow_ma20 = sector_prices.rolling(SHADOW_52W_SELL_MA, min_periods=SHADOW_52W_SELL_MA).mean()\n\n        # 52W 잔여 QQQ용 단기 변동성 충격배율\n        qqq_daily_returns = qqq.pct_change(fill_method=None)\n        qqq_vol20_annual = qqq_daily_returns.rolling(\n            QQQ_FILL_VOL_WINDOW,\n            min_periods=QQQ_FILL_VOL_WINDOW\n        ).std() * np.sqrt(252)\n        qqq_vol20_normal_median = qqq_vol20_annual.shift(\n            QQQ_FILL_VOL_SKIP_RECENT\n        ).rolling(\n            QQQ_FILL_VOL_BASE_LOOKBACK,\n            min_periods=QQQ_FILL_VOL_MIN_HISTORY\n        ).median()\n        qqq_vol20_shock_ratio = (\n            qqq_vol20_annual\n            / qqq_vol20_normal_median.replace(0.0, np.nan)\n        )\n\n        # 성장 ETF별 충격배율: QQQ 공통변동성이 아닌 각 투자대상 자체 변동성\n        growth_vol20 = growth_prices.pct_change(fill_method=None).rolling(\n            QQQ_FILL_VOL_WINDOW, min_periods=QQQ_FILL_VOL_WINDOW\n        ).std() * np.sqrt(252)\n        growth_vol_normal = growth_vol20.shift(QQQ_FILL_VOL_SKIP_RECENT).rolling(\n            QQQ_FILL_VOL_BASE_LOOKBACK, min_periods=QQQ_FILL_VOL_MIN_HISTORY\n        ).median()\n        growth_vol_shock_ratio = growth_vol20 / growth_vol_normal.replace(0.0, np.nan)\n\n        def growth_target_weights(signal_date, selected):\n            # 조건 미충족 또는 충격배율 계산 불가 시 기존처럼 선정 ETF 100%\n            row = growth_vol_shock_ratio.loc[signal_date].reindex(GROWTH_ETFS)\n            shock_count = int((row >= GROWTH_VOL_SHOCK_THRESHOLD).sum())\n            target = pd.Series(0.0, index=asset_names, dtype=float)\n            if selected != "QQQ" and shock_count >= GROWTH_VOL_SHOCK_MIN_COUNT:\n                target.at[selected] = GROWTH_VOL_ON_SHOCK\n                target.at["QQQ"] = 1.0 - GROWTH_VOL_ON_SHOCK\n            else:\n                target.at[selected] = 1.0\n            return target, shock_count\n\n        # MA 민감도 테스트에서 변경된 지역변수에 의존하지 않도록\n        # 기본 MA20 순수 52W 결과를 사용하여 Weak Regime을 다시 고정한다.\n        original_pure52w = baseline_result["Equity"]\n        # 순수 52W FIXED의 과거 확정 NAV와 QQQ의 60D 상대성과.\n        # 두 시계열 모두 신호일 당시 이미 확정된 값만 사용한다.\n        # 아래 성장 모드 조건은 QQQ-SPY 90D 우위가 전제이며,\n        # 기존 Breadth 조건 OR 이 상대성과 +5%p 중 하나를 충족하면 허용.\n        pure52w_60d = (original_pure52w / original_pure52w.shift(QQQ_52W_RS_LOOKBACK) - 1)\n        qqq_60d = (qqq / qqq.shift(QQQ_52W_RS_LOOKBACK) - 1)\n        qqq_vs_pure52w_60d = qqq_60d - pure52w_60d\n\n        def growth_market_signal(signal_date):\n            rs90 = qqq_spy_rs90.at[signal_date]\n            br = breadth60.at[signal_date]\n            rs60 = qqq_vs_pure52w_60d.at[signal_date]\n            return bool(\n                pd.notna(rs90) and rs90 > 0 and (\n                    (pd.notna(br) and br < BREADTH_THRESHOLD) or\n                    (pd.notna(rs60) and rs60 > QQQ_52W_RS_THRESHOLD)\n                )\n            )\n        pure20 = original_pure52w / original_pure52w.shift(WEAK_LOOKBACK) - 1\n        fixed_weak_spy = pure20 - (spy / spy.shift(WEAK_LOOKBACK) - 1)\n        fixed_weak_qqq = pure20 - (qqq / qqq.shift(WEAK_LOOKBACK) - 1)\n\n        def choose_growth(signal_date, excluded=None, extra_ma40=False):\n            excluded = set(excluded or [])\n            qqq_ret = growth_return60.at[signal_date, "QQQ"]\n            if pd.isna(qqq_ret):\n                return "QQQ"\n            candidates = []\n            for name in growth_names:\n                if name == "QQQ" or name in excluded:\n                    continue\n                ret = growth_return60.at[signal_date, name]\n                close = growth_prices.at[signal_date, name]\n                ma60 = growth_ma60.at[signal_date, name]\n                if pd.isna(ret) or pd.isna(close) or pd.isna(ma60):\n                    continue\n                if ret <= qqq_ret + GROWTH_EXCESS_MARGIN or close <= ma60:\n                    continue\n                if extra_ma40:\n                    ma40 = growth_ma40.at[signal_date, name]\n                    if pd.isna(ma40) or close <= ma40:\n                        continue\n                candidates.append((float(ret), name))\n            return max(candidates)[1] if candidates else "QQQ"\n\n        def growth_ma40_two_day_exit(name, date_pos):\n            if name not in growth_names or name == "QQQ" or date_pos < 2:\n                return False\n            # date_pos 는 \'신호일\'의 정수 인덱스다.\n            for k in range(GROWTH_EXIT_CONFIRM):\n                dt = dates[date_pos - k]\n                p = growth_prices.at[dt, name]\n                ma = growth_ma40.at[dt, name]\n                if pd.isna(p) or pd.isna(ma) or not (p < ma):\n                    return False\n            return True\n\n        # 새 전략의 shadow 52W 는 매일 별도 유지. 성장모드에서도 추적하여\n        # 다시 52W 모드로 전환할 때 당시 시점의 실제 신호만 사용한다.\n        shadow = pd.Series(0.0, index=sector_cols, dtype=float)\n        shadow_origin = {}\n        actual = pd.Series(0.0, index=asset_names, dtype=float)\n        equity = pd.Series(1.0, index=dates, dtype=float)\n        turnover_series = pd.Series(0.0, index=dates, dtype=float)\n        mode = "WARMUP"\n        growth_holding = "QQQ"\n        last_mode_switch_i = -999999\n        last_growth_pick_i = -999999\n        trade_log = []\n        daily_log = []\n        first_signal_pos = max(HIGH_LOOKBACK, RS_LOOKBACK, SHADOW_52W_SELL_MA)\n\n        for i in range(1, len(dates)):\n            date = dates[i]\n            signal_date = dates[i - 1]\n            day_return = asset_daily_returns.loc[date].reindex(asset_names)\n            # 1) 오늘 장 마감까지는 어제 종가 기준 기존 포지션만 수익 발생.\n            #    따라서 당일 종가 신호로 오늘의 수익을 미리 얻지 않는다.\n            old_total = float(actual.sum())\n            gross = 1.0 + float((actual * day_return.fillna(0.0)).sum())\n            if gross <= 0:\n                raise RuntimeError(f"전략 NAV 오류: {date.date()}")\n            equity.at[date] = equity.iloc[i-1] * gross\n            actual = actual * (1.0 + day_return.fillna(0.0)) / gross\n\n            shadow_return = sector_returns.loc[date].reindex(sector_cols).fillna(0.0)\n            shadow_gross = 1.0 + float((shadow * shadow_return).sum())\n            if shadow_gross <= 0:\n                raise RuntimeError(f"52W shadow NAV 오류: {date.date()}")\n            shadow = shadow * (1 + shadow_return) / shadow_gross\n            exec_reason = "유지"\n            mode_switched = False\n\n            if i - 1 >= first_signal_pos:\n                # 2) t-1 종가로 만들어진 52W 신호를 t 종가에 그림자 포트에 체결.\n                sold = [t for t in shadow.index[shadow > EPS]\n                        if pd.notna(shadow_ma20.at[signal_date, t])\n                        and sector_prices.at[signal_date, t] < shadow_ma20.at[signal_date, t]]\n                for t in sold:\n                    shadow.at[t] = 0.0\n                    shadow_origin.pop(t, None)\n                remaining = list(shadow.index[shadow > EPS])\n                weak = (pd.notna(fixed_weak_spy.at[signal_date])\n                        and pd.notna(fixed_weak_qqq.at[signal_date])\n                        and fixed_weak_spy.at[signal_date] <= WEAK_THRESHOLD\n                        and fixed_weak_qqq.at[signal_date] <= WEAK_THRESHOLD)\n                if weak:\n                    candidates = [t for t in sector_cols\n                                  if t not in remaining and t not in sold\n                                  and bool(rotation_b_signal.at[signal_date, t])]\n                    candidates.sort(key=lambda t: (\n                        -float(rot_rank_improve_10d.at[signal_date, t]),\n                        -float(rot_rs_5d.at[signal_date, t]),\n                        float(rot_rs20_rank.at[signal_date, t])))\n                    shadow_new_origin = "ROTATION_B"\n                else:\n                    rs_ranked = relative_momentum.loc[signal_date].dropna().sort_values(ascending=False)\n                    candidates = [t for t in rs_ranked.head(RS_TOP_N).index\n                                  if t not in remaining and t not in sold\n                                  and bool(breakout_signal.at[signal_date, t])]\n                    shadow_new_origin = "52W"\n                used_groups = {GROUP_MAP[t] for t in remaining}\n                slots = MAX_HOLDINGS - len(remaining)\n                for t in candidates:\n                    if slots <= 0:\n                        break\n                    group = GROUP_MAP[t]\n                    if USE_GROUP_LIMIT and group in used_groups:\n                        continue\n                    new_w = min(MAX_WEIGHT_PER_ETF, max(0.0, 1.0 - float(shadow.sum())))\n                    if new_w <= EPS:\n                        break\n                    shadow.at[t] = new_w\n                    shadow_origin[t] = shadow_new_origin\n                    used_groups.add(group)\n                    slots -= 1\n                if float(shadow.sum()) > 1.0 + 1e-8:\n                    raise RuntimeError("52W 그림자 포트폴리오 비중 100% 초과")\n\n                # 3) 같은 신호일 종가의 시장상태로 성장/52W 모드를 선택.\n                is_growth = growth_market_signal(signal_date)\n                want_mode = "GROWTH" if is_growth else "52W"\n                if mode == "WARMUP" or (want_mode != mode and i - last_mode_switch_i >= MODE_MIN_HOLD_DAYS):\n                    mode_switched = mode != want_mode\n                    mode = want_mode\n                    last_mode_switch_i = i\n                    exec_reason = "시장 모드 전환" if mode_switched else "시장 모드 시작"\n                    if mode == "GROWTH":\n                        growth_holding = choose_growth(signal_date)\n                        last_growth_pick_i = i\n\n                if mode == "GROWTH":\n                    if not mode_switched:\n                        if growth_ma40_two_day_exit(growth_holding, i - 1):\n                            old = growth_holding\n                            growth_holding = choose_growth(signal_date,\n                                                           excluded={old}, extra_ma40=True)\n                            last_growth_pick_i = i\n                            exec_reason = f"{old} MA40 2일 이탈 교체"\n                        elif i - last_growth_pick_i >= GROWTH_REVIEW_INTERVAL:\n                            growth_holding = choose_growth(signal_date)\n                            last_growth_pick_i = i\n                            exec_reason = "성장 ETF 60거래일 정기 재선정"\n                    desired, growth_shock_count = growth_target_weights(signal_date, growth_holding)\n                    if growth_holding != "QQQ" and growth_shock_count >= GROWTH_VOL_SHOCK_MIN_COUNT:\n                        exec_reason = f"성장 ETF 변동성 충격 {growth_shock_count}/4: {growth_holding} 50% + QQQ 50%"\n                else:\n                    # 원본 52W/RotationB 후보 및 MA20 매도 체계 유지.\n                    # 성장 ETF QQQ는 남는 비중을 채우되,\n                    # QQQ 20일 변동성 충격배율이 2배 이상이면 잔여비중의 50%만 채운다.\n                    desired = pd.Series(0.0, index=asset_names, dtype=float)\n                    desired.loc[sector_cols] = shadow\n                    residual = max(0.0, 1.0 - float(shadow.sum()))\n                    qqq_vol_ratio = qqq_vol20_shock_ratio.at[signal_date]\n                    qqq_fill_ratio = (\n                        QQQ_FILL_ON_SHOCK\n                        if pd.notna(qqq_vol_ratio)\n                        and qqq_vol_ratio >= QQQ_FILL_VOL_SHOCK_THRESHOLD\n                        else 1.0\n                    )\n                    desired.at["QQQ"] = residual * qqq_fill_ratio\n                    if (\n                        qqq_fill_ratio < 1.0\n                        and exec_reason == "유지"\n                        and residual > EPS\n                    ):\n                        exec_reason = "52W QQQ 변동성 충격 제한"\n\n                # 4) 비중 차이가 1.5%p 이내면 매매 생략.\n                #    단, 시장 전환이나 청산 필요 시 밴드 적용 없이 교체.\n                delta = desired - actual\n                must_sell = any(actual.at[t] > EPS and desired.at[t] <= EPS\n                                for t in asset_names)\n                if mode_switched or must_sell or float(delta.abs().max()) >= REBALANCE_BAND:\n                    before = actual.copy()\n                    trade_amount = float((desired - before).abs().sum())\n                    if trade_amount > EPS:\n                        # t 종가 거래 비용만 현재 NAV에서 차감.\n                        equity.at[date] *= max(0.0, 1.0 - TRANSACTION_COST * trade_amount)\n                        turnover_series.at[date] = trade_amount\n                        for t in asset_names:\n                            amount = float(desired.at[t] - before.at[t])\n                            if abs(amount) <= EPS:\n                                continue\n                            trade_log.append({\n                                "Signal_Date": signal_date,\n                                "Execution_Date": date,\n                                "Mode": mode,\n                                "Ticker": t,\n                                "Action": "BUY" if amount > 0 else "SELL",\n                                "Trade_Weight": amount,\n                                "Reason": exec_reason if exec_reason != "유지" else "52W/QQQ 구성 변경",\n                                "Breadth60": breadth60.at[signal_date],\n                                "QQQ_SPY_RS90": qqq_spy_rs90.at[signal_date],\n                            })\n                        actual = desired\n\n            exposure = float(actual.sum())\n            if exposure > 1.0 + 1e-8 or exposure < -1e-8:\n                raise RuntimeError(f"전략 비중 오류: {date.date()}, {exposure:.4f}")\n            daily_log.append({\n                "Date": date, "Signal_Date": signal_date, "Mode": mode,\n                "Growth_ETF": growth_holding if mode == "GROWTH" else "",\n                "Breadth60": breadth60.at[signal_date],\n                "QQQ_SPY_RS90": qqq_spy_rs90.at[signal_date],\n                "52W_Weak_Rotation": bool(weak) if i-1 >= first_signal_pos else False,\n                "Invested_Exposure": exposure,\n                "Cash_Exposure": max(0.0, 1.0 - exposure),\n                "Holdings": " | ".join(f"{t}:{w:.2%}" for t, w in actual[actual > EPS].items()),\n                "Turnover": turnover_series.at[date],\n                "NAV": equity.at[date],\n            })\n\n        # 원본 결과는 독립 유지. 새 개선전략 성과/거래만 별도 추가한다.\n        # 최초 업로드 데이터부터 지표를 계산하되, 252거래일 신고가 계산에\n        # 필요한 사전 관측기간을 확보한 이후 첫 운용 가능일을 성과 시작일로 사용.\n        # 2022-01-03 하드코딩 제거: 2018년 말 데이터도 워밍업에 활용.\n        eval_start = dates[first_signal_pos + 1]\n        print(f"[개선전략 평가] 원천데이터 시작: {dates[0].date()} | "\n              f"신호 준비: {first_signal_pos}거래일 | "\n              f"최초 성과반영: {eval_start.date()} | "\n              f"마지막: {dates[-1].date()}")\n        nav_start_pos = dates.get_loc(eval_start)\n        prev_close_pos = max(0, nav_start_pos - 1)\n        nav_base = float(equity.iloc[prev_close_pos])\n        new_curve = equity.loc[eval_start:] / nav_base\n        spy_curve = (spy.loc[eval_start:] / float(spy.iloc[prev_close_pos]))\n        qqq_curve = (qqq.loc[eval_start:] / float(qqq.iloc[prev_close_pos]))\n        orig52w_curve = final_result["Equity"].loc[eval_start:] / float(final_result["Equity"].iloc[prev_close_pos])\n\n        result_summary = pd.DataFrame([\n            {"Strategy": "개선 52W + 성장 ETF + MA40(2일)", **calc_stats(new_curve)},\n            {"Strategy": "원본 52W + Rotation_B MA20", **calc_stats(orig52w_curve)},\n            {"Strategy": "QQQ Buy & Hold", **calc_stats(qqq_curve)},\n            {"Strategy": "SPY Buy & Hold", **calc_stats(spy_curve)},\n        ])\n        result_yearly = pd.concat([\n            yearly_return(new_curve).rename("개선_52W_성장ETF"),\n            yearly_return(orig52w_curve).rename("원본_52W_RotationB"),\n            yearly_return(qqq_curve).rename("QQQ"),\n            yearly_return(spy_curve).rename("SPY"),\n        ], axis=1)\n        result_daily = pd.DataFrame(daily_log).set_index("Date")\n        result_trades = pd.DataFrame(trade_log, columns=[\n            "Signal_Date", "Execution_Date", "Mode", "Ticker", "Action",\n            "Trade_Weight", "Reason", "Breadth60", "QQQ_SPY_RS90"])\n        result_weights = actual[actual > EPS].sort_values(ascending=False).rename("Weight").to_frame()\n        result_weights.index.name = "Ticker"\n        result_config = pd.DataFrame([\n            ("시장 분류", "QQQ 90D > SPY 90D & (Breadth60 < 65% 또는 QQQ 60D - 순수52W 60D > +5%p) → 성장, 나머지 52W"),\n            ("시장 모드 최소유지", "15거래일"),\n            ("성장 ETF 후보", "QQQ, SOXX, XLK, XLC"),\n            ("ETF 선택", "60D QQQ 대비 +5%p 초과 & MA60 위, 최고 1개; 없으면 QQQ"),\n            ("성장 ETF 정기 재선정", "60거래일마다"),\n            ("성장 ETF 이탈 매도", "SOXX/XLK/XLC MA40 아래 종가 2거래일 연속 → 대체 ETF"),\n            ("52W", "RS126 상위20 + 252D 최고가, 4개/25%, MA20, Rotation B, 그룹제한"),\n            ("52W 잔여 자금", "평시 QQQ 100% 배정 / QQQ 20일 변동성 충격배율 2.0배 이상이면 잔여비중의 50%만 QQQ, 나머지 현금"),\n            ("리밸런싱 밴드", "목표비중 최대차 1.5%p 미만이면 정기 리밸런싱 생략"),\n            ("체결·수익", "신호일 t 종가 → t+1 종가 주문 → t+2일부터 신규 보유 수익"),\n            ("거래비용", f"거래금액당 {TRANSACTION_COST:.1%} (편도), 세금·슬리피지 제외"),\n            ("주의", "과거 자료로 선택한 규칙. 원본 MA20 성과와 체결시점이 달라 직접 비교 주의"),\n        ], columns=["항목", "설정"])\n\n        # 최신 종가 신호는 이미 체결된 포지션과 구분하여 제시한다.\n        # 아래는 기존 로직과 같은 규칙으로 미래 거래일 주문 \'예정 비중\'만 계산한다.\n        # 미래 일자 가격, 다음날 수익률, 미확인 시가 등은 사용하지 않는다.\n        last_close = dates[-1]\n        next_exec_i = len(dates)\n        live_shadow = shadow.copy()\n        live_origins = shadow_origin.copy()\n        live_sold = [t for t in live_shadow.index[live_shadow > EPS]\n                     if pd.notna(shadow_ma20.at[last_close, t])\n                     and sector_prices.at[last_close, t] < shadow_ma20.at[last_close, t]]\n        for t in live_sold:\n            live_shadow.at[t] = 0.0\n            live_origins.pop(t, None)\n        live_remaining = list(live_shadow.index[live_shadow > EPS])\n        live_weak = (pd.notna(fixed_weak_spy.at[last_close])\n                     and pd.notna(fixed_weak_qqq.at[last_close])\n                     and fixed_weak_spy.at[last_close] <= WEAK_THRESHOLD\n                     and fixed_weak_qqq.at[last_close] <= WEAK_THRESHOLD)\n        if live_weak:\n            live_candidates = [t for t in sector_cols\n                               if t not in live_remaining and t not in live_sold\n                               and bool(rotation_b_signal.at[last_close, t])]\n            live_candidates.sort(key=lambda t: (\n                -float(rot_rank_improve_10d.at[last_close, t]),\n                -float(rot_rs_5d.at[last_close, t]),\n                float(rot_rs20_rank.at[last_close, t])))\n        else:\n            live_rs = relative_momentum.loc[last_close].dropna().sort_values(ascending=False)\n            live_candidates = [t for t in live_rs.head(RS_TOP_N).index\n                               if t not in live_remaining and t not in live_sold\n                               and bool(breakout_signal.at[last_close, t])]\n        live_used_groups = {GROUP_MAP[t] for t in live_remaining}\n        live_slots = MAX_HOLDINGS - len(live_remaining)\n        for t in live_candidates:\n            if live_slots <= 0:\n                break\n            grp = GROUP_MAP[t]\n            if USE_GROUP_LIMIT and grp in live_used_groups:\n                continue\n            wt = min(MAX_WEIGHT_PER_ETF, max(0.0, 1.0 - float(live_shadow.sum())))\n            if wt <= EPS:\n                break\n            live_shadow.at[t] = wt\n            live_used_groups.add(grp)\n            live_slots -= 1\n\n        growth_signal_latest = growth_market_signal(last_close)\n        live_want_mode = "GROWTH" if growth_signal_latest else "52W"\n        live_mode = mode\n        live_reason = "기존 포지션 유지"\n        live_mode_switched = False\n        if mode == "WARMUP" or (live_want_mode != mode\n                                and next_exec_i - last_mode_switch_i >= MODE_MIN_HOLD_DAYS):\n            live_mode = live_want_mode\n            live_mode_switched = live_mode != mode\n            live_reason = "시장 모드 전환" if live_mode_switched else "시장 모드 시작"\n        live_growth = growth_holding\n        if live_mode == "GROWTH":\n            if live_mode_switched:\n                live_growth = choose_growth(last_close)\n            elif growth_ma40_two_day_exit(live_growth, len(dates) - 1):\n                old_growth = live_growth\n                live_growth = choose_growth(last_close, excluded={old_growth}, extra_ma40=True)\n                live_reason = f"{old_growth} MA40 2일 연속 이탈: {live_growth} 후보"\n            elif next_exec_i - last_growth_pick_i >= GROWTH_REVIEW_INTERVAL:\n                live_growth = choose_growth(last_close)\n                live_reason = "성장 ETF 60거래일 정기 재선정"\n            live_desired, live_growth_shock_count = growth_target_weights(last_close, live_growth)\n            if live_growth != "QQQ" and live_growth_shock_count >= GROWTH_VOL_SHOCK_MIN_COUNT:\n                live_reason = f"성장 ETF 변동성 충격 {live_growth_shock_count}/4: {live_growth} 50% + QQQ 50%"\n        else:\n            live_desired = pd.Series(0.0, index=asset_names, dtype=float)\n            live_desired.loc[sector_cols] = live_shadow\n            live_residual = max(0.0, 1.0 - float(live_shadow.sum()))\n            live_qqq_vol_ratio = qqq_vol20_shock_ratio.at[last_close]\n            live_qqq_fill_ratio = (\n                QQQ_FILL_ON_SHOCK\n                if pd.notna(live_qqq_vol_ratio)\n                and live_qqq_vol_ratio >= QQQ_FILL_VOL_SHOCK_THRESHOLD\n                else 1.0\n            )\n            live_desired.at["QQQ"] = live_residual * live_qqq_fill_ratio\n            if live_qqq_fill_ratio < 1.0 and live_residual > EPS:\n                live_reason = "52W QQQ 변동성 충격 제한"\n\n        live_delta = live_desired - actual\n        live_must_sell = any(actual.at[t] > EPS and live_desired.at[t] <= EPS\n                             for t in asset_names)\n        live_order_required = bool(live_mode_switched or live_must_sell\n                                   or float(live_delta.abs().max()) >= REBALANCE_BAND)\n        live_exec_target = live_desired if live_order_required else actual.copy()\n        live_orders = []\n        for t in asset_names:\n            change = float(live_exec_target.at[t] - actual.at[t])\n            if abs(change) <= EPS:\n                continue\n            live_orders.append({\n                "Ticker": t, "Action": "BUY" if change > 0 else "SELL",\n                "Current_Weight": float(actual.at[t]),\n                "Target_Weight": float(live_exec_target.at[t]),\n                "Trade_Weight": change, "Reason": live_reason,\n            })\n        live_orders_df = pd.DataFrame(live_orders, columns=[\n            "Ticker", "Action", "Current_Weight", "Target_Weight", "Trade_Weight", "Reason"])\n        positions_df = pd.DataFrame({\n            "현재비중": actual,\n            "신호목표비중": live_desired,\n            "다음거래일_실행예정비중": live_exec_target,\n        })\n        positions_df = positions_df.loc[\n            positions_df.abs().max(axis=1) > EPS].sort_values("현재비중", ascending=False)\n        positions_df.index.name = "Ticker"\n        live_status = {\n            "asof": last_close,\n            "current_mode": mode,\n            "next_mode": live_mode,\n            "next_growth_etf": live_growth if live_mode == "GROWTH" else "",\n            "growth_signal": growth_signal_latest,\n            "breadth60": float(breadth60.at[last_close]),\n            "qqq_spy_rs90": float(qqq_spy_rs90.at[last_close]),\n            "qqq_52w_rs60": float(qqq_vs_pure52w_60d.at[last_close]),\n            "weak_rotation": bool(live_weak),\n            "reason": live_reason,\n            "has_order": bool(not live_orders_df.empty),\n            "execution_assumption": "오늘 종가 신호 확인 후 다음 거래일 종가 주문 가정",\n        }\n\n        return {\n            "Summary": result_summary, "Yearly": result_yearly,\n            "Daily": result_daily, "Trades": result_trades,\n            "Final_Weights": result_weights, "Config": result_config,\n            "Equity": equity, "Turnover": turnover_series,\n            "Live_Status": live_status,\n            "Live_Positions": positions_df,\n            "Live_Orders": live_orders_df,\n        }\n\n    enhanced_52w_result = run_enhanced_52w_growth()\n\n    return locals()\n'
US_ETF_RELATIVE_FILE_SRC = 'def run_relative_strength(uploaded_prices, shared_names):\n    # ----------------------------\n    # 1. 라이브러리 설치 (Google Colab 전용)\n    # ----------------------------\n\n    # ----------------------------\n    # 2. 라이브러리 임포트\n    # ----------------------------\n\n    import pandas as pd\n    import numpy as np\n    display = globals().get("display", lambda *args, **kwargs: None)\n    import matplotlib.pyplot as plt\n\n    # ----------------------------\n    # 3. 산업별 ETF 정의\n    # ----------------------------\n    industry_etfs = {\n\n        # ------------------------------------------------\n        # 1. 벤치마크\n        # ------------------------------------------------\n        "SPY": "S&P 500",\n\n        # ------------------------------------------------\n        # 2. 미국 기본 11개 섹터 (대표 ETF)\n        # ------------------------------------------------\n        "XLK": "Technology",\n        "VOX": "Communication Services",\n        "XLY": "Consumer Discretionary",\n        "XLP": "Consumer Staples",\n        "XLI": "Industrials",\n        "XLB": "Materials",\n        "XLE": "Energy",\n        "XLF": "Financials",\n        "XLV": "Health Care",\n        "XLU": "Utilities",\n\n        # ------------------------------------------------\n        # 3. 테크 / 반도체 / 인터넷 / 클라우드\n        # ------------------------------------------------\n        "IGV": "Software",\n        "SOXX": "Semiconductors",\n        "XSD": "Semiconductors - Equal Weight",\n        "PSI": "Semiconductors - Dynamic",\n        "SKYY": "Cloud Computing",\n        "FDN": "Internet",\n        "PNQI": "Internet NASDAQ",\n        "SOCL": "Social Media",\n        "QTEC": "Tech - NASDAQ Equal Weight",\n        "TDIV": "Tech Dividend",\n\n        # ------------------------------------------------\n        # 4. 에너지 / 오일·가스 / MLP / 우라늄\n        # ------------------------------------------------\n        "XOP": "Oil & Gas Exploration",\n        "OIH": "Oil Services",\n        "IEZ": "Oil Equipment & Services",\n        "XES": "Oil & Gas Services",\n        "FCG": "Natural Gas",\n        "AMLP": "MLP Energy Infrastructure",\n        "MLPX": "MLP & Energy Infra",\n        "EMLP": "North American Energy Infra",\n        "ENFR": "Energy Infrastructure",\n        "URA": "Uranium",\n        "NLR": "Nuclear Energy",\n\n        # ------------------------------------------------\n        # 5. 금융 / 은행 / 보험 / 브로커 / BDC / PE\n        # ------------------------------------------------\n        "KBE": "Banks",\n        "KRE": "Regional Banks",\n        "IAI": "Broker-Dealers & Exchanges",\n        "KIE": "Insurance",\n        "IXG": "Global Financials",\n        "BIZD": "Business Development Companies",\n        "PSP": "Listed Private Equity",\n\n        # ------------------------------------------------\n        # 6. 헬스케어 / 의료기기 / 바이오\n        # ------------------------------------------------\n        "XBI": "Biotech Equal Weight",\n        "IBB": "Biotechnology",\n        "IHI": "Medical Devices",\n        "XHE": "Health Care Equipment",\n        "IHF": "Health Care Providers",\n        "XHS": "Health Care Services",\n        "IHE": "Pharmaceuticals",\n        "PJP": "Pharma Dynamic",\n        "ARKG": "Genomic Revolution",\n        "GNOM": "Genomics & Biotechnology",\n\n        # ------------------------------------------------\n        # 7. 소비 / 리테일 / 주택 / 레저\n        # ------------------------------------------------\n        "XRT": "Retail",\n        "XHB": "Homebuilders",\n        "ITB": "Home Construction",\n        "PEJ": "Leisure & Entertainment",\n        "PBJ": "Food & Beverage",\n        "RXI": "Global Consumer Discretionary",\n        "CHIQ": "China Consumer",\n        "ECON": "Emerging Markets Consumer",\n        "INCO": "India Consumer",\n\n        # ------------------------------------------------\n        # 8. 산업 / 방산 / 운송 / 인프라 / 워터\n        # ------------------------------------------------\n        "ITA": "Aerospace & Defense",\n        "PPA": "Defense & Aerospace",\n        "XAR": "Aerospace & Defense Equal Weight",\n        "IYT": "Transportation",\n        "XTN": "Transportation Equal Weight",\n        "TOLZ": "Global Infrastructure",\n        "GII": "Global Infrastructure SPDR",\n        "EMIF": "Emerging Markets Infrastructure",\n        "CGW": "Global Water",\n        "FIW": "Water Resources",\n        "AIRR": "American Industrial Renaissance",\n\n        # ------------------------------------------------\n        # 9. 소재 / 자원 / 광물 / 금·은 / 농업\n        # ------------------------------------------------\n        "GNR": "Natural Resources",\n        "GUNR": "Global Upstream Natural Resources",\n        "HAP": "Natural Resources Producers",\n        "GDX": "Gold Miners",\n        "GDXJ": "Junior Gold Miners",\n        "SGDM": "Gold Miners - Sprott",\n        "SIL": "Silver Miners",\n        "SILJ": "Junior Silver Miners",\n        "SLVP": "Global Silver Miners",\n        "SLX": "Steel",\n        "COPX": "Copper Miners",\n        "REMX": "Rare Earth & Strategic Metals",\n        "PICK": "Global Metal & Mining",\n        "MOO": "Agribusiness",\n        "VEGI": "Agriculture Producers",\n        "WOOD": "Global Timber Forestry",\n        "CUT": "Timber & Forestry",\n\n        # ------------------------------------------------\n        # 10. 클린에너지 / 재생 / 그리드\n        # ------------------------------------------------\n        "ICLN": "Global Clean Energy",\n        "PBW": "Clean Energy - WilderHill",\n        "PBD": "Global Clean Energy",\n        "TAN": "Solar Energy",\n        "FAN": "Wind Energy",\n        "QCLN": "Clean Energy NASDAQ",\n        "GRID": "Smart Grid",\n\n        # ------------------------------------------------\n        # 11. 커뮤니케이션 / 글로벌 통신\n        # ------------------------------------------------\n        "IYZ": "Telecom",\n        "XTL": "Telecom SPDR",\n        "IXP": "Global Communication Services",\n\n        # ------------------------------------------------\n        # 12. 기타 테마\n        # ------------------------------------------------\n        "LIT": "Lithium & Battery Tech",\n        "SEA": "Shipping & Cargo",\n        "CARZ": "Global Auto",\n        "UFO": "Space & Satellite",\n        "ROBO" : "Robotics&Automation ETF"\n    }\n\n    industry_etfs = {t: shared_names.get(t, industry_etfs.get(t, t)) for t in uploaded_prices.columns if t != "QQQ"}\n    etf_list = list(industry_etfs.keys())\n\n    # ----------------------------\n    # 4. 데이터 다운로드 (250일 계산 안정화 위해 3년 권장)\n    # ----------------------------\n    data = uploaded_prices.reindex(columns=etf_list).copy().sort_index()\n\n    if \'SPY\' not in data.columns:\n        raise ValueError("SPY 데이터가 없습니다. 네트워크/티커 문제를 확인하세요.")\n    spy = data[\'SPY\']\n\n    # ----------------------------\n    # 5. Mansfield RS 계산 함수 (6개월 = 126거래일)\n    # ----------------------------\n    def compute_mansfield_rs(price_series, benchmark_series, ma_period):\n        relative = price_series / benchmark_series\n        ma = relative.rolling(window=ma_period, min_periods=ma_period).mean()\n        return ((relative / ma) - 1) * 100\n\n    def normalize_to_100_scale(x, scale=12):\n        return 100 * (1 / (1 + np.exp(-x / scale)))\n\n    # ----------------------------\n    # 6. RS 계산 실행 (6개월 = 126거래일)\n    # ----------------------------\n    RS_WINDOWS = [126]\n    mansfield_rows = []\n\n    for ticker in etf_list:\n        if ticker == "SPY":\n            continue\n        if ticker not in data.columns:\n            continue\n\n        try:\n            price = data[ticker].dropna()\n            aligned = pd.concat([price, spy], axis=1, join=\'inner\')\n            aligned.columns = [\'etf\', \'spy\']\n\n            latest = {}\n            for win in RS_WINDOWS:\n                if len(aligned) >= win:\n                    rs_series = compute_mansfield_rs(aligned[\'etf\'], aligned[\'spy\'], ma_period=win).dropna()\n                    if not rs_series.empty:\n                        raw = float(rs_series.iloc[-1])\n                        latest[f"RS_{win}d"] = round(raw, 2)\n                        latest[f"Norm_RS_{win}d"] = round(normalize_to_100_scale(raw), 2)\n\n            raw_keys = [k for k in latest if k.startswith("RS_") and k.endswith("d")]\n            if not raw_keys:\n                continue\n\n            raw_values = [latest[k] for k in raw_keys]\n            rs_avg = round(sum(raw_values) / len(raw_values), 2)\n            norm_rs_avg = round(normalize_to_100_scale(rs_avg), 2)\n\n            row = {\n                "Ticker": ticker,\n                "Industry": industry_etfs.get(ticker, ""),\n                "RS_126d": np.nan,\n                "Norm_RS_126d": np.nan,\n                "RS_avg": rs_avg,\n                "Norm_RS_avg": norm_rs_avg,\n            }\n            for win in RS_WINDOWS:\n                if f"RS_{win}d" in latest:\n                    row[f"RS_{win}d"] = latest[f"RS_{win}d"]\n                    row[f"Norm_RS_{win}d"] = latest[f"Norm_RS_{win}d"]\n\n            mansfield_rows.append(row)\n\n        except Exception:\n            continue\n\n    mansfield_df = pd.DataFrame(mansfield_rows).sort_values(by="Norm_RS_avg", ascending=False)\n\n    print("\\n📌 Mansfield RS 6개월(126거래일) 결과 (Norm_RS_avg 내림차순):")\n    display(mansfield_df)\n\n    mansfield_df_70 = mansfield_df[mansfield_df["Norm_RS_avg"] >= 70].copy()\n    if mansfield_df_70.empty:\n        print("\\n🚫 Normalized 6개월 RS ≥ 70 조건을 만족하는 ETF가 없습니다. 상위 10개를 보여드립니다:")\n        display(mansfield_df.head(10))\n    else:\n        print("\\n📌 Normalized 6개월 RS ≥ 70 (필터링):")\n    display(mansfield_df_70)\n\n    # ------------------------------------------------------------\n    # 6개월 절대수익률 + SPY 대비 6개월 상대수익률\n    # ------------------------------------------------------------\n    LOOKBACK_6M = 126\n\n    return_6m = (\n        data / data.shift(LOOKBACK_6M) - 1\n    )\n\n    spy_return_6m = return_6m["SPY"]\n\n    relative_return_6m = return_6m.sub(\n        spy_return_6m,\n        axis=0\n    )\n\n    latest_6m_date = return_6m.dropna(how="all").index[-1]\n\n    six_month_summary = pd.DataFrame({\n        "Ticker": [t for t in data.columns if t != "SPY"],\n    })\n\n    six_month_summary["Industry"] = six_month_summary["Ticker"].map(\n        industry_etfs\n    )\n\n    six_month_summary["6M_Return"] = six_month_summary["Ticker"].map(\n        return_6m.loc[latest_6m_date]\n    )\n\n    six_month_summary["6M_RS_vs_SPY"] = six_month_summary["Ticker"].map(\n        relative_return_6m.loc[latest_6m_date]\n    )\n\n    six_month_summary = (\n        six_month_summary\n        .dropna(subset=["6M_Return", "6M_RS_vs_SPY"])\n        .sort_values("6M_RS_vs_SPY", ascending=False)\n        .reset_index(drop=True)\n    )\n\n    six_month_summary.index = six_month_summary.index + 1\n    six_month_summary.index.name = "Rank"\n\n    print(\n        f"\\n📌 기준일 {latest_6m_date.date()} "\n        f"미국 ETF 6개월 수익률 및 SPY 대비 RS"\n    )\n\n    display(\n        six_month_summary.style.format({\n            "6M_Return": "{:.2%}",\n            "6M_RS_vs_SPY": "{:+.2%}",\n        })\n    )\n\n    # ----------------------------\n    # 7. 변동성 조정 모멘텀 계산 함수 (+ 이동평균선 이탈 필터)\n    #    ✅ FutureWarning 제거: pct_change(fill_method=None)\n    #    ✅ vol=0 안전장치\n    # ----------------------------\n    def calculate_risk_adjusted_momentum(\n        data,\n        period_6m=126,\n        last_n_days=10,\n        ma_filter_days=None,\n        top_n=20\n    ):\n        """\n        최근 6개월(126거래일) 누적수익률을\n        같은 기간 일간수익률 표준편차로 나눈 위험조정 모멘텀 점수.\n\n        score = 6개월 누적수익률 / 6개월 일간수익률 표준편차\n\n        ma_filter_days가 주어지면 해당 이동평균 하회 종목 제외.\n        """\n        daily_top_industries = {}\n        trading_days = data.index[-last_n_days:]\n\n        for day in trading_days:\n            end_idx = data.index.get_loc(day)\n            start_6m = max(0, end_idx - period_6m + 1)\n\n            window_6m = data.iloc[\n                start_6m:end_idx + 1\n            ]\n\n            if len(window_6m) < int(period_6m * 0.8):\n                daily_top_industries[day] = [None] * top_n\n                continue\n\n            # 6개월 누적수익률\n            returns_6m = (\n                window_6m.iloc[-1]\n                / window_6m.iloc[0]\n                - 1\n            )\n\n            # 6개월 일간수익률 변동성\n            daily_returns_6m = (\n                window_6m\n                .pct_change(fill_method=None)\n            )\n\n            vol_6m = (\n                daily_returns_6m\n                .std()\n                .replace(0, np.nan)\n            )\n\n            risk_adjusted_6m = (\n                returns_6m / vol_6m\n            )\n\n            # SPY는 벤치마크이므로 랭킹에서 제외\n            risk_adjusted_6m = risk_adjusted_6m.drop(\n                labels=["SPY"],\n                errors="ignore"\n            )\n\n            # 이동평균선 필터\n            if ma_filter_days is not None:\n                ma_ok = {}\n\n                for ticker in data.columns:\n                    if ticker == "SPY":\n                        continue\n\n                    series = (\n                        data[ticker]\n                        .iloc[:end_idx + 1]\n                        .dropna()\n                    )\n\n                    if len(series) < ma_filter_days:\n                        ma_ok[ticker] = False\n                    else:\n                        ma_value = (\n                            series\n                            .rolling(ma_filter_days)\n                            .mean()\n                            .iloc[-1]\n                        )\n\n                        ma_ok[ticker] = bool(\n                            series.iloc[-1] >= ma_value\n                        )\n\n                ma_ok = pd.Series(ma_ok)\n\n                risk_adjusted_6m = risk_adjusted_6m[\n                    ma_ok.reindex(\n                        risk_adjusted_6m.index\n                    ).fillna(False)\n                ]\n\n            risk_adjusted_6m = (\n                risk_adjusted_6m\n                .dropna()\n                .sort_values(ascending=False)\n            )\n\n            top_list = (\n                risk_adjusted_6m\n                .head(top_n)\n                .index\n                .tolist()\n            )\n\n            top_names = [\n                f"{ticker} ({industry_etfs.get(ticker, \'\')})"\n                for ticker in top_list\n            ]\n\n            top_names += [None] * max(\n                0,\n                top_n - len(top_names)\n            )\n\n            daily_top_industries[day] = top_names\n\n        df = pd.DataFrame.from_dict(\n            daily_top_industries,\n            orient="index",\n            columns=[\n                f"Top {i+1}"\n                for i in range(top_n)\n            ]\n        )\n\n        df.index.name = "Date"\n        return df\n\n    # ----------------------------\n    # 8. 모멘텀 결과 출력 (Top 20 기준)\n    # ----------------------------\n    print("\\n📌 6개월 변동성 조정 모멘텀 기준 상위 20 ETF (최근 10일 기준, 전체):")\n    momentum_df = calculate_risk_adjusted_momentum(data, last_n_days=10, top_n=20)\n    display(momentum_df)\n\n    print("\\n📌 6개월 변동성 조정 모멘텀 상위 20 ETF (10일선 이상):")\n    momentum_df_ma10 = calculate_risk_adjusted_momentum(data, last_n_days=10, ma_filter_days=10, top_n=20)\n    display(momentum_df_ma10)\n\n    print("\\n📌 6개월 변동성 조정 모멘텀 상위 20 ETF (20일선 이상):")\n    momentum_df_ma20 = calculate_risk_adjusted_momentum(data, last_n_days=10, ma_filter_days=20, top_n=20)\n    display(momentum_df_ma20)\n\n    print("\\n📌 6개월 변동성 조정 모멘텀 상위 20 ETF (60일선 이상):")\n    momentum_df_ma60 = calculate_risk_adjusted_momentum(data, last_n_days=10, ma_filter_days=60, top_n=20)\n    display(momentum_df_ma60)\n\n    # ============================================================\n    # 9. Sortino: 10일선 이상 기준만 계산\n    #    - ETR Comfort 출력/기존 11~12번 추가 분석은 삭제\n    #    - 최종 30일 초과 이격도 분석은 6개월 Sortino 10일선 이상 리스트 기준\n    # ============================================================\n\n    import logging\n    logging.getLogger(\'matplotlib.font_manager\').setLevel(logging.ERROR)\n    plt.rcParams[\'axes.unicode_minus\'] = False\n\n\n    def sortino_from_returns(ret: pd.Series, mar: float = 0.0, periods_per_year: int = 252) -> float:\n        """Sortino Ratio, annualized."""\n        ret = ret.dropna()\n        if len(ret) < 5:\n            return np.nan\n\n        mar_daily = (1 + mar) ** (1 / periods_per_year) - 1\n        excess = ret - mar_daily\n        downside = excess[excess < 0]\n\n        if len(downside) < 5:\n            return np.nan\n\n        downside_dev = downside.std(ddof=1) * np.sqrt(periods_per_year)\n        if downside_dev == 0 or np.isnan(downside_dev):\n            return np.nan\n\n        annual_excess = excess.mean() * periods_per_year\n        return float(annual_excess / downside_dev)\n\n\n    def ma_ok_mask(close_df: pd.DataFrame, end_idx: int, ma_days: int) -> pd.Series:\n        """end_idx 시점에서 종가 >= MA(ma_days)이면 True."""\n        ok = {}\n        for t in close_df.columns:\n            s = close_df[t].iloc[:end_idx + 1].dropna()\n            if len(s) < ma_days:\n                ok[t] = False\n            else:\n                ma = s.rolling(ma_days).mean().iloc[-1]\n                ok[t] = bool(s.iloc[-1] >= ma)\n        return pd.Series(ok)\n\n\n    def rank_sortino_ma_filter(\n        close_df: pd.DataFrame,\n        period_6m: int = 126,\n        last_n_days: int = 10,\n        ma_filter_days: int = 10,\n        top_n: int = 20,\n        periods_per_year: int = 252,\n        mar: float = 0.0,\n    ):\n        """\n        최근 6개월(126거래일) Sortino를 계산해 순위를 매깁니다.\n        ma_filter_days가 주어지면 해당 날짜 기준\n        종가 >= 이동평균선인 ETF만 통과합니다.\n        """\n        daily_top = {}\n        trading_days = (\n            close_df\n            .dropna(how="all")\n            .index[-last_n_days:]\n        )\n\n        for day in trading_days:\n            end_idx = close_df.index.get_loc(day)\n\n            ok = ma_ok_mask(\n                close_df,\n                end_idx=end_idx,\n                ma_days=ma_filter_days\n            )\n\n            scores = {}\n\n            for ticker in close_df.columns:\n                if not ok.get(ticker, False):\n                    continue\n\n                start_idx = max(\n                    0,\n                    end_idx - period_6m + 1\n                )\n\n                prices_6m = (\n                    close_df[ticker]\n                    .iloc[start_idx:end_idx + 1]\n                    .dropna()\n                )\n\n                if len(prices_6m) < max(\n                    20,\n                    int(period_6m * 0.8)\n                ):\n                    continue\n\n                returns_6m = (\n                    prices_6m\n                    .pct_change(fill_method=None)\n                    .dropna()\n                )\n\n                score = sortino_from_returns(\n                    returns_6m,\n                    mar=mar,\n                    periods_per_year=periods_per_year\n                )\n\n                if pd.notna(score):\n                    scores[ticker] = float(score)\n\n            if len(scores) == 0:\n                daily_top[day] = [None] * top_n\n                continue\n\n            ranked = (\n                pd.Series(scores)\n                .sort_values(ascending=False)\n                .head(top_n)\n                .index\n                .tolist()\n            )\n\n            row = [\n                f"{ticker} ({industry_etfs.get(ticker, \'\')})"\n                for ticker in ranked\n            ]\n\n            row += [None] * max(\n                0,\n                top_n - len(row)\n            )\n\n            daily_top[day] = row\n\n        out = pd.DataFrame.from_dict(\n            daily_top,\n            orient="index",\n            columns=[\n                f"Top {i+1}"\n                for i in range(top_n)\n            ]\n        )\n\n        out.index.name = "Date"\n        return out\n\n\n    # SPY는 벤치마크이므로 업종 랭킹에서는 제외\n    sector_data = data.drop(columns=["SPY"], errors="ignore").copy()\n\n    print("\\n📌 6개월 Sortino 상위 20 ETF (최근 10일, 10일선 이상):")\n    sortino_ma10 = rank_sortino_ma_filter(\n        sector_data,\n        last_n_days=10,\n        ma_filter_days=10,\n        top_n=20\n    )\n    display(sortino_ma10)\n\n    print("\\n📌 6개월 Sortino 상위 20 ETF (최근 10일, 20일선 이상):")\n    sortino_ma20 = rank_sortino_ma_filter(\n        sector_data,\n        last_n_days=10,\n        ma_filter_days=20,\n        top_n=20\n    )\n    display(sortino_ma20)\n\n    print("\\n📌 6개월 Sortino 상위 20 ETF (최근 10일, 10주(50일선) 이상):")\n    sortino_ma50 = rank_sortino_ma_filter(\n        sector_data,\n        last_n_days=10,\n        ma_filter_days=50,\n        top_n=20\n    )\n    display(sortino_ma50)\n\n\n    # ============================================================\n    # 10. 최종 분석\n    #     6개월 Sortino 10일선 이상 ETF 기준\n    #     30일 초과 이격도 + 최근 247거래일 97% 초과 이격도\n    #\n    # 계산 기준:\n    # - 30일 초과 이격도 = (현재가 / MA30 - 1) * 100\n    # - 최근247거래일97구간초과이격도 = 최근 247거래일 30일 초과 이격도의 97% 분위수\n    # - 97구간대비현재위치 = 현재30일초과이격도 / 최근247거래일97구간초과이격도 * 100\n    #\n    # 표는 한글, 그래프는 영문 제목만 사용해서 Matplotlib 한글 폰트 경고를 방지\n    # ============================================================\n\n\n    def _extract_ticker_from_label(x):\n        """\'SOXX (Semiconductors)\' 형태에서 SOXX만 추출."""\n        if pd.isna(x):\n            return None\n        return str(x).split(" ")[0].strip()\n\n\n    def build_sortino_ma10_gap247_p97_summary(\n        close_df: pd.DataFrame,\n        sortino_table: pd.DataFrame,\n        industry_map: dict,\n        ma_days: int = 30,\n        lookback_days: int = 247,\n        percentile: float = 0.97,\n        top_n: int = 20,\n    ):\n        latest_row = sortino_table.iloc[-1].dropna().tolist()\n        tickers = [_extract_ticker_from_label(x) for x in latest_row]\n        tickers = [x for x in tickers if x in close_df.columns]\n\n        if top_n is not None:\n            tickers = tickers[:top_n]\n\n        rows = []\n\n        for rank_no, ticker in enumerate(tickers, start=1):\n            price = close_df[ticker].dropna()\n            if len(price) < ma_days + 20:\n                continue\n\n            ma30 = price.rolling(ma_days).mean()\n            gap_excess = (price / ma30 - 1) * 100\n            gap_excess = gap_excess.dropna()\n\n            if len(gap_excess) < 20:\n                continue\n\n            hist = gap_excess.tail(lookback_days)\n            current_excess = float(gap_excess.iloc[-1])\n            p97_excess = float(hist.quantile(percentile))\n\n            if pd.notna(p97_excess) and p97_excess != 0:\n                heat_ratio = current_excess / p97_excess * 100\n            else:\n                heat_ratio = np.nan\n\n            rows.append({\n                "Sortino순위": rank_no,\n                "Ticker": ticker,\n                "Industry": industry_map.get(ticker, ""),\n                "Date": gap_excess.index[-1].date(),\n                "현재30일초과이격도": round(current_excess, 2),\n                "최근247거래일97구간초과이격도": round(p97_excess, 2),\n                "97구간대비현재위치": round(heat_ratio, 1) if pd.notna(heat_ratio) else np.nan,\n                "사용거래일수": len(hist),\n            })\n\n        out = pd.DataFrame(rows)\n\n        if not out.empty:\n            out = out[[\n                "Sortino순위",\n                "Ticker",\n                "Industry",\n                "Date",\n                "현재30일초과이격도",\n                "최근247거래일97구간초과이격도",\n                "97구간대비현재위치",\n                "사용거래일수",\n            ]]\n\n        return out\n\n\n    def plot_sortino_ma10_gap247_p97_graphs(\n        close_df: pd.DataFrame,\n        summary_df: pd.DataFrame,\n        ma_days: int = 30,\n        lookback_days: int = 247,\n        figsize=(16, 4),\n        bar_alpha: float = 0.15,\n    ):\n        if summary_df.empty:\n            print("그래프로 출력할 ETF가 없습니다.")\n            return\n\n        for _, row in summary_df.iterrows():\n            ticker = row["Ticker"]\n            industry = row["Industry"]\n\n            price = close_df[ticker].dropna()\n            ma30 = price.rolling(ma_days).mean()\n            gap_excess = (price / ma30 - 1) * 100\n\n            plot_df = pd.DataFrame({\n                "Price": price,\n                "MA30": ma30,\n                "GapExcess30": gap_excess,\n            }).dropna()\n\n            if plot_df.empty:\n                continue\n\n            fig, ax1 = plt.subplots(figsize=figsize)\n            ax2 = ax1.twinx()\n\n            # 오른쪽 축: 30일 초과 이격도 막대\n            ax2.bar(\n                plot_df.index,\n                plot_df["GapExcess30"],\n                alpha=bar_alpha,\n                width=1.5,\n                label="GapExcess30",\n                zorder=1,\n            )\n\n            # 97% 구간 기준선\n            p97 = row["최근247거래일97구간초과이격도"]\n            if pd.notna(p97):\n                ax2.axhline(\n                    p97,\n                    linestyle="--",\n                    linewidth=1.2,\n                    label="P97_247D",\n                    zorder=2,\n                )\n\n            # 왼쪽 축을 앞으로 가져오기\n            ax1.set_zorder(ax2.get_zorder() + 1)\n            ax1.patch.set_visible(False)\n\n            # 왼쪽 축: 가격 + MA30\n            ax1.plot(\n                plot_df.index,\n                plot_df["Price"],\n                linewidth=2.8,\n                label=ticker,\n                zorder=10,\n            )\n\n            ax1.plot(\n                plot_df.index,\n                plot_df["MA30"],\n                linewidth=2.4,\n                label="MA30",\n                zorder=9,\n            )\n\n            ax1.grid(True, alpha=0.25, zorder=0)\n\n            # ------------------------------------------------------------\n            # 제목/수치 정보는 그래프 안쪽 좌측 상단에 표시\n            # - 범례와 제목이 겹치지 않도록 set_title은 사용하지 않음\n            # - 그래프 텍스트는 영문만 사용해서 Matplotlib 한글 폰트 경고 방지\n            # ------------------------------------------------------------\n            info_text_1 = f"#{int(row[\'Sortino순위\'])} {ticker} | {industry}"\n            info_text_2 = (\n                f"GapExcess30={row[\'현재30일초과이격도\']:.2f} | "\n                f"P97_247D={row[\'최근247거래일97구간초과이격도\']:.2f} | "\n                f"Heat={row[\'97구간대비현재위치\']:.1f}"\n            )\n\n            ax1.text(\n                0.01,\n                0.96,\n                info_text_1,\n                transform=ax1.transAxes,\n                fontsize=12,\n                fontweight="bold",\n                va="top",\n                ha="left",\n                bbox=dict(facecolor="white", alpha=0.75, edgecolor="none"),\n                zorder=20,\n            )\n\n            ax1.text(\n                0.01,\n                0.88,\n                info_text_2,\n                transform=ax1.transAxes,\n                fontsize=10.5,\n                fontweight="bold",\n                va="top",\n                ha="left",\n                bbox=dict(facecolor="white", alpha=0.75, edgecolor="none"),\n                zorder=20,\n            )\n\n            ax1.set_ylabel("Price")\n            ax2.set_ylabel("Gap excess")\n\n            lines1, labels1 = ax1.get_legend_handles_labels()\n            lines2, labels2 = ax2.get_legend_handles_labels()\n\n            # 범례는 그래프 위쪽에 한 줄로 배치하되, 제목을 없앴기 때문에 겹치지 않음\n            ax1.legend(\n                lines2 + lines1,\n                labels2 + labels1,\n                loc="upper center",\n                bbox_to_anchor=(0.5, 1.10),\n                ncol=4,\n                frameon=False,\n                fontsize=10,\n            )\n\n            plt.tight_layout()\n            plt.show()\n\n\n    sortino_ma10_gap247_p97_summary = build_sortino_ma10_gap247_p97_summary(\n        close_df=sector_data,\n        sortino_table=sortino_ma10,\n        industry_map=industry_etfs,\n        ma_days=30,\n        lookback_days=247,\n        percentile=0.97,\n        top_n=20,\n    )\n\n    print("\\n📌 최종 분석: 미국 업종 ETF / 6개월 Sortino 10일선 이상 기준")\n    print(" - 현재30일초과이격도: (현재가 / MA30 - 1) * 100")\n    print(" - 최근247거래일97구간초과이격도: 최근 247거래일 기준 97% 분위수")\n    print(" - 97구간대비현재위치: 100 이상이면 최근 247거래일 97% 구간 초과")\n    display(sortino_ma10_gap247_p97_summary)\n\n    plot_sortino_ma10_gap247_p97_graphs(\n        close_df=sector_data,\n        summary_df=sortino_ma10_gap247_p97_summary,\n        ma_days=30,\n        lookback_days=247,\n        figsize=(16, 4),\n        bar_alpha=0.15,\n    )\n\n    # ============================================================\n    # 11. 4주 / 13주 / 26주 / 52주 이동평균 정배열 ETF\n    #\n    # 일봉 데이터 기준:\n    # 4주  = 20거래일\n    # 13주 = 65거래일\n    # 26주 = 130거래일\n    # 52주 = 260거래일\n    #\n    # 완전 정배열:\n    # Price > MA20 > MA65 > MA130 > MA260\n    #\n    # 이평 정배열:\n    # MA20 > MA65 > MA130 > MA260\n    #\n    # 추가:\n    # - 정배열 시작일\n    # - 현재까지 연속 유지 거래일\n    # - 달력일 기준 유지기간\n    # ============================================================\n\n    MA_4W = 20\n    MA_13W = 65\n    MA_26W = 130\n    MA_52W = 260\n\n\n    def _current_true_streak(mask: pd.Series):\n        """\n        최신일 기준 True가 연속으로 이어지는 거래일 수와 시작일 계산\n        """\n        mask = mask.dropna().astype(bool)\n\n        if mask.empty or not bool(mask.iloc[-1]):\n            return 0, pd.NaT\n\n        arr = mask.to_numpy()\n        false_positions = np.flatnonzero(~arr)\n\n        if len(false_positions) == 0:\n            start_pos = 0\n        else:\n            start_pos = false_positions[-1] + 1\n\n        streak_days = len(mask) - start_pos\n        start_date = mask.index[start_pos]\n\n        return int(streak_days), start_date\n\n\n    def get_us_etf_weekly_ma_alignment(\n        price_df: pd.DataFrame,\n        industry_map: dict\n    ) -> pd.DataFrame:\n        """\n        미국 ETF별 최신 유효 시점에서\n        4주(20일), 13주(65일), 26주(130일), 52주(260일)\n        이동평균 정배열 여부와 현재 연속 유지기간을 계산합니다.\n        """\n\n        price_df = price_df.sort_index().copy()\n\n        ma4 = price_df.rolling(\n            window=MA_4W,\n            min_periods=MA_4W\n        ).mean()\n\n        ma13 = price_df.rolling(\n            window=MA_13W,\n            min_periods=MA_13W\n        ).mean()\n\n        ma26 = price_df.rolling(\n            window=MA_26W,\n            min_periods=MA_26W\n        ).mean()\n\n        ma52 = price_df.rolling(\n            window=MA_52W,\n            min_periods=MA_52W\n        ).mean()\n\n        rows = []\n\n        for ticker in price_df.columns:\n\n            # SPY는 벤치마크이므로 정배열 업종 리스트에서 제외\n            if ticker == "SPY":\n                continue\n\n            temp = pd.DataFrame({\n                "Price": price_df[ticker],\n                "MA4W": ma4[ticker],\n                "MA13W": ma13[ticker],\n                "MA26W": ma26[ticker],\n                "MA52W": ma52[ticker],\n            }).dropna()\n\n            if temp.empty:\n                continue\n\n            # 날짜별 이평 정배열 상태\n            ma_mask = (\n                (temp["MA4W"] > temp["MA13W"])\n                & (temp["MA13W"] > temp["MA26W"])\n                & (temp["MA26W"] > temp["MA52W"])\n            )\n\n            # 날짜별 완전 정배열 상태\n            full_mask = (\n                (temp["Price"] > temp["MA4W"])\n                & ma_mask\n            )\n\n            latest_date = temp.index[-1]\n            row = temp.iloc[-1]\n\n            ma_alignment = bool(ma_mask.iloc[-1])\n            full_alignment = bool(full_mask.iloc[-1])\n\n            ma_streak_days, ma_start_date = _current_true_streak(ma_mask)\n            full_streak_days, full_start_date = _current_true_streak(full_mask)\n\n            ma_calendar_days = (\n                (latest_date - ma_start_date).days + 1\n                if ma_alignment and pd.notna(ma_start_date)\n                else 0\n            )\n\n            full_calendar_days = (\n                (latest_date - full_start_date).days + 1\n                if full_alignment and pd.notna(full_start_date)\n                else 0\n            )\n\n            gap_price_4w = (\n                row["Price"] / row["MA4W"] - 1\n            ) * 100\n\n            gap_4w_13w = (\n                row["MA4W"] / row["MA13W"] - 1\n            ) * 100\n\n            gap_13w_26w = (\n                row["MA13W"] / row["MA26W"] - 1\n            ) * 100\n\n            gap_26w_52w = (\n                row["MA26W"] / row["MA52W"] - 1\n            ) * 100\n\n            alignment_strength = (\n                gap_price_4w\n                + gap_4w_13w\n                + gap_13w_26w\n                + gap_26w_52w\n            )\n\n            rows.append({\n                "Ticker": ticker,\n                "Industry": industry_map.get(ticker, ""),\n                "Date": latest_date.date(),\n\n                "Price": float(row["Price"]),\n                "MA4W": float(row["MA4W"]),\n                "MA13W": float(row["MA13W"]),\n                "MA26W": float(row["MA26W"]),\n                "MA52W": float(row["MA52W"]),\n\n                "Price>4W": bool(row["Price"] > row["MA4W"]),\n                "4W>13W": bool(row["MA4W"] > row["MA13W"]),\n                "13W>26W": bool(row["MA13W"] > row["MA26W"]),\n                "26W>52W": bool(row["MA26W"] > row["MA52W"]),\n\n                "MA_Alignment": ma_alignment,\n                "Full_Alignment": full_alignment,\n\n                "MA_Alignment_Start": (\n                    ma_start_date.date()\n                    if ma_alignment and pd.notna(ma_start_date)\n                    else None\n                ),\n                "MA_Alignment_TradingDays": ma_streak_days,\n                "MA_Alignment_CalendarDays": ma_calendar_days,\n\n                "Full_Alignment_Start": (\n                    full_start_date.date()\n                    if full_alignment and pd.notna(full_start_date)\n                    else None\n                ),\n                "Full_Alignment_TradingDays": full_streak_days,\n                "Full_Alignment_CalendarDays": full_calendar_days,\n\n                "Price_4W_Gap(%)": float(gap_price_4w),\n                "4W_13W_Gap(%)": float(gap_4w_13w),\n                "13W_26W_Gap(%)": float(gap_13w_26w),\n                "26W_52W_Gap(%)": float(gap_26w_52w),\n                "Alignment_Strength": float(alignment_strength),\n            })\n\n        out = pd.DataFrame(rows)\n\n        if out.empty:\n            return out\n\n        return (\n            out\n            .sort_values(\n                by=[\n                    "Full_Alignment",\n                    "Full_Alignment_TradingDays",\n                    "Alignment_Strength"\n                ],\n                ascending=[False, False, False]\n            )\n            .reset_index(drop=True)\n        )\n\n\n    # ------------------------------------------------------------\n    # 정배열 계산\n    # ------------------------------------------------------------\n\n    us_weekly_alignment_df = get_us_etf_weekly_ma_alignment(\n        price_df=data,\n        industry_map=industry_etfs\n    )\n\n\n    if us_weekly_alignment_df.empty:\n\n        print(\n            "\\n⚠️ 4주·13주·26주·52주 정배열을 계산할 수 있는 "\n            "충분한 ETF 데이터가 없습니다."\n        )\n\n    else:\n\n        # --------------------------------------------------------\n        # ① 완전 정배열\n        # Price > 4W > 13W > 26W > 52W\n        # --------------------------------------------------------\n\n        us_full_alignment_df = (\n            us_weekly_alignment_df[\n                us_weekly_alignment_df["Full_Alignment"]\n            ]\n            .copy()\n            .sort_values(\n                by=[\n                    "Full_Alignment_TradingDays",\n                    "Alignment_Strength"\n                ],\n                ascending=[False, False]\n            )\n            .reset_index(drop=True)\n        )\n\n        us_full_alignment_df.index += 1\n        us_full_alignment_df.index.name = "Rank"\n\n        print(\n            "\\n📌 미국 ETF 4주·13주·26주·52주 완전 정배열"\n            "\\n   Price > 4W > 13W > 26W > 52W"\n            "\\n   ※ 정배열 시작일과 연속 유지기간 포함"\n        )\n\n        if us_full_alignment_df.empty:\n            print("해당 ETF가 없습니다.")\n        else:\n            display(\n                us_full_alignment_df[\n                    [\n                        "Ticker",\n                        "Industry",\n                        "Date",\n                        "Full_Alignment_Start",\n                        "Full_Alignment_TradingDays",\n                        "Full_Alignment_CalendarDays",\n                        "Price",\n                        "MA4W",\n                        "MA13W",\n                        "MA26W",\n                        "MA52W",\n                        "Price_4W_Gap(%)",\n                        "4W_13W_Gap(%)",\n                        "13W_26W_Gap(%)",\n                        "26W_52W_Gap(%)",\n                        "Alignment_Strength",\n                    ]\n                ].style.format({\n                    "Price": "{:,.2f}",\n                    "MA4W": "{:,.2f}",\n                    "MA13W": "{:,.2f}",\n                    "MA26W": "{:,.2f}",\n                    "MA52W": "{:,.2f}",\n                    "Price_4W_Gap(%)": "{:+.2f}%",\n                    "4W_13W_Gap(%)": "{:+.2f}%",\n                    "13W_26W_Gap(%)": "{:+.2f}%",\n                    "26W_52W_Gap(%)": "{:+.2f}%",\n                    "Alignment_Strength": "{:.2f}",\n                })\n            )\n\n\n        # --------------------------------------------------------\n        # ② 이평 정배열\n        # 4W > 13W > 26W > 52W\n        # --------------------------------------------------------\n\n        us_ma_alignment_df = (\n            us_weekly_alignment_df[\n                us_weekly_alignment_df["MA_Alignment"]\n            ]\n            .copy()\n            .sort_values(\n                by=[\n                    "MA_Alignment_TradingDays",\n                    "Alignment_Strength"\n                ],\n                ascending=[False, False]\n            )\n            .reset_index(drop=True)\n        )\n\n        us_ma_alignment_df.index += 1\n        us_ma_alignment_df.index.name = "Rank"\n\n        print(\n            "\\n📌 미국 ETF 이동평균 정배열"\n            "\\n   4W > 13W > 26W > 52W"\n            "\\n   ※ 정배열 시작일과 연속 유지기간 포함"\n        )\n\n        if us_ma_alignment_df.empty:\n            print("해당 ETF가 없습니다.")\n        else:\n            display(\n                us_ma_alignment_df[\n                    [\n                        "Ticker",\n                        "Industry",\n                        "Date",\n                        "MA_Alignment_Start",\n                        "MA_Alignment_TradingDays",\n                        "MA_Alignment_CalendarDays",\n                        "Price",\n                        "MA4W",\n                        "MA13W",\n                        "MA26W",\n                        "MA52W",\n                        "Price>4W",\n                        "Alignment_Strength",\n                    ]\n                ].style.format({\n                    "Price": "{:,.2f}",\n                    "MA4W": "{:,.2f}",\n                    "MA13W": "{:,.2f}",\n                    "MA26W": "{:,.2f}",\n                    "MA52W": "{:,.2f}",\n                    "Alignment_Strength": "{:.2f}",\n                })\n            )\n\n\n        # --------------------------------------------------------\n        # ③ 전체 ETF 정배열 상태표\n        # --------------------------------------------------------\n\n        print("\\n📌 전체 미국 ETF 정배열 상태")\n\n        display(\n            us_weekly_alignment_df[\n                [\n                    "Ticker",\n                    "Industry",\n                    "Date",\n                    "MA_Alignment",\n                    "MA_Alignment_Start",\n                    "MA_Alignment_TradingDays",\n                    "Full_Alignment",\n                    "Full_Alignment_Start",\n                    "Full_Alignment_TradingDays",\n                    "Alignment_Strength",\n                ]\n            ].style.format({\n                "Alignment_Strength": "{:.2f}",\n            })\n        )\n\n\n        # --------------------------------------------------------\n        # ④ ETF 이름 + 유지기간 간단 출력\n        # --------------------------------------------------------\n\n        print(\n            "\\n🔥 완전 정배열 ETF "\n            "(Price > 4W > 13W > 26W > 52W)"\n        )\n\n        if len(us_full_alignment_df) > 0:\n\n            for i, (_, row) in enumerate(\n                us_full_alignment_df.iterrows(),\n                start=1\n            ):\n                print(\n                    f"{i}. {row[\'Ticker\']} "\n                    f"({row[\'Industry\']}) | "\n                    f"{row[\'Full_Alignment_Start\']}부터 | "\n                    f"{int(row[\'Full_Alignment_TradingDays\'])}거래일 유지"\n                )\n\n        else:\n            print("없음")\n\n\n        print(\n            "\\n📈 이평 정배열 ETF "\n            "(4W > 13W > 26W > 52W)"\n        )\n\n        if len(us_ma_alignment_df) > 0:\n\n            for i, (_, row) in enumerate(\n                us_ma_alignment_df.iterrows(),\n                start=1\n            ):\n                print(\n                    f"{i}. {row[\'Ticker\']} "\n                    f"({row[\'Industry\']}) | "\n                    f"{row[\'MA_Alignment_Start\']}부터 | "\n                    f"{int(row[\'MA_Alignment_TradingDays\'])}거래일 유지"\n                )\n\n        else:\n            print("없음")\n\n\n        # --------------------------------------------------------\n        # ⑤ 정배열 현황 요약\n        # --------------------------------------------------------\n\n        print(\n            f"\\n📊 미국 ETF 정배열 현황"\n            f"\\n- 완전 정배열: {len(us_full_alignment_df)}개"\n            f"\\n- 이평 정배열: {len(us_ma_alignment_df)}개"\n            f"\\n- 분석 가능 전체 ETF: {len(us_weekly_alignment_df)}개"\n        )\n\n    return locals()\n'

def load_us_etf_price_excel(excel_bytes):
    book = pd.ExcelFile(io.BytesIO(excel_bytes))
    sheet = "DB" if "DB" in book.sheet_names else book.sheet_names[0]
    frame = pd.read_excel(book, sheet_name=sheet)
    if frame.empty or frame.shape[1] < 3:
        raise ValueError("미국 ETF Excel에 날짜 + SPY/QQQ + ETF 가격열이 필요합니다.")

    frame.columns = [str(c).strip().upper() for c in frame.columns]
    date_col = next((c for c in frame.columns if c in ["일자", "날짜", "DATE", "DATETIME"]), frame.columns[0])
    raw_dates = frame.pop(date_col)

    if pd.api.types.is_numeric_dtype(raw_dates):
        nonnull = raw_dates.dropna()
        if nonnull.empty:
            raise ValueError("날짜 열이 비어 있습니다.")
        if float(nonnull.median()) > 10000000:
            dates = pd.to_datetime(raw_dates.astype("Int64").astype(str), format="%Y%m%d", errors="coerce")
        else:
            dates = pd.to_datetime(raw_dates, unit="D", origin="1899-12-30", errors="coerce")
    else:
        dates = pd.to_datetime(raw_dates, errors="coerce")

    if dates.isna().any():
        bad_n = int(dates.isna().sum())
        raise ValueError(f"해석할 수 없는 날짜가 {bad_n}개 있습니다. 일자 열을 확인하세요.")

    frame.index = pd.DatetimeIndex(dates).tz_localize(None).normalize()
    if frame.index.duplicated().any() or frame.columns.duplicated().any():
        raise ValueError("중복 날짜 또는 중복 티커가 있습니다. 원본 Excel에서 정리해 주세요.")

    for col in frame.columns:
        frame[col] = pd.to_numeric(
            frame[col].astype(str).str.replace(",", "", regex=False),
            errors="coerce",
        )

    frame = frame.sort_index().dropna(axis=1, how="all").dropna(how="all")
    if not {"SPY", "QQQ"}.issubset(frame.columns):
        raise ValueError("SPY와 QQQ 수정종가 열이 모두 필요합니다.")
    if len(frame) < 280:
        raise ValueError(f"통합 분석은 최소 280거래일 이상 필요합니다. 현재 {len(frame):,}거래일입니다.")
    if frame[["SPY", "QQQ"]].isna().any().any():
        raise ValueError("SPY/QQQ에 빈 가격이 있습니다. 기준지수 데이터를 보완하세요.")
    if (frame <= 0).any().any():
        raise ValueError("0 이하 가격이 있습니다.")

    meta = {
        "sheet": sheet,
        "rows": int(len(frame)),
        "tickers": int(len(frame.columns)),
        "start": frame.index.min(),
        "end": frame.index.max(),
    }
    return frame, meta

def _execute_us_52w_excel_core(uploaded_prices):
    diagnostics = io.StringIO()
    stdout = io.StringIO()

    def _quiet_display(*args, **kwargs):
        return None

    old_show = plt.show
    def _quiet_show(*args, **kwargs):
        try:
            plt.close(plt.gcf())
        except Exception:
            pass

    plt.show = _quiet_show
    ns = {"display": _quiet_display}
    try:
        exec(US_ETF_52W_FILE_SRC, ns, ns)
        with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(diagnostics):
            strategy = ns["run_52w"](uploaded_prices)
        return strategy, stdout.getvalue(), diagnostics.getvalue()
    finally:
        plt.show = old_show
        plt.close("all")

def run_rotation(excel_bytes):
    """공통 HTS Excel 수정종가로 개선 52W 전략 계산. 저장은 핵심 결과만."""
    diagnostics = io.StringIO()
    try:
        uploaded_prices, meta = load_us_etf_price_excel(excel_bytes)
        strategy, _stdout, core_diag = _execute_us_52w_excel_core(uploaded_prices)
        if core_diag:
            diagnostics.write(core_diag)

        current = strategy.get("enhanced_52w_result")
        if not isinstance(current, dict):
            raise RuntimeError("개선 52W 전략 결과를 찾지 못했습니다.")

        status = current.get("Live_Status", {}) or {}
        positions = current.get("Live_Positions")
        orders = current.get("Live_Orders")
        summary = current.get("Summary")
        yearly = current.get("Yearly")
        trades = current.get("Trades")

        if isinstance(summary, pd.DataFrame):
            perf = summary.loc[summary.get("Strategy", pd.Series(index=summary.index, dtype=object)) != "원본 52W + Rotation_B MA20"].copy()
        else:
            perf = pd.DataFrame()
        if isinstance(yearly, pd.DataFrame):
            yearly_show = yearly.drop(columns=["원본_52W_RotationB"], errors="ignore").copy()
        else:
            yearly_show = pd.DataFrame()

        payload = {
            "excel_rotation_v2": True,
            "file_meta": meta,
            "live_status": status,
            "positions": positions.copy() if isinstance(positions, pd.DataFrame) else pd.DataFrame(),
            "orders": orders.copy() if isinstance(orders, pd.DataFrame) else pd.DataFrame(),
            "performance": perf,
            "yearly": yearly_show,
            "recent_trades": trades.tail(15).copy() if isinstance(trades, pd.DataFrame) else pd.DataFrame(),
            "quarantined_tickers": dict(strategy.get("quarantined_tickers", {}) or {}),
        }
        return True, payload, diagnostics.getvalue()[-16000:], [], []
    except Exception:
        diagnostics.write("\n" + traceback.format_exc())
        return False, {"excel_rotation_v2": True}, diagnostics.getvalue()[-20000:], [], []

def run_us_sector(excel_bytes):
    """같은 HTS Excel을 검증한 뒤 미국 ETF Mansfield/모멘텀/Sortino/정배열 계산."""
    diagnostics = io.StringIO()
    try:
        uploaded_prices, meta = load_us_etf_price_excel(excel_bytes)
        strategy, _stdout, core_diag = _execute_us_52w_excel_core(uploaded_prices)
        if core_diag:
            diagnostics.write(core_diag)

        shared_names = dict(strategy.get("industry_etfs", {}) or {})
        prices = strategy.get("prices")
        if not isinstance(prices, pd.DataFrame):
            raise RuntimeError("검증 통과 가격 데이터를 찾지 못했습니다.")
        quarantined = dict(strategy.get("quarantined_tickers", {}) or {})
        rs_prices = prices.drop(columns=list(quarantined), errors="ignore").copy()

        source = US_ETF_RELATIVE_FILE_SRC + "\nrelative = run_relative_strength(UPLOADED_PRICES, SHARED_NAMES)\n"
        result = run_colab_source(
            source,
            figure_mode="chartdata",
            extra_ns={"UPLOADED_PRICES": rs_prices, "SHARED_NAMES": shared_names},
        )
        try:
            ok, payload, err, shown, figs = result
            if isinstance(payload, dict):
                payload["us_excel_meta"] = meta
                payload["quarantined_tickers"] = quarantined
            return ok, payload, err, shown, figs
        except Exception:
            return result
    except Exception:
        diagnostics.write("\n" + traceback.format_exc())
        return False, {"colab_events": []}, diagnostics.getvalue()[-20000:], [], []

def _remember_us_etf_excel(uploaded):
    if uploaded is not None:
        st.session_state["_us_etf_shared_excel_bytes"] = uploaded.getvalue()
        st.session_state["_us_etf_shared_excel_name"] = uploaded.name
    return (
        st.session_state.get("_us_etf_shared_excel_bytes"),
        st.session_state.get("_us_etf_shared_excel_name"),
    )

def _render_rotation_legacy(result):
    """미국 52주 신고가 전략의 핵심 상태/포트/성과만 심플하게 표시."""
    if result is None:
        return

    try:
        ok, payload, err, _, _ = result
    except Exception:
        st.error("저장 결과 형식을 읽을 수 없습니다.")
        return

    if not ok:
        st.error("미국 52주 신고가 전략 계산 오류")
        if err:
            st.code(err[-12000:], language="text")
        return

    if not isinstance(payload, dict) or not payload.get("simple_rotation"):
        st.info("이 결과는 이전 저장 형식입니다. 관리자가 이 항목을 한 번 업데이트하면 간단한 새 화면으로 바뀝니다.")
        return

    status = payload.get("status", "판정 대기")
    excess_spy = payload.get(
        "live_excess_20d_spy",
        payload.get("live_excess_20d", np.nan),
    )
    excess_qqq = payload.get("live_excess_20d_qqq", np.nan)
    regime = payload.get("regime", "")

    if status == "통함":
        st.success("✅ 현재 52주 신고가 전략: 통함")
    elif status == "안통함":
        st.warning("⚠️ 현재 52주 신고가 전략: 안통함")
    else:
        st.info("현재 52주 신고가 전략: 판정 대기")

    if pd.notna(excess_spy) and pd.notna(excess_qqq):
        st.caption(
            f"최근 20거래일 순수 52W 전략 · "
            f"SPY 대비 {float(excess_spy):+.2%} · "
            f"QQQ 대비 {float(excess_qqq):+.2%} · "
            f"둘 다 -1% 이하일 때만 WEAK_ROTATION · 현재 Regime {regime}"
        )
    elif pd.notna(excess_spy):
        st.caption(
            f"최근 20거래일 순수 52W 전략의 SPY 대비 초과수익 {float(excess_spy):+.2%} "
            f"· QQQ 기준은 새 업데이트 후 표시됩니다. · 현재 Regime {regime}"
        )
    elif regime:
        st.caption(f"현재 Regime {regime}")

    st.markdown("### 현재 포트폴리오")
    portfolio = payload.get("portfolio")
    if isinstance(portfolio, pd.DataFrame) and not portfolio.empty:
        pf = portfolio.copy()
        if "Weight" in pf.columns:
            pf["Weight"] = pf["Weight"].map(lambda x: f"{float(x):.2%}")
        _render_static_df(pf)
        st.caption(
            f"투자비중 {float(payload.get('invested', 0)):.2%} · "
            f"현금비중 {float(payload.get('cash', 0)):.2%}"
        )
    else:
        st.caption("현재 보유종목 없음 · 현금 100%")

    st.markdown("### 오늘 매매 처리")
    actions = payload.get("actions")
    if isinstance(actions, pd.DataFrame) and not actions.empty:
        _render_static_df(actions)
    else:
        st.caption("오늘 BUY / SELL 없음")

    st.markdown("### 백테스트 성과")
    perf = payload.get("performance")
    if isinstance(perf, pd.DataFrame) and not perf.empty:
        show = perf.copy()
        for col in ["CAGR", "MDD"]:
            if col in show.columns:
                show[col] = show[col].map(lambda x: f"{float(x):.2%}" if pd.notna(x) else "-")
        for col in ["Sharpe", "Sortino", "Calmar"]:
            if col in show.columns:
                show[col] = show[col].map(lambda x: f"{float(x):.2f}" if pd.notna(x) else "-")
        if "Annual_Turnover" in show.columns:
            show["Annual_Turnover"] = show["Annual_Turnover"].map(
                lambda x: f"{float(x):.2f}x" if pd.notna(x) else "-"
            )
        if "Ending_Multiple" in show.columns:
            show["Ending_Multiple"] = show["Ending_Multiple"].map(
                lambda x: f"{float(x):.2f}x" if pd.notna(x) else "-"
            )
        _render_static_df(show)

    st.markdown("### 백테스트 결과 그래프")
    curves = payload.get("equity_curve")
    if isinstance(curves, pd.DataFrame) and not curves.empty:
        fig, ax = plt.subplots(figsize=(14, 6))
        for col in curves.columns:
            ax.plot(curves.index, curves[col], label=str(col), linewidth=1.8)
        ax.set_title("52W Strategy Backtest")
        ax.set_ylabel("Growth of $1")
        ax.grid(alpha=0.25)
        ax.legend()
        st.pyplot(fig, use_container_width=True)
        plt.close(fig)



def render_rotation_simple(result):
    """신규 Excel 기반 개선 52W 결과. 이전 저장본은 기존 화면으로 호환."""
    if result is None:
        return
    try:
        ok, payload, err, _, _ = result
    except Exception:
        st.error("저장 결과 형식을 읽을 수 없습니다.")
        return

    if not ok:
        st.error("미국 52주 신고가 전략 계산 오류")
        if err:
            with st.expander("오류 상세 보기"):
                st.code(str(err)[-16000:], language="text")
        return

    if not isinstance(payload, dict) or not payload.get("excel_rotation_v2"):
        _render_rotation_legacy(result)
        return

    meta = payload.get("file_meta", {}) or {}
    status = payload.get("live_status", {}) or {}
    asof = status.get("asof")
    current_mode = status.get("current_mode", "-")
    next_mode = status.get("next_mode", "-")
    next_growth = status.get("next_growth_etf") or "해당 없음"

    st.success("✅ HTS Excel 수정종가 기반 · Yahoo Finance 미사용")
    if asof is not None:
        st.caption(
            f"가격 기준일 {pd.Timestamp(asof).date()} · "
            f"DB {meta.get('rows','-')}거래일 · {meta.get('tickers','-')}티커"
        )

    a, b, c = st.columns(3)
    a.metric("현재 보유 모드", str(current_mode))
    b.metric("다음 거래일 예상 모드", str(next_mode))
    c.metric("성장 ETF 후보", str(next_growth))

    breadth = status.get("breadth60", np.nan)
    rs90 = status.get("qqq_spy_rs90", np.nan)
    weak = bool(status.get("weak_rotation", False))
    growth_signal = bool(status.get("growth_signal", False))
    st.caption(
        f"Breadth60 {float(breadth):.1%}" if pd.notna(breadth) else "Breadth60 -"
    )
    if pd.notna(rs90):
        st.caption(
            f"QQQ-SPY 90일 상대강도 {float(rs90):+.2%} · "
            f"성장모드 신규진입 {'충족' if growth_signal else '미충족'} · "
            f"52W 내부 Rotation B {'WEAK' if weak else 'NORMAL'}"
        )
    if status.get("reason"):
        st.caption(f"다음 거래일 판단 사유: {status.get('reason')}")
    st.caption("※ 현재비중은 마지막 가격일의 체결 완료 가상 포트폴리오이며, 실행예정비중은 당일 종가 신호 기준 다음 거래일 주문 가정입니다.")

    st.markdown("### 1. 현재 보유 포지션 / 다음 거래일 목표 비중")
    positions = payload.get("positions")
    if isinstance(positions, pd.DataFrame) and not positions.empty:
        show = positions.copy().reset_index()
        for col in ["현재비중", "신호목표비중", "다음거래일_실행예정비중"]:
            if col in show.columns:
                show[col] = show[col].map(lambda x: f"{float(x):.2%}" if pd.notna(x) else "-")
        _render_static_df(show)
    else:
        st.caption("현재 보유 ETF 없음")

    st.markdown("### 2. 다음 거래일 매수·매도 신호")
    orders = payload.get("orders")
    if isinstance(orders, pd.DataFrame) and not orders.empty:
        show = orders.copy()
        for col in ["Current_Weight", "Target_Weight", "Trade_Weight"]:
            if col in show.columns:
                show[col] = show[col].map(lambda x: f"{float(x):+.2%}" if col == "Trade_Weight" and pd.notna(x) else (f"{float(x):.2%}" if pd.notna(x) else "-"))
        _render_static_df(show)
    else:
        st.caption("교체 주문 없음 · 현 포지션 유지 또는 리밸런싱 밴드 내")

    st.markdown("### 3. 개선 전략 · QQQ · SPY 성과 비교")
    perf = payload.get("performance")
    if isinstance(perf, pd.DataFrame) and not perf.empty:
        show = perf.copy()
        for col in ["CAGR", "MDD"]:
            if col in show.columns:
                show[col] = show[col].map(lambda x: f"{float(x):.2%}" if pd.notna(x) else "-")
        for col in ["Sharpe", "Sortino", "Calmar"]:
            if col in show.columns:
                show[col] = show[col].map(lambda x: f"{float(x):.2f}" if pd.notna(x) else "-")
        if "Ending_Multiple" in show.columns:
            show["Ending_Multiple"] = show["Ending_Multiple"].map(lambda x: f"{float(x):.2f}x" if pd.notna(x) else "-")
        _render_static_df(show)

    st.markdown("### 4. 연도별 수익률")
    yearly = payload.get("yearly")
    if isinstance(yearly, pd.DataFrame) and not yearly.empty:
        show = yearly.copy().reset_index()

        # 인덱스 이름이 index / 일자 / 날짜 / 연도 중 무엇이든
        # 첫 번째 열은 연도 열로 고정하고 % 포맷 대상에서 제외한다.
        year_col = show.columns[0]
        if year_col != "연도":
            show = show.rename(columns={year_col: "연도"})

        def _format_year(x):
            if pd.isna(x):
                return "-"
            if isinstance(x, (pd.Timestamp, datetime)):
                return str(x.year)
            try:
                num = float(x)
                if 1900 <= num <= 2200:
                    return str(int(num))
            except Exception:
                pass
            try:
                return str(pd.to_datetime(x).year)
            except Exception:
                return str(x)

        show["연도"] = show["연도"].map(_format_year)

        # 실제 수익률 열에만 % 포맷 적용
        for col in show.columns:
            if col != "연도":
                show[col] = show[col].map(
                    lambda x: f"{float(x):+.2%}" if pd.notna(x) else "-"
                )
        _render_static_df(show)

    st.markdown("### 5. 최근 완료된 거래 15건")
    trades = payload.get("recent_trades")
    if isinstance(trades, pd.DataFrame) and not trades.empty:
        show = trades.copy()
        if "Trade_Weight" in show.columns:
            show["Trade_Weight"] = show["Trade_Weight"].map(lambda x: f"{float(x):+.2%}" if pd.notna(x) else "-")
        _render_static_df(show)
    else:
        st.caption("최근 거래 내역 없음")

    quarantined = payload.get("quarantined_tickers") or {}
    if quarantined:
        with st.expander("가격 품질검증 제외 ETF"):
            for ticker, reason in sorted(quarantined.items()):
                st.write(f"{ticker}: {reason}")


def check_admin_password():
    """관리자 비밀번호는 Streamlit Secrets의 ADMIN_PASSWORD에서 읽습니다."""
    if "admin_authenticated" not in st.session_state:
        st.session_state.admin_authenticated = False

    with st.sidebar:
        st.markdown("### 🔐 관리자")
        if st.session_state.admin_authenticated:
            st.success("관리자 모드")
            if st.button("관리자 로그아웃", key="admin_logout"):
                st.session_state.admin_authenticated = False
                st.rerun()
        else:
            pw = st.text_input("관리자 비밀번호", type="password", key="admin_pw")
            if st.button("관리자 로그인", key="admin_login"):
                try:
                    expected = st.secrets["ADMIN_PASSWORD"]
                except Exception:
                    st.error("Streamlit Secrets에 ADMIN_PASSWORD를 먼저 등록하세요.")
                    return False
                if pw == expected:
                    st.session_state.admin_authenticated = True
                    st.rerun()
                else:
                    st.error("비밀번호가 맞지 않습니다.")
    return st.session_state.admin_authenticated

# ============================================================
# v11: 왼쪽 그룹형 네비게이션
# ============================================================
NAV_GROUPS = {
    "시장 지표": [
        "미국 유동성 체크",
        "미국 피어앤그리드 오실레이터",
        "미국 위험신호",
        "한국 피어앤그리드 오실레이터",
        "한국 과매도 과매수 점검",
        "주요일정",
    ],
    "데이터 점검": [
        "주요 미국 ETF 시세",
        "AI하드웨어 주가 모멘텀 점검",
        "일본과 대만 테크 시세 점검",
        "대만 월별 매출",
        "주요 수주잔고",
    ],
    "주도주·업종": [
        "미국 ETF 소라티노 및 상대강도",
        "한국 ETF 소라티노 및 상대강도",
        "한국 ETF 좌수증가",
        "한국 일별 수급 동향 점검",
        "업종 수급 오실레이터",
    ],
    "투자전략": [
        "미국 52주 신고가 전략",
        "미국 인버스 혼용 전략",
        "미국 월단위 리밸런싱 투자전략",
        "한국 월단위 리밸런싱 투자전략",
    ],
}
ALL_PAGES = ["홈"] + [p for pages in NAV_GROUPS.values() for p in pages]
if st.session_state.get("active_page") not in ALL_PAGES:
    st.session_state["active_page"] = "홈"

with st.sidebar:
    st.markdown("## 태린이아빠")
    st.caption("Market Dashboard · LIVE v11.79")
    if st.button("회원 로그아웃", key="member_logout", use_container_width=True):
        st.session_state.clear()
        st.rerun()
    st.link_button(
        "▶ 태린이아빠 주식투자 YouTube",
        "https://www.youtube.com/@Taerins_Dad",
        use_container_width=True,
        type="primary",
    )
    st.caption("영상 해설·시장 브리핑은 유튜브에서 함께 보실 수 있습니다.")
    st.markdown("---")
    if st.button(("● " if st.session_state["active_page"] == "홈" else "") + "🏠 홈", key="nav_home", use_container_width=True, type="primary" if st.session_state["active_page"] == "홈" else "secondary"):
        st.session_state["active_page"] = "홈"
        st.rerun()
    for _group, _pages in NAV_GROUPS.items():
        st.markdown(f"**{_group}**")
        for _page in _pages:
            _active = st.session_state["active_page"] == _page
            if st.button(
                ("● " if _active else "") + _page,
                key=f"nav_{_page}",
                use_container_width=True,
                type="primary" if _active else "secondary",
            ):
                st.session_state["active_page"] = _page
                st.rerun()
        st.markdown("<div style='height:4px'></div>", unsafe_allow_html=True)

ACTIVE_PAGE = st.session_state["active_page"]
IS_ADMIN = check_admin_password()
with st.sidebar:
    st.divider()
    st.caption("💾 결과 저장: GitHub 영구저장 · gzip 압축")
    st.caption(f"{GH_OWNER}/{GH_DATA_REPO}")
    st.info("자동 업데이트 OFF")
    st.caption("관리자가 업데이트를 눌렀을 때만 외부 데이터를 다시 가져옵니다.")

    if IS_ADMIN:
        st.markdown("#### 💾 저장용량 현황")

        if st.button("저장용량 확인 / 새로고침", key="refresh_storage_stats", use_container_width=True):
            github_storage_stats.clear()
            st.session_state["show_storage_stats"] = True

        if st.session_state.get("show_storage_stats", False):
            _storage = github_storage_stats()
            if _storage.get("ok"):
                c1, c2 = st.columns(2)
                c1.metric("저장소 전체", f"{_storage['repo_mb']:.2f} MB")
                c2.metric("현재 결과파일", f"{_storage['current_data_mb']:.2f} MB")
                st.caption(
                    f"dashboard_data 파일 {_storage['file_count']}개 · "
                    "저장소 전체는 GitHub API 보고치(커밋 이력 포함)입니다."
                )
                st.caption("※ 브라우저 캐시나 Streamlit 실행 메모리는 이 용량에 포함되지 않습니다.")
            else:
                st.warning(f"저장용량 조회 실패: {_storage.get('error', '알 수 없는 오류')}")

        with st.expander("과거 커밋 이력 관리", expanded=False):
            st.caption("현재 화면 결과·이미지·업데이트 날짜 및 모든 최신 파일을 그대로 유지합니다. 과거 버전 복구 이력은 사라집니다.")
            st.caption("초기화 중에는 다른 관리자 업데이트를 피하세요. 동시 변경 감지 시 중단합니다. GitHub 내부 정리 전에는 전체 용량이 바로 줄지 않을 수 있습니다.")
            with st.form("history_reset_confirm_form", clear_on_submit=True):
                _reset_confirm = st.checkbox("최신 결과 유지 및 과거 이력 삭제에 동의합니다.")
                _reset_submit = st.form_submit_button("과거 커밋 이력 초기화", use_container_width=True)
            if _reset_submit:
                if not _reset_confirm:
                    st.warning("초기화 동의 항목을 먼저 체크하세요.")
                else:
                    try:
                        with st.spinner("현재 파일 동일성 검증 및 이력 초기화 중..."):
                            _reset_result = github_reset_data_history()
                        if _reset_result["changed"]:
                            st.success(f"초기화 완료 · 현재 결과 폴더 파일 {_reset_result['files']}개 및 전체 저장소 최신 파일 동일성 확인")
                        else:
                            st.info("이미 단일 커밋 상태입니다. 현재 파일은 변경하지 않았습니다.")
                        st.caption("저장용량 확인 / 새로고침으로 GitHub 보고치를 다시 확인하세요.")
                    except Exception as _reset_exc:
                        st.error(str(_reset_exc) if isinstance(_reset_exc, RuntimeError) else "초기화 확인 중 오류가 발생했습니다. 원격 저장소 상태를 확인하세요.")


st.markdown(
    f"""
    <div class="hero">
      <h1>{ACTIVE_PAGE}</h1>
      <p>태린이아빠 Market Dashboard · 저장된 마지막 결과를 표시합니다.</p>
      <a class="youtube-cta" href="https://www.youtube.com/@Taerins_Dad" target="_blank" rel="noopener noreferrer">
        ▶ 태린이아빠 주식투자 YouTube 바로가기
      </a>
    </div>
    """,
    unsafe_allow_html=True
)

PAGE_GUIDES = {
    "미국 유동성 체크": {
        "why": "주식시장의 큰 방향은 기업 실적뿐 아니라 시장에 실제로 풀려 있는 달러 유동성의 영향을 크게 받습니다. 연준·TGA·RRP·은행 준비금·신용환경을 같이 보면 '돈이 위험자산으로 들어오기 쉬운 환경인지'를 먼저 확인할 수 있습니다.",
        "check": "유동성이 개선되는지 악화되는지, 민간신용이 받쳐주는지, 장기금리·엔캐리 같은 충격 요인이 동시에 커지는지를 봅니다. 단일 수치보다 여러 항목이 같은 방향으로 움직이는지가 중요합니다.",
    },
    "미국 피어앤그리드 오실레이터": {
        "why": "지수가 오르는 것과 시장 내부가 건강한 것은 다를 수 있습니다. 변동성·신용스프레드·주가 모멘텀 등을 함께 보면 시장이 지나치게 낙관적인지, 공포가 과도한지 온도를 확인할 수 있습니다.",
        "check": "극단적 탐욕은 추격매수 위험을, 극단적 공포는 투매 가능성을 점검하는 용도입니다. 방향 예측 신호라기보다 현재 시장의 과열·위축 정도를 확인하는 보조지표로 봅니다.",
    },
    "미국 위험신호": {
        "why": "QQQ·TIP의 주가 및 금리 환경에 HYG/IEI 신용시장 상대강도를 더해 위험회피를 점검합니다. 미국 인버스 혼용 전략과 같은 HTS Excel 결과를 조회합니다.",
        "check": "QQQ·TIP 모두 6개월선 상회 시 상승장, 하나라도 이하이면 방어 모드입니다. 상승장에서 HYG/IEI 4개월선 이하 또는 변동성 안전핀 발동 시 공격을 제한합니다. 월중 최신 종가는 다음 달 예비 신호로만 표시합니다.",
    },
    "한국 피어앤그리드 오실레이터": {
        "why": "한국시장은 KOSPI와 KOSDAQ의 체감이 크게 다르고 개인 수급의 영향도 큽니다. 가격·모멘텀·수급을 함께 보면서 국내시장의 과열과 공포를 따로 확인하기 위한 화면입니다.",
        "check": "Fear & Greed, EMA20, Oscillator와 함께 DeMark·개인 순매수 Capitulation을 봅니다. 극단값 하나보다 여러 보조지표가 같은 방향을 가리킬 때 의미를 더 크게 봅니다.",
    },
    "한국 과매도 과매수 점검": {
        "why": "SIO는 코스피200·코스닥150·코스피대형주처럼 종목군을 묶어, 그날 상승 종목과 하락 종목의 거래량 및 가격 움직임이 어느 쪽에 더 강하게 쏠렸는지를 -100%~+100% 방향으로 보여주는 시장 내부 강도 지표입니다. 지수 등락만 보는 것보다 종목군 내부의 투매·추격매수 강도를 함께 확인할 수 있습니다.",
        "check": "각 종목은 시작일 기준가 대비 종가의 상승·하락을 판별합니다. 상승 거래량 비중과 상승 등락폭 비중의 평균을 '상승 평균', 하락 거래량 비중과 하락 등락폭 비중의 평균을 '하락 평균'으로 계산한 뒤 더 우세한 쪽을 SIO로 표시합니다. SIO ≤ -80%는 과매도, SIO ≥ +80%는 과매수, +90% 이상은 강한 과매수입니다. 과매도 뒤 1~5거래일 안에 +80% 이상으로 전환되면 Bottom 통과로 해석합니다. 날짜 시트를 새로 추가해 같은 파일을 다시 업로드·계산하면 시계열이 자동으로 늘어납니다.",
    },
    "주요 미국 ETF 시세": {
        "why": "미국 주요 지수와 업종·테마 ETF의 차트를 한 화면에서 확인하면 자금이 어느 쪽으로 이동하는지 살펴보기 좋습니다.",
        "check": "일봉 추세와 거래량, 이동평균선 및 기술적 패턴을 함께 확인합니다. Finviz에서 마지막으로 수집한 이미지이며 실시간 시세가 아닙니다.",
    },
    "AI하드웨어 주가 모멘텀 점검": {
        "why": "AI 하드웨어 뉴스가 좋아도 실제 주가 상승이 일부 종목에만 몰리면 추세의 질은 약할 수 있습니다. GPU·메모리·장비·네트워크 등 AI 하드웨어 밸류체인의 Breadth와 모멘텀을 함께 보면 상승이 넓게 퍼지는지 확인할 수 있습니다.",
        "check": "원본 Colab 결과의 기간별 상승·하락 종목 수, Breadth Score, 기울기, 60일 상승종목 비율, 신고가·AI Tech Index 다이버전스를 순서대로 봅니다. 지수는 오르는데 Breadth가 약해지면 쏠림 상승 가능성을 점검합니다.",
    },
    "일본과 대만 테크 시세 점검": {
        "why": "한국 반도체·AI 공급망은 일본 장비·소재와 대만 파운드리·기판·서버 주가 흐름의 영향을 함께 받습니다. 일본과 대만의 핵심 기업들을 묶어 보면 글로벌 공급망에서 어느 테마로 자금이 이동하는지 빠르게 확인할 수 있습니다.",
        "check": "일간·5일·20일 수익률, 상승 종목 비율(Breadth), 국가·업종별 Strength Score와 글로벌 테마 순위를 함께 봅니다. 하루 급등만 보지 말고 5일·20일 추세와 Breadth가 동시에 강해지는 테마를 우선 확인합니다.",
    },
    "대만 월별 매출": {
        "why": "대만은 TSMC를 비롯해 파운드리·ASIC·PCB·CCL·서버 등 AI 공급망 핵심 기업들이 월매출을 공시합니다. 분기 실적을 기다리기 전에 공급망의 실제 매출 방향을 월 단위로 확인할 수 있습니다.",
        "check": "개별 기업의 전년동월비(YoY)와 전월비(MoM), 그리고 같은 밸류체인 안에서 여러 회사가 동시에 개선되는지를 봅니다. 한 회사보다 공급망 전체의 동시 개선이 더 중요한 신호입니다.",
    },
    "미국 인버스 혼용 전략": {
        "why": "QQQ·TIP 월봉 6개월 이동평균 추세에 따라 상승장에는 QQQ·QLD·SOXX를 조건부 편입하고, 하락장에는 SPMO·PSQ를 운용하는 월간 리밸런싱 연구 전략입니다.",
        "check": "상승장 QLD는 QQQ 3개월 모멘텀 양수, SOXX는 6개월선 상회일 때 편입합니다. HYG/IEI 비율이 4개월선 이하이거나 QQQ 20일 변동성이 최근 구간을 제외한 과거 3년 중앙값의 2배 이상이면 QQQ 50%·현금 50%로 제한하고, 깊은 하락장에서 QQQ 252일 낙폭 -30% 이하와 전월 대비 변동성 하락이 동시 발생하면 PSQ를 현금으로 전환합니다. 월말 확정과 월중 임시 신호를 구분해야 합니다.",
    },
    "미국 52주 신고가 전략": {
        "why": "미국 시장에서 강한 업종 ETF는 상대강도가 높고 52주 신고가를 갱신하며 추세를 이어가는 경우가 많습니다. 감으로 고르지 않고 상대강도·신고가 돌파·추세 유지 규칙과 약세구간 Rotation을 점검하는 화면입니다.",
        "check": "현재 Regime과 순수 52W 전략의 최근 20일 SPY·QQQ 대비 초과수익을 함께 봅니다. 두 기준지수 모두에 -1% 이하로 뒤질 때만 WEAK_ROTATION으로 전환합니다. 약세 Regime에서는 빈 자리에 Rotation 후보를 넣되 기존 보유종목은 매도 이동평균 이탈 전까지 유지합니다.",
    },
    "미국 ETF 소라티노 및 상대강도": {
        "why": "수익률만 높은 업종보다 '하락 위험 대비 수익이 좋은 업종'과 '시장 대비 상대적으로 강한 업종'을 함께 찾기 위한 화면입니다. 주도업종의 지속성과 과열 여부를 동시에 볼 수 있습니다.",
        "check": "Mansfield RS와 6개월 SPY 대비 상대수익률로 강도를 보고, Sortino로 하방위험 대비 효율을 확인합니다. Breadth·정배열·30일 이격도까지 같이 보면서 강하지만 지나치게 과열된 업종인지 구분합니다.",
    },
    "한국 ETF 소라티노 및 상대강도": {
        "why": "국내 업종 ETF 중 KOSPI보다 강하면서 하락 위험 대비 성과가 좋은 업종을 찾기 위한 화면입니다. 단순 등락률보다 '주도력의 질'과 시장 내부 확산 정도를 같이 확인할 수 있습니다.",
        "check": "변동성 조정 모멘텀은 이평선 조건 없는 순위 하나만 보고, Sortino는 10일선·20일선·10주선 이상 조건을 각각 확인합니다. 여기에 Mansfield RS, KOSPI 대비 RS, Breadth, 쏠림, 정배열과 52주 신고가 전략을 함께 봅니다.",
    },
    "한국 ETF 좌수증가": {
        "why": "국내 업종·테마 ETF의 상장좌수 변화율을 확인합니다.",
        "check": "원본 업종_증가Top30 선정 기준을 유지하고 1일 좌수증감률 내림차순으로 표시합니다. 좌수 증가는 실제 주식 순매수와 동일하지 않습니다.",
    },
    "한국 일별 수급 동향 점검": {
        "why": "KRX의 사모·투신·연기금·외국인 실제 매수대금을 종목별 시가총액과 함께 비교해, 당일 어떤 종목에 자금이 강하게 들어왔는지 확인하는 화면입니다. 순매수가 아니라 각 투자주체의 거래대금_매수를 기준으로 봅니다.",
        "check": "시총대비 순위는 매수대금 ÷ 시가총액으로 작은 종목에 들어온 자금의 강도까지 비교하고, 절대매수금액 순위는 실제 매수 규모가 큰 종목을 봅니다. 사모·투신·연기금 평균순위는 세 기관의 시총대비 순위를 단순 평균한 값이며 외국인은 포함하지 않습니다. 각 표는 50등 이내 종목만 표시합니다.",
    },
    "한국 월단위 리밸런싱 투자전략": {
        "why": "국내 업종지수의 Breadth와 KOSPI 대비 상대강도를 이용해 월말마다 추세·비추세·회복·역추세 구간을 구분하고, 다음 달의 투자비중과 업종을 정하는 전략입니다.",
        "check": "V2.5 기준 Breadth 구간, KOSPI 252일 낙폭, 가격 기반 Fear & Greed, 26주 주간 상위 30% 반복진입 가점, 고변동성 역추세 제한과 최종 투자비중을 확인합니다. 월말 신호이므로 일중 변동보다 마지막 월말 신호와 다음 적용일을 중심으로 봅니다.",
    },
    "미국 월단위 리밸런싱 투자전략": {
        "why": "미국시장 Breadth와 NASDAQ/S&P500 상대강도, 업종 모멘텀, 금속 Overlay를 조합해 월말마다 다음 달의 주도 지수·업종과 투자비중을 결정하는 전략입니다.",
        "check": "V8.1 기준 NASDAQ 독주 여부, Breadth, 3개월 RS Top2, 비추세 Rank Momentum Top3, 금속 Overlay와 최종 투자비중을 확인합니다. 가장 최근 월말 신호와 선택 자산을 우선 봅니다.",
    },
}

_guide = PAGE_GUIDES.get(ACTIVE_PAGE)
if _guide:
    st.info(
        _guide["why"] +
        "\n\n" + _guide["check"]
    )
    st.caption("※ 하나의 지표만으로 매수·매도를 결정하기보다, 서로 다른 데이터가 같은 방향을 가리키는지 확인하는 점검용 화면입니다.")

# 수동 업데이트 전용 상태
for _k in ["liq","fg","canary","trend","rotation","ai","us_etf_charts","jp_tw_market","us_sector","kr_sector","kr_etf_shares","kr_flow","kr_sector_osc","kr_sio","kr_schedule","kr_backlog","kr_monthly","us_monthly","us_inverse"]:
    st.session_state.setdefault(_k+"_result", None)
    st.session_state.setdefault(_k+"_updated", None)

def updated_caption(key):
    t=st.session_state.get(key+"_updated")
    st.caption("마지막 업데이트: " + (t if t else "아직 업데이트하지 않음"))


# ============================================================
# v11: 대만 월매출 / 일본 반도체 월간 데이터
# 저장은 표(DataFrame)만 사용 -> 페이지를 열 때 그래프를 다시 그림
# ============================================================

TW_AI_UNIVERSE = {
    "파운드리": {
        "2330":"TSMC", "2303":"UMC", "5347":"VIS", "6770":"PSMC",
    },
    "소재·케미컬·포토마스크": {
        "2338":"Taiwan Mask", "4755":"San Fu Chemical", "4749":"AEMC",
        "4768":"Crystalwise", "4770":"ASC", "1727":"Chung Hwa Chemical",
    },
    "실리콘 웨이퍼": {
        "6488":"GlobalWafers", "5483":"SAS", "6182":"Wafer Works",
        "3532":"Formosa Sumco", "6640":"EPISIL",
    },
    "전공정 장비·소모품": {
        "3413":"Foxsemicon", "3680":"Gudeng", "3583":"Scientech", "3131":"GPTC",
    },
    "팹 건설·클린룸": {
        "2404":"UIS", "5536":"ACTER", "6139":"L&K Engineering", "6196":"Marketech",
    },
    "ASIC / IC설계": {
        "2454":"MediaTek", "3661":"Alchip", "3443":"Global Unichip", "3035":"Faraday",
        "2379":"Realtek", "3034":"Novatek", "6531":"Airoha", "4961":"Fitipower",
    },
    "IP·고속 인터페이스 IC": {
        "3529":"eMemory", "6643":"M31", "4966":"Parade", "5269":"ASMedia", "3227":"PixArt",
    },
    "아날로그·전력 IC": {
        "6286":"Richtek", "6415":"Silergy", "8081":"GMT",
    },
    "메모리 & 유통": {
        "2408":"Nanya Tech", "2344":"Winbond", "2337":"Macronix", "8299":"Phison",
        "3260":"ADATA", "2451":"Transcend", "5351":"Etron",
    },
    "화합물 반도체 (RF/SiC/GaN)": {
        "3105":"WIN Semi", "2455":"VPEC", "8086":"AWSC", "4971":"IET-KY",
    },
    "OSAT (후공정)": {
        "3711":"ASE", "6239":"PTI", "8150":"ChipMOS", "2449":"KYEC",
        "6257":"Sigurd", "3264":"Ardentec", "6147":"Chipbond",
    },
    "후공정(CoWoS)·테스트 장비": {
        "3413":"Foxsemicon", "3583":"Scientech", "6196":"Marketech", "3131":"GPTC",
        "6187":"All Ring", "6640":"EPISIL", "5443":"GPM",
    },
    "테스트 인터페이스": {
        "6515":"WinWay", "6223":"MPI", "6510":"CHPT",
    },
    "PCB / 기판": {
        "3037":"Unimicron", "3189":"Kinsus", "8046":"Nan Ya PCB", "4958":"Zhen Ding",
        "2313":"Compeq", "2367":"Unitech PCB", "8021":"Topoint",
    },
    "CCL·동박": {
        "2383":"Elite Material", "6213":"ITEQ", "6274":"TUC", "8358":"Co-Tech",
    },
    "MLCC": {
        "2327":"Yageo", "2492":"Walsin Tech", "3026":"Holy Stone", "6173":"PDC",
    },
    "광통신 / CPO": {
        "3081":"LandMark", "3363":"FOCI", "3163":"Browave", "4979":"LuxNet",
        "3450":"Elaser", "6442":"EZconn", "4908":"APAC Opto",
    },
    "네트워크 장비": {
        "2345":"Accton", "5388":"Sercomm", "3596":"Arcadyan", "6285":"WNC",
        "3380":"Alpha Networks", "3704":"Zyxel",
    },
    "광학렌즈": {
        "3008":"Largan", "3406":"GSEO",
    },
    "ODM / AI서버": {
        "2317":"Hon Hai", "2382":"Quanta", "3231":"Wistron", "6669":"Wiwynn", "2356":"Inventec",
    },
    "전력·파워서플라이·BBU": {
        "2308":"Delta", "6282":"AcBel", "2301":"Lite-On", "6412":"Chicony Power",
        "6781":"AES-KY", "3211":"Dynapack", "6121":"Simplo", "6409":"Voltronic",
    },
    "냉각": {
        "3324":"Auras", "3017":"AVC", "2421":"Sunonwealth", "3653":"Jentech",
        "8996":"Kaori", "6230":"Nidec Chaun-Choung",
    },
    "커넥터·케이블": {
        "3533":"LOTES", "3665":"BizLink-KY", "2392":"Cheng Uei", "4980":"ACON",
    },
    "서버 섀시·레일": {
        "8210":"Chenbro", "2059":"King Slide", "3693":"AIC", "6117":"In Win",
    },
    "BMC": {
        "5274":"ASPEED", "4919":"Nuvoton",
    },
    "IC 유통": {
        "3702":"WPG", "3036":"WT Micro", "8112":"Supreme",
    },
}

TW_TICKER_META = {}
for _cat, _members in TW_AI_UNIVERSE.items():
    for _ticker, _name in _members.items():
        # 중복 종목은 첫 카테고리를 대표 카테고리로 사용
        TW_TICKER_META.setdefault(str(_ticker), {"Name": _name, "Category": _cat})


def _clean_num(v):
    if pd.isna(v):
        return np.nan
    s = str(v).replace(",", "").replace("%", "").replace("−", "-").strip()
    if s in ("", "-", "--", "nan", "None"):
        return np.nan
    try:
        return float(s)
    except Exception:
        return np.nan


def _normalize_mops_table(df, year, month, market):
    if df is None or df.empty or df.shape[1] < 7:
        return pd.DataFrame()
    d = df.copy()
    # MOPS는 다중 헤더/중간 산업별 헤더가 섞이는 경우가 있어 위치 기반을 우선 사용
    if isinstance(d.columns, pd.MultiIndex):
        d.columns = [str(x[-1]) for x in d.columns]
    else:
        d.columns = [str(x) for x in d.columns]

    # 헤더 행이 본문에 들어온 형태 처리
    first = d.iloc[:, 0].astype(str).str.strip()
    header_hits = d.index[first.eq("公司代號")].tolist()
    if header_hits:
        h = header_hits[0]
        d.columns = [str(x).strip() for x in d.loc[h].tolist()]
        d = d.loc[d.index > h].copy()

    # 회사코드가 첫 열, 회사명이 둘째 열인 공식 월매출 표 구조 사용
    if d.shape[1] < 7:
        return pd.DataFrame()
    d = d.iloc[:, :10].copy()
    d.columns = ["Ticker","OfficialName","Revenue","PrevRevenue","YearAgoRevenue","MoM","YoY","CumRevenue","YearAgoCumRevenue","CumYoY"][:d.shape[1]]
    d["Ticker"] = d["Ticker"].astype(str).str.extract(r"(\d{4,6})", expand=False)
    d = d[d["Ticker"].isin(TW_TICKER_META.keys())].copy()
    if d.empty:
        return d
    for c in ["Revenue","PrevRevenue","YearAgoRevenue","MoM","YoY","CumRevenue","YearAgoCumRevenue","CumYoY"]:
        if c in d.columns:
            d[c] = d[c].map(_clean_num)
    d["Date"] = pd.Timestamp(year=year, month=month, day=1)
    d["Market"] = market
    d["Name"] = d["Ticker"].map(lambda x: TW_TICKER_META.get(x,{}).get("Name", x))
    d["Category"] = d["Ticker"].map(lambda x: TW_TICKER_META.get(x,{}).get("Category", "기타"))
    # MOPS 매출 단위는 천 TWD -> 화면에서는 1mn TWD
    d["Revenue_mn_TWD"] = d["Revenue"] / 1000.0
    keep = ["Date","Ticker","Name","Category","Market","Revenue","Revenue_mn_TWD","MoM","YoY"]
    return d[[c for c in keep if c in d.columns]]


def _fetch_mops_month(year, month, market):
    """공식 MOPS 과거 월매출 HTML. API key 불필요."""
    roc = year - 1911
    kind = "sii" if market == "TWSE" else "otc"
    headers = {"User-Agent":"Mozilla/5.0 (compatible; TaerinsDadDashboard/1.0)"}
    out = []
    # 국내/외국기업 파일 모두 시도. 없는 파일은 조용히 건너뜀.
    for domestic_flag in (0, 1):
        urls = [
            f"https://mopsov.twse.com.tw/nas/t21/{kind}/t21sc03_{roc}_{month}_{domestic_flag}.html",
            f"https://mops.twse.com.tw/nas/t21/{kind}/t21sc03_{roc}_{month}_{domestic_flag}.html",
        ]
        txt = None
        for url in urls:
            try:
                r = requests.get(url, headers=headers, timeout=25)
                if r.status_code == 200 and len(r.content) > 500:
                    r.encoding = "big5"
                    txt = r.text
                    break
            except Exception:
                continue
        if not txt:
            continue
        try:
            tables = pd.read_html(io.StringIO(txt))
        except Exception:
            continue
        for t in tables:
            try:
                z = _normalize_mops_table(t, year, month, market)
                if not z.empty:
                    out.append(z)
            except Exception:
                continue
    if not out:
        return pd.DataFrame()
    ans = pd.concat(out, ignore_index=True)
    return ans.drop_duplicates(["Date","Ticker"], keep="last")


def _fetch_tw_latest_openapi():
    """최신 회차는 TWSE/TPEX 공식 OpenAPI도 함께 사용해 늦은 신고를 보완."""
    endpoints = [
        ("TWSE", "https://openapi.twse.com.tw/v1/opendata/t187ap05_L"),
        ("TPEX", "https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap05_O"),
    ]
    rows=[]
    headers={"User-Agent":"Mozilla/5.0 (compatible; TaerinsDadDashboard/1.0)"}
    for market,url in endpoints:
        try:
            r=requests.get(url,headers=headers,timeout=30); r.raise_for_status()
            data=r.json()
        except Exception:
            continue
        for x in data if isinstance(data,list) else []:
            # 필드명이 시장별로 조금 달라도 키워드로 찾음
            def pick(words):
                for k,v in x.items():
                    ks=str(k)
                    if any(w in ks for w in words):
                        return v
                return None
            ticker=str(pick(["公司代號","公司代码","公司代码"]) or "").strip()
            m=re.search(r"\d{4,6}",ticker)
            if not m or m.group(0) not in TW_TICKER_META:
                continue
            ticker=m.group(0)
            ym=str(pick(["資料年月","资料年月"]) or "")
            ymn=re.sub(r"\D","",ym)
            date=None
            if len(ymn)>=5:
                try:
                    roc=int(ymn[:-2]); mo=int(ymn[-2:]); date=pd.Timestamp(roc+1911,mo,1)
                except Exception: pass
            if date is None:
                # 최신 데이터는 통상 전월 실적
                date=(pd.Timestamp.today().to_period("M")-1).to_timestamp()
            rev=_clean_num(pick(["當月營收","当月营收"]))
            mom=_clean_num(pick(["上月比較增減","上月比较增减","上月比較增減(%)"]))
            yoy=_clean_num(pick(["去年同月增減","去年同月增減(%)","去年同月增减"]))
            rows.append({
                "Date":date,"Ticker":ticker,"Name":TW_TICKER_META[ticker]["Name"],
                "Category":TW_TICKER_META[ticker]["Category"],"Market":market,
                "Revenue":rev,"Revenue_mn_TWD":rev/1000.0 if pd.notna(rev) else np.nan,
                "MoM":mom,"YoY":yoy,
            })
    return pd.DataFrame(rows)


def update_taiwan_revenue(existing=None):
    """대만 월매출 업데이트.

    - 화면/저장은 '현재 연도 포함 최근 4개 연도'만 유지한다.
      예: 2026 -> 2023~2026, 2027 -> 2024~2027, 2028 -> 2025~2028
    - 평소에는 최근 3개월만 재조회한다.
    - 유니버스가 바뀌었거나(예: Topoint 신규 추가), 이 정책으로 처음 업데이트하는 경우에는
      최근 4개 연도 전체를 자동 백필한다.
    """
    existing_df = None
    previous_universe = set()
    previous_policy = None

    if isinstance(existing, dict):
        if isinstance(existing.get("data"), pd.DataFrame):
            existing_df = existing["data"].copy()
        previous_universe = set(str(x) for x in (existing.get("universe_tickers") or []))
        previous_policy = existing.get("history_policy")

    today = pd.Timestamp.today().normalize()
    current_year = int(today.year)
    start_year = current_year - 3
    window_start = pd.Period(f"{start_year}-01", freq="M")
    end = today.to_period("M")
    current_universe = set(str(x) for x in TW_TICKER_META.keys())

    # v11.27 첫 업데이트 또는 종목 추가/삭제 시에는 4개 연도 전체를 다시 채운다.
    need_full_backfill = (
        existing_df is None
        or existing_df.empty
        or previous_policy != "rolling_4_calendar_years_v1"
        or previous_universe != current_universe
    )

    if need_full_backfill:
        start = window_start
    else:
        max_existing = pd.to_datetime(existing_df["Date"]).max().to_period("M")
        start = max(max_existing - 2, window_start)

    frames = []
    errors = []
    months = pd.period_range(start, end, freq="M")

    for i, per in enumerate(months):
        for market in ("TWSE", "TPEX"):
            try:
                z = _fetch_mops_month(per.year, per.month, market)
                if not z.empty:
                    frames.append(z)
            except Exception as e:
                errors.append(f"{per} {market}: {e}")
        if i and i % 12 == 0:
            time.sleep(0.25)

    try:
        latest = _fetch_tw_latest_openapi()
        if not latest.empty:
            frames.append(latest)
    except Exception as e:
        errors.append(f"latest openapi: {e}")

    new = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()

    if existing_df is not None and not existing_df.empty:
        all_df = pd.concat([existing_df, new], ignore_index=True)
    else:
        all_df = new

    if all_df.empty:
        raise RuntimeError("대만 MOPS에서 선택 종목의 월매출을 가져오지 못했습니다.")

    all_df["Date"] = pd.to_datetime(all_df["Date"])
    all_df["Ticker"] = all_df["Ticker"].astype(str)
    all_df = (
        all_df
        .sort_values(["Ticker", "Date"])
        .drop_duplicates(["Date", "Ticker"], keep="last")
    )

    # 저장 데이터도 최근 4개 연도만 유지해 장기 누적 용량을 막는다.
    all_df = all_df[
        all_df["Date"] >= window_start.to_timestamp()
    ].copy()

    # 공식 MoM/YoY가 없을 때 저장된 시계열에서 계산
    all_df["Revenue_mn_TWD"] = pd.to_numeric(all_df["Revenue_mn_TWD"], errors="coerce")
    calc_mom = all_df.groupby("Ticker")["Revenue_mn_TWD"].pct_change() * 100
    calc_yoy = all_df.groupby("Ticker")["Revenue_mn_TWD"].pct_change(12) * 100

    if "MoM" not in all_df:
        all_df["MoM"] = calc_mom
    else:
        all_df["MoM"] = pd.to_numeric(all_df["MoM"], errors="coerce").fillna(calc_mom)

    if "YoY" not in all_df:
        all_df["YoY"] = calc_yoy
    else:
        all_df["YoY"] = pd.to_numeric(all_df["YoY"], errors="coerce").fillna(calc_yoy)

    return {
        "data": all_df.reset_index(drop=True),
        "source": "Taiwan MOPS / TWSE / TPEX official monthly revenue",
        "errors": errors[-20:],
        "universe_count": len(TW_TICKER_META),
        "universe_tickers": sorted(current_universe),
        "history_policy": "rolling_4_calendar_years_v1",
        "history_start_year": start_year,
        "history_end_year": current_year,
        "full_backfill_this_run": bool(need_full_backfill),
    }


def _draw_tw_company_chart(df, ticker, name):
    current_year = int(pd.Timestamp.today().year)
    start_year = current_year - 3
    z = df[
        (df["Ticker"].astype(str) == str(ticker))
        & (df["Date"].dt.year.between(start_year, current_year))
    ].dropna(subset=["Date", "Revenue_mn_TWD"]).copy()

    if z.empty:
        st.caption("데이터 없음")
        return

    z["Year"] = z["Date"].dt.year
    z["Month"] = z["Date"].dt.month
    fig, ax = plt.subplots(figsize=(6.4, 3.0))

    # 항상 현재 연도 포함 최근 4개 연도 순서로 표시
    for yr in range(start_year, current_year + 1):
        g = z[z["Year"] == yr].sort_values("Month")
        if not g.empty:
            ax.plot(
                g["Month"], g["Revenue_mn_TWD"],
                marker="o", linewidth=1.7, label=str(yr)
            )

    ax.set_xlim(1, 12)
    ax.set_xticks([1, 3, 5, 7, 9, 11])
    ax.grid(alpha=.22)
    ax.set_ylabel("1mn TWD")
    if ax.get_legend_handles_labels()[0]:
        ax.legend(ncol=4, fontsize=8, frameon=False)
    plt.tight_layout()
    st.pyplot(fig, use_container_width=True)
    plt.close(fig)


def render_taiwan_revenue(result):
    if not isinstance(result,dict) or not isinstance(result.get("data"),pd.DataFrame) or result["data"].empty:
        st.info("저장된 대만 월매출 데이터가 없습니다."); return

    # 화면은 호출 시점 기준 현재 연도 포함 최근 4개 연도만 표시
    df = result["data"]
    if not pd.api.types.is_datetime64_any_dtype(df["Date"]):
        df = df.copy()
        df["Date"] = pd.to_datetime(df["Date"])

    current_year = int(pd.Timestamp.today().year)
    start_year = current_year - 3
    df = df[df["Date"].dt.year.between(start_year, current_year)].copy()
    if df.empty:
        st.info("최근 4개 연도에 표시할 대만 월매출 데이터가 없습니다.")
        return

    latest = df["Date"].max()
    st.caption(
        f"{latest.strftime('%Y.%m')} 실적 · {start_year}~{current_year} 최근 4개 연도 · "
        "단위 1mn TWD · 공식 MOPS 저장 데이터"
    )
    st.caption("메모리 절약형 표시: 전체 카테고리 요약은 즉시 보여주고, 선택한 카테고리의 기업 그래프만 생성합니다.")

    latest_df = df[df["Date"].eq(latest)]
    prev_date = (latest.to_period("M") - 12).to_timestamp()
    prev_df = df[df["Date"].eq(prev_date)]

    summary_rows = []
    available_categories = []
    ticker_series = df["Ticker"].astype(str)
    all_present = set(ticker_series.unique())

    for cat, members in TW_AI_UNIVERSE.items():
        tickers = list(members.keys())
        cat_latest = latest_df[latest_df["Ticker"].astype(str).isin(tickers)]
        present_count = len(cat_latest)
        cur = cat_latest["Revenue_mn_TWD"].sum(min_count=1)
        current_tickers = set(cat_latest["Ticker"].astype(str))
        prev = prev_df[prev_df["Ticker"].astype(str).isin(current_tickers)]["Revenue_mn_TWD"].sum(min_count=1)
        yoy = (cur / prev - 1) * 100 if pd.notna(cur) and pd.notna(prev) and prev != 0 else np.nan
        summary_rows.append({
            "밸류체인": cat,
            "기업수": f"{present_count}/{len(tickers)}",
            "합산 YoY": yoy,
        })
        if any(str(t) in all_present for t in tickers):
            available_categories.append(cat)

    summary = pd.DataFrame(summary_rows)
    if not summary.empty:
        view = summary.copy()
        view["합산 YoY"] = view["합산 YoY"].map(lambda x: f"{x:+.1f}%" if pd.notna(x) else "-")
        st.dataframe(view, use_container_width=True, hide_index=True)

    if not available_categories:
        st.info("표시 가능한 카테고리 데이터가 없습니다.")
        return

    selected_cat = st.selectbox(
        "그래프로 볼 밸류체인 선택",
        available_categories,
        key="tw_selected_category",
    )
    members = TW_AI_UNIVERSE[selected_cat]
    present = [(t, members[t]) for t in members if str(t) in all_present]

    st.markdown(f"### {selected_cat}")
    for j in range(0, len(present), 2):
        cols = st.columns(2)
        for k, (ticker, name) in enumerate(present[j:j+2]):
            with cols[k]:
                z = df[ticker_series == str(ticker)].sort_values("Date")
                if z.empty:
                    continue
                last = z.iloc[-1]
                st.markdown(f"**{name}** `{ticker}`  ·  **{last['Revenue_mn_TWD']:,.0f}**")
                _draw_tw_company_chart(df, ticker, name)
                if pd.notna(last.get("MoM")) and pd.notna(last.get("YoY")):
                    st.caption(f"전월비 {last['MoM']:+.1f}%   ·   전년비 {last['YoY']:+.1f}%")

    # matplotlib 객체/중간 객체 정리
    plt.close("all")
    gc.collect()


# ---------- 일본: 등록 필요 없는 Statistics Dashboard API ----------
def _walk_json(obj):
    if isinstance(obj,dict):
        yield obj
        for v in obj.values():
            yield from _walk_json(v)
    elif isinstance(obj,list):
        for v in obj:
            yield from _walk_json(v)


def _dict_value(d, needles):
    for k,v in d.items():
        kl=str(k).lower().replace("_","")
        if any(n.lower().replace("_","") in kl for n in needles):
            return v
    return None


def _dashboard_indicator_candidates(keyword, lang="EN"):
    url="https://dashboard.e-stat.go.jp/api/1.0/Json/getIndicatorInfo"
    r=requests.get(url,params={"Lang":lang,"SearchIndicatorWord":keyword},timeout=30,
                   headers={"User-Agent":"Mozilla/5.0 (compatible; TaerinsDadDashboard/1.0)"})
    r.raise_for_status(); js=r.json(); out=[]
    for d in _walk_json(js):
        code=_dict_value(d,["IndicatorCode","indicatorCd"]); name=_dict_value(d,["IndicatorName","indicatorNm","shortNm"])
        if code and name:
            c=str(code).strip(); n=str(name).strip()
            if re.fullmatch(r"\d{10,30}",c): out.append((c,n,d))
    seen=set(); uniq=[]
    for x in out:
        if x[0] not in seen: seen.add(x[0]); uniq.append(x)
    return uniq


def _pick_indicator(keywords, prefer_terms):
    cands=[]
    for kw in keywords:
        for lang in ("EN","JP"):
            try: cands.extend(_dashboard_indicator_candidates(kw,lang))
            except Exception: pass
    if not cands: return None,None
    def score(x):
        name=x[1].lower(); d=x[2]; sc=0
        for term,w in prefer_terms:
            if term.lower() in name: sc+=w
        cyc=str(_dict_value(d,["cycle"]) or "")
        rank=str(_dict_value(d,["regionalRank"]) or "")
        if cyc == "1": sc += 8
        if rank == "2": sc += 5
        return sc
    cands=sorted(cands,key=score,reverse=True)
    best=cands[0]
    return best[0],best[1],best[2]


def _parse_time_value_nodes(js):
    rows=[]
    for d in _walk_json(js):
        t=_dict_value(d,["Time","TimeCode","Date"])
        v=d.get("$") if "$" in d else _dict_value(d,["Value","DataValue","value"])
        if t is None or v is None: continue
        ts=str(t)
        # 202601 / 2026-01 / 2026年1月 등의 월만 채택
        nums=re.findall(r"\d+",ts)
        date=None
        try:
            if re.fullmatch(r"\d{6}",ts.strip()): date=pd.Timestamp(int(ts[:4]),int(ts[4:]),1)
            elif len(nums)>=2 and len(nums[0])==4: date=pd.Timestamp(int(nums[0]),int(nums[1]),1)
            elif len(nums)==1 and len(nums[0])>=6:
                x=nums[0]; date=pd.Timestamp(int(x[:4]),int(x[4:6]),1)
        except Exception: date=None
        val=_clean_num(v)
        if date is not None and pd.notna(val): rows.append((date,val))
    if not rows: return pd.DataFrame(columns=["Date","Value"])
    z=pd.DataFrame(rows,columns=["Date","Value"]).drop_duplicates("Date",keep="last").sort_values("Date")
    return z


def _fetch_dashboard_series(keywords, prefer_terms, seasonal=1):
    picked=_pick_indicator(keywords,prefer_terms)
    if not picked or len(picked) < 3: raise RuntimeError(f"지표 검색 실패: {keywords[0]}")
    code,name,meta=picked
    unit=str(_dict_value(meta,["unitNm","unit"]) or "")
    url="https://dashboard.e-stat.go.jp/api/1.0/Json/getData"
    base={"Cycle":1,"IndicatorCode":code,"Lang":"EN","MetaGetFlg":"Y","RegionalRank":2,"SectionHeaderFlg":1}
    trials=[seasonal, 1, 2]
    last_err=None
    for sa in dict.fromkeys(trials):
        try:
            params=dict(base); params["IsSeasonalAdjustment"]=sa
            r=requests.get(url,params=params,timeout=40,headers={"User-Agent":"Mozilla/5.0 (compatible; TaerinsDadDashboard/1.0)"})
            r.raise_for_status(); z=_parse_time_value_nodes(r.json())
            if not z.empty:
                return z,code,name,unit
        except Exception as e: last_err=e
    raise RuntimeError(f"지표 데이터 실패 {name}: {last_err}")



def _parse_month_label(value):
    """e-Stat 표의 다양한 월 표기(2026-03, 2026年3月, Mar. 2026 등)를 월초 Timestamp로 변환."""
    if value is None:
        return None
    x = str(value).strip()
    if not x or x.lower() == "nan":
        return None
    # 숫자형/일본어형
    m = re.search(r"(20\d{2})\s*[./年\-]?\s*(0?[1-9]|1[0-2])\s*月?", x)
    if m:
        try: return pd.Timestamp(int(m.group(1)), int(m.group(2)), 1)
        except Exception: pass
    m = re.search(r"\b(20\d{2})(0[1-9]|1[0-2])\b", x)
    if m:
        try: return pd.Timestamp(int(m.group(1)), int(m.group(2)), 1)
        except Exception: pass
    # 영문 월명
    months = {"jan":1,"feb":2,"mar":3,"apr":4,"may":5,"jun":6,"jul":7,"aug":8,"sep":9,"sept":9,"oct":10,"nov":11,"dec":12}
    low = x.lower().replace(",", " ")
    ym = re.search(r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z.]*\s+(20\d{2})\b", low)
    if ym:
        return pd.Timestamp(int(ym.group(2)), months[ym.group(1)], 1)
    ym = re.search(r"\b(20\d{2})\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z.]*\b", low)
    if ym:
        return pd.Timestamp(int(ym.group(1)), months[ym.group(2)], 1)
    return None


def _flatten_columns(cols):
    out=[]
    if isinstance(cols, pd.MultiIndex):
        for c in cols:
            vals = c if isinstance(c, tuple) else (c,)
            vals = [str(v).strip() for v in vals if pd.notna(v) and str(v).strip().lower() not in ("nan", "unnamed")]
            out.append(" ".join(vals))
    else:
        out=[str(c).strip() for c in cols]
    return out


def _extract_estat_dbview_series(sid, target_terms):
    """e-Stat 공개 dbview HTML을 API 키 없이 읽는 fallback. 표 방향이 달라도 시계열을 찾는다."""
    urls=[f"https://www.e-stat.go.jp/en/dbview?sid={sid}", f"https://www.e-stat.go.jp/dbview?sid={sid}"]
    last_err=None
    for url in urls:
        try:
            r=requests.get(url,timeout=50,headers={"User-Agent":"Mozilla/5.0 (compatible; TaerinsDadDashboard/1.1)"})
            r.raise_for_status()
            tables=pd.read_html(io.StringIO(r.text))
            found=[]
            terms=[str(x).lower() for x in target_terms]
            for t in tables:
                if t is None or t.empty:
                    continue
                d=t.copy()
                d.columns=_flatten_columns(d.columns)
                # 기존 오류 원인: float가 섞인 행을 str.join 하면서 예외 발생 -> 전부 str로 강제
                rowtext=d.apply(lambda row: " | ".join(map(str, row.values)), axis=1)
                mask=rowtext.map(lambda x:any(term in x.lower() for term in terms))

                # A. 대상이 행에 있고 월이 열인 표
                if mask.any():
                    for _, row in d.loc[mask].iterrows():
                        for c,v in row.items():
                            dt=_parse_month_label(c)
                            if dt is not None:
                                val=_clean_num(v)
                                if pd.notna(val): found.append((dt,val))

                # B. 대상이 열이고 월이 행인 표
                target_cols=[c for c in d.columns if any(term in str(c).lower() for term in terms)]
                if target_cols:
                    for _,row in d.iterrows():
                        dt=None
                        for vv in list(row.values)[:min(8,len(row))]:
                            dt=_parse_month_label(vv)
                            if dt is not None: break
                        if dt is None:
                            continue
                        for tc in target_cols:
                            val=_clean_num(row.get(tc))
                            if pd.notna(val):
                                found.append((dt,val)); break

                # C. 첫 열들이 계층명, 별도 Month 열이 있는 long-form 표
                date_cols=[c for c in d.columns if any(k in str(c).lower() for k in ["month","monthly","time","date","年月","月次"])]
                value_cols=[c for c in d.columns if any(k in str(c).lower() for k in ["value","値","index","mil.yen","million yen","金額"])]
                if mask.any() and date_cols and value_cols:
                    for _,row in d.loc[mask].iterrows():
                        dt=None
                        for dc in date_cols:
                            dt=_parse_month_label(row.get(dc))
                            if dt is not None: break
                        if dt is None: continue
                        for vc in value_cols:
                            val=_clean_num(row.get(vc))
                            if pd.notna(val): found.append((dt,val)); break

            if found:
                z=pd.DataFrame(found,columns=["Date","Value"])
                z["Date"]=pd.to_datetime(z["Date"])
                z["Value"]=pd.to_numeric(z["Value"],errors="coerce")
                z=z.dropna().drop_duplicates("Date",keep="last").sort_values("Date")
                if len(z): return z
            last_err=RuntimeError(f"e-Stat dbview {sid}에서 대상 시계열을 찾지 못했습니다.")
        except Exception as e:
            last_err=e
    raise RuntimeError(str(last_err) if last_err else f"e-Stat dbview {sid} 읽기 실패")


def _extract_estat_first_working(sids, terms):
    errs=[]
    for sid in sids:
        try:
            z=_extract_estat_dbview_series(sid,terms)
            if isinstance(z,pd.DataFrame) and not z.empty:
                return z, sid
        except Exception as e:
            errs.append(f"{sid}: {e}")
    raise RuntimeError(" / ".join(errs[-3:]))


JP_TARGETS = [
    {
        "label":"반도체·FPD 제조장비 생산지수",
        "keywords":["semiconductor manufacturing equipment","semiconductor flat panel display manufacturing","半導体 フラットパネルディスプレイ 製造装置"],
        "prefer":[("production",5),("index",4),("semiconductor",5),("manufacturing equipment",5),("flat",2)],
        "unit":"2020=100",
        "fallback_sids":["0004052177"],
        "fallback_terms":["1103006000","半導体・フラットパネルディスプレイ製造装置","semiconductor manufacturing equipment"],
    },
    {
        "label":"전자부품·디바이스 생산지수",
        "keywords":["electronic parts devices production index","electronic parts and devices","電子部品 デバイス"],
        "prefer":[("production",5),("index",4),("electronic",4),("parts",3),("device",3)],
        "unit":"2020=100",
        "fallback_sids":["0004052177"],
        "fallback_terms":["1105000000","電子部品・デバイス工業","electronic parts and devices"],
    },
    {
        "label":"집적회로(IC) 생산지수",
        "keywords":["integrated circuits production index","integrated circuit","集積回路"],
        "prefer":[("production",5),("index",4),("integrated circuit",6)],
        "unit":"2020=100",
        "fallback_sids":["0004052177"],
        "fallback_terms":["1105001000","集積回路","integrated circuit"],
    },
    {
        "label":"반도체 제조장비 수주",
        "keywords":["semiconductor making equipment machinery orders","semiconductor making equipment","半導体製造装置 機械受注"],
        "prefer":[("machinery orders",8),("semiconductor",5),("equipment",4)],
        "unit":"백만엔",
        "fallback_sids":["0003355268"],
        "fallback_terms":["Electronic and communication equipment_Semiconductor making equipment","Semiconductor making equipment","半導体製造装置"],
    },
    {
        "label":"반도체 제조장비 수출",
        "keywords":["semiconductor machinery export","semiconductor machinery","半導体製造装置 輸出"],
        "prefer":[("export",8),("semiconductor",5),("machinery",4)],
        "unit":"공식 원단위",
        # 2026 current + 2021~2025 historical table 순서로 시도
        "fallback_sids":["0004049327","0003425295"],
        "fallback_terms":["SEMICONDUCTOR MACHINERY","SEMICON MACHINERY ETC","半導体製造装置"],
    },
]


def update_japan_semiconductor(existing=None):
    frames=[]; meta=[]; errors=[]
    for target in JP_TARGETS:
        loaded=False
        api_err="검색 실패"
        # 1) 등록/키 없는 Statistics Dashboard API 우선
        try:
            z,code,name,unit=_fetch_dashboard_series(target["keywords"],target["prefer"],seasonal=1)
            if isinstance(z,pd.DataFrame) and not z.empty:
                z=z.copy(); z["Indicator"]=target["label"]; z["Unit"]=unit or target["unit"]
                frames.append(z)
                meta.append({"Indicator":target["label"],"Code":code,"OfficialName":name,"Unit":unit or target["unit"],"Source":"Statistics Dashboard"})
                loaded=True
        except Exception as e:
            api_err=e

        # 2) 상세 지표가 Dashboard에 없으면 공식 e-Stat 공개 표 fallback
        if not loaded:
            try:
                fb,sid=_extract_estat_first_working(target.get("fallback_sids",[]), target.get("fallback_terms",[]))
                fb=fb.copy(); fb["Indicator"]=target["label"]; fb["Unit"]=target["unit"]
                frames.append(fb)
                meta.append({"Indicator":target["label"],"Code":sid,"OfficialName":target["label"],"Unit":target["unit"],"Source":"e-Stat public table"})
                loaded=True
            except Exception as e2:
                errors.append(f"{target['label']}: Dashboard={api_err} / e-Stat={e2}")

    if not frames:
        raise RuntimeError("일본 공식 통계에서 반도체 월간 지표를 가져오지 못했습니다. " + " | ".join(errors[:3]))

    df=pd.concat(frames,ignore_index=True)
    df["Date"]=pd.to_datetime(df["Date"],errors="coerce")
    df["Value"]=pd.to_numeric(df["Value"],errors="coerce")
    df=df.dropna(subset=["Date","Value"]).sort_values(["Indicator","Date"])
    if isinstance(existing,dict) and isinstance(existing.get("data"),pd.DataFrame):
        old=existing["data"].copy()
        df=pd.concat([old,df],ignore_index=True).drop_duplicates(["Indicator","Date"],keep="last")
        df=df.sort_values(["Indicator","Date"])
    return {"data":df.reset_index(drop=True),"meta":meta,"errors":errors,
            "source":"Japan Statistics Dashboard / e-Stat / METI / Cabinet Office / Trade Statistics"}


def render_japan_semiconductor(result):
    if not isinstance(result,dict) or not isinstance(result.get("data"),pd.DataFrame) or result["data"].empty:
        st.info("저장된 일본 반도체 월간 데이터가 없습니다."); return
    df=result["data"].copy(); df["Date"]=pd.to_datetime(df["Date"])
    inds=list(df["Indicator"].dropna().unique())
    st.caption("일본 정부 통계 기반 · 저장된 숫자만으로 그래프를 재생성")
    st.caption("This service uses the API feature of Statistics Dashboard, but the contents of this service are not guaranteed by the Statistics Bureau of Japan.")
    # 최신 수치 카드
    cols=st.columns(min(4,max(1,len(inds))))
    for i,ind in enumerate(inds[:4]):
        z=df[df["Indicator"].eq(ind)].sort_values("Date")
        if z.empty: continue
        last=z.iloc[-1]; mom=z["Value"].pct_change().iloc[-1]*100 if len(z)>1 else np.nan
        yoy=z["Value"].pct_change(12).iloc[-1]*100 if len(z)>12 else np.nan
        with cols[i%len(cols)]:
            st.metric(ind, f"{last['Value']:,.1f}", f"MoM {mom:+.1f}% · YoY {yoy:+.1f}%" if pd.notna(yoy) else (f"MoM {mom:+.1f}%" if pd.notna(mom) else None))
    for ind in inds:
        z=df[df["Indicator"].eq(ind)].sort_values("Date").set_index("Date")
        with st.expander(ind, expanded=True):
            st.line_chart(z[["Value"]].tail(72),use_container_width=True)
            if len(z):
                q=z.reset_index().tail(18).copy(); q["MoM_%"]=q["Value"].pct_change()*100; q["YoY_%"]=q["Value"].pct_change(12)*100
                st.dataframe(q.sort_values("Date",ascending=False).head(12),use_container_width=True,hide_index=True,
                             column_config={"Date":st.column_config.DateColumn("월",format="YYYY-MM"),"Value":st.column_config.NumberColumn("값",format="%.2f"),"MoM_%":st.column_config.NumberColumn("MoM",format="%+.1f%%"),"YoY_%":st.column_config.NumberColumn("YoY",format="%+.1f%%")})
    if result.get("errors"):
        with st.expander("이번 업데이트에서 못 받은 지표"):
            for e in result["errors"]: st.caption(e)



# ============================================================
# v11.42 한국 SIO · 종목군별 과매도/과매수 점검
# - 입력 Excel 안의 YYYYMMDD / YYYY-MM-DD / YYYY.MM.DD 날짜 시트를 자동 인식
# - 결과는 요청한 전체추이 표 1개만 저장·표시
# ============================================================
_SIO_OVER_SOLD = -0.80
_SIO_OVER_BOUGHT = 0.80
_SIO_STRONG_OVER_BOUGHT = 0.90
_SIO_BOTTOM_WINDOW = 5
_SIO_NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_SIO_REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
_SIO_GROUP_ORDER = ["코스피200", "코스닥150", "코스피대형주"]


def _sio_text_cell(x):
    return '' if x is None else str(x).strip()


def _sio_norm_code(x):
    value = _sio_text_cell(x).upper().replace(' ', '')
    if value.startswith('A') and value[1:].isdigit():
        value = value[1:]
    if re.fullmatch(r'\d+\.0+', value):
        value = value.partition('.')[0]
    if re.fullmatch(r'\d{1,6}', value):
        return value.zfill(6)
    if re.fullmatch(r'[0-9A-Z]{6}', value):
        return value
    return None


def _sio_number(x):
    if x is None or x == '':
        return None
    try:
        value = float(str(x).replace(',', '').strip())
        return value if math.isfinite(value) else None
    except (ValueError, TypeError):
        return None


def _sio_date_from_sheet(name):
    found = re.fullmatch(r'(20\d{2})[.\-_]?(\d{2})[.\-_]?(\d{2})', str(name).strip())
    if not found:
        return None
    try:
        return datetime(*[int(s) for s in found.groups()]).date()
    except ValueError:
        return None


def _sio_xlsx_sheets(excel_bytes):
    result = {}
    with zipfile.ZipFile(io.BytesIO(excel_bytes)) as z:
        members = set(z.namelist())
        strings = []
        if 'xl/sharedStrings.xml' in members:
            sr = ET.fromstring(z.read('xl/sharedStrings.xml'))
            strings = [''.join(t.text or '' for t in si.iter(_SIO_NS + 't')) for si in sr.findall(_SIO_NS + 'si')]
        book = ET.fromstring(z.read('xl/workbook.xml'))
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        targets = {r.get('Id'): r.get('Target') for r in rels}
        for sheet in book.find(_SIO_NS + 'sheets').findall(_SIO_NS + 'sheet'):
            name = sheet.get('name')
            target = targets[sheet.get(_SIO_REL + 'id')].lstrip('/')
            path = target if target.startswith('xl/') else posixpath.normpath('xl/' + target)
            if path not in members:
                raise ValueError(f'시트 파일을 찾을 수 없음: {name} → {path}')
            records = []
            with z.open(path) as src:
                for _, element in ET.iterparse(src, events=('end',)):
                    if element.tag != _SIO_NS + 'row':
                        continue
                    row = {}
                    for c in element.findall(_SIO_NS + 'c'):
                        m = re.match(r'[A-Z]+', c.get('r', ''))
                        if not m:
                            continue
                        col = m.group(0)
                        v = c.find(_SIO_NS + 'v')
                        value = v.text if v is not None else None
                        if c.get('t') == 's' and value is not None:
                            value = strings[int(value)]
                        elif c.get('t') == 'inlineStr':
                            value = ''.join(t.text or '' for t in c.iter(_SIO_NS + 't'))
                        row[col] = value
                    records.append(row)
                    element.clear()
            result[name] = records
    return result


def _sio_read_categories(sheets):
    groups = {}
    for name, rows in sheets.items():
        if _sio_date_from_sheet(name) or not rows:
            continue
        if name not in _SIO_GROUP_ORDER:
            continue
        if '종목코드' not in _sio_text_cell(rows[0].get('A')):
            continue
        codes = [_sio_norm_code(r.get('A')) for r in rows[1:]]
        codes = [x for x in codes if x]
        if len(codes) >= 5:
            groups[name] = set(codes)
    missing = [g for g in _SIO_GROUP_ORDER if g not in groups]
    if missing:
        raise ValueError('필수 분류 시트 없음: ' + ', '.join(missing))
    return {g: groups[g] for g in _SIO_GROUP_ORDER}


def _sio_read_daily(sheets):
    dates = sorted((d, name) for name in sheets for d in [_sio_date_from_sheet(name)] if d)
    if not dates:
        raise ValueError('20261016 또는 2026-10-16 형태의 날짜 시트가 없습니다.')
    daily = []
    for date, name in dates:
        rows = sheets[name]
        if not rows or '종목코드' not in _sio_text_cell(rows[0].get('A')):
            raise ValueError(f'{name} 시트의 A1에 종목코드가 없습니다.')
        if '거래량' not in _sio_text_cell(rows[0].get('G')):
            raise ValueError(f'{name} 시트에 G열 거래량이 없습니다.')
        mapping = {}
        for row in rows[1:]:
            code = _sio_norm_code(row.get('A'))
            if code:
                mapping[code] = row
        daily.append((date, name, mapping))
    return daily


def _sio_calculate(daily, groups):
    results = {g: [] for g in groups}
    for date, tab, records in daily:
        for group, members in groups.items():
            up_vol = down_vol = up_point = down_point = 0.0
            for code in members:
                row = records.get(code)
                if not row:
                    continue
                volume = _sio_number(row.get('G'))
                start = _sio_number(row.get('C'))
                close = _sio_number(row.get('D'))
                pct = _sio_number(row.get('F'))
                if volume is None or volume <= 0:
                    continue
                if start is not None and close is not None and start > 0 and close > 0:
                    change = (close / start) - 1
                elif pct is not None:
                    change = pct / 100.0
                else:
                    continue
                if change > 1e-12:
                    up_vol += volume
                    up_point += change
                elif change < -1e-12:
                    down_vol += volume
                    down_point -= change
            total_vol = up_vol + down_vol
            total_point = up_point + down_point
            if not total_vol or not total_point:
                sio = None
                state = '계산불가'
            else:
                up_avg = ((up_vol / total_vol) + (up_point / total_point)) / 2.0
                down_avg = ((down_vol / total_vol) + (down_point / total_point)) / 2.0
                sio = up_avg if up_avg > down_avg else -down_avg
                state = '과매도' if sio <= _SIO_OVER_SOLD else ('과매수' if sio >= _SIO_OVER_BOUGHT else '중립')
            results[group].append({'date': date.isoformat(), 'sio': sio, 'state': state, 'bottom': False})

    # Bottom 판정은 계산하되 요청한 화면 표에는 별도 열로 표시하지 않는다.
    for group, rows in results.items():
        last_oversold_index = None
        for i, row in enumerate(rows):
            if last_oversold_index is not None and i - last_oversold_index > _SIO_BOTTOM_WINDOW:
                last_oversold_index = None
            if row['sio'] is None:
                continue
            if row['sio'] <= _SIO_OVER_SOLD:
                last_oversold_index = i
            elif last_oversold_index is not None:
                lag = i - last_oversold_index
                if row['sio'] >= _SIO_OVER_BOUGHT and 1 <= lag <= _SIO_BOTTOM_WINDOW:
                    row['bottom'] = True
                    last_oversold_index = None
    return results



# ============================================================
# 한국 일별 수급 동향: KRX 업로드형
# - 입력: 사모/투신/연기금/외국인/시가총액/코스피업종/코스닥업종 7개 시트
# - 순매수가 아니라 거래대금_매수 기준
# - 대시보드에는 요청한 Top50 표만 저장/표시
# ============================================================
def run_korea_daily_flow(excel_bytes):
    from io import BytesIO
    from collections import defaultdict
    from openpyxl import load_workbook

    required = {'사모', '투신', '연기금', '외국인', '시가총액', '코스피업종', '코스닥업종'}
    src = load_workbook(BytesIO(excel_bytes), read_only=True, data_only=True)
    if not required.issubset(set(src.sheetnames)):
        missing = sorted(required - set(src.sheetnames))
        src.close()
        raise ValueError('필요한 시트가 없습니다: ' + ', '.join(missing))

    def code6(x):
        if x is None:
            return ''
        if isinstance(x, (int, float)) and float(x).is_integer():
            s = str(int(x))
        else:
            s = str(x).strip().upper()
            if s.endswith('.0') and s[:-2].isdigit():
                s = s[:-2]
        return s.zfill(6)

    def as_won(x):
        if x is None or x == '':
            return 0.0
        if isinstance(x, str):
            x = x.replace(',', '').strip()
        try:
            return float(x)
        except Exception:
            return 0.0

    def as_rows(sheet, needed):
        it = sheet.iter_rows(values_only=True)
        headers = [str(h).strip() if h is not None else '' for h in next(it)]
        missing = set(needed) - set(headers)
        if missing:
            raise ValueError(f'{sheet.title} 시트에 필요한 열이 없습니다: {sorted(missing)}')
        pos = {name: headers.index(name) for name in needed}
        for row in it:
            yield {name: row[j] if j < len(row) else None for name, j in pos.items()}

    preferred_ending = re.compile(r'\d*우(?:B|C)?(?:\(전환\))?$')
    excluded_funds = {'KB발해인프라', '맥쿼리인프라', '맵스리얼티', '이리츠코크렙'}
    def keep_stock(code, name, market):
        if market not in {'KOSPI', 'KOSDAQ', 'KOSDAQ GLOBAL'}:
            return False
        if '스팩' in name or name.endswith('리츠') or name in excluded_funds:
            return False
        if preferred_ending.search(name) and code[-1] in '579KL':
            return False
        return True

    stocks = {}
    for r in as_rows(src['시가총액'], ['종목코드', '종목명', '시장구분', '시가총액']):
        code = code6(r['종목코드'])
        name = str(r['종목명'] or '').strip()
        market = str(r['시장구분'] or '').strip().upper()
        cap = as_won(r['시가총액'])
        if code and name and cap > 0 and keep_stock(code, name, market):
            stocks[code] = (name, market, cap)
    if not stocks:
        src.close()
        raise ValueError('시가총액 시트에서 분석할 보통주를 찾지 못했습니다.')

    industry = {}
    for sheet_name in ['코스피업종', '코스닥업종']:
        for r in as_rows(src[sheet_name], ['종목코드', '업종명']):
            code = code6(r['종목코드'])
            sector = str(r['업종명'] or '').strip()
            if code and sector:
                industry[code] = sector

    who_list = ['사모', '투신', '연기금', '외국인']
    buys = {w: defaultdict(float) for w in who_list}
    for who in who_list:
        for r in as_rows(src[who], ['종목코드', '거래대금_매수']):
            code = code6(r['종목코드'])
            if code in stocks:
                buys[who][code] += as_won(r['거래대금_매수'])
    src.close()

    codes = sorted(stocks)
    def make_rank_map(values):
        result = {}
        for position, value in enumerate(sorted(values, reverse=True), 1):
            if value not in result:
                result[value] = position
        return result

    rank_cap, rank_amt = {}, {}
    for who in who_list:
        ratios = [buys[who][c] / stocks[c][2] for c in codes]
        amounts = [buys[who][c] for c in codes]
        rm_ratio = make_rank_map(ratios)
        rm_amt = make_rank_map(amounts)
        rank_cap[who] = {c: rm_ratio[buys[who][c] / stocks[c][2]] for c in codes}
        rank_amt[who] = {c: rm_amt[buys[who][c]] for c in codes}

    inst = ['사모', '투신', '연기금']
    avg_cap = {c: sum(rank_cap[w][c] for w in inst) / 3.0 for c in codes}
    avg_amt = {c: sum(rank_amt[w][c] for w in inst) / 3.0 for c in codes}

    rows = []
    for c in codes:
        name, market, cap = stocks[c]
        row = {
            '종목코드': c,
            '종목명': name,
            '업종': industry.get(c, ''),
            '시장': market,
            '시가총액(억원)': cap / 1e8,
            '기관 시총대비 평균순위': avg_cap[c],
            '기관 절대매수금액 평균순위': avg_amt[c],
        }
        for who in who_list:
            amt = buys[who][c]
            row[f'{who} 매수(억원)'] = amt / 1e8
            row[f'{who} 시총대비(%)'] = (amt / cap) * 100 if cap else np.nan
            row[f'{who} 시총대비 순위'] = rank_cap[who][c]
            row[f'{who} 절대매수 순위'] = rank_amt[who][c]
        rows.append(row)
    all_df = pd.DataFrame(rows)

    def top_avg_cap():
        # 평균순위는 세 기관 개별순위의 산술평균이므로 '평균값 <= 50' 필터를 쓰면
        # 50개가 안 나올 수 있다. 평균순위가 좋은 순서대로 정확히 상위 50개를 표시한다.
        cols = ['종목코드','종목명','업종','시가총액(억원)',
                '사모 시총대비 순위','투신 시총대비 순위','연기금 시총대비 순위','기관 시총대비 평균순위']
        d = all_df[cols].copy()
        return d.sort_values(
            ['기관 시총대비 평균순위','시가총액(억원)'],
            ascending=[True,False]
        ).head(50).reset_index(drop=True)

    def top_avg_amt():
        # 절대매수금액 평균순위 역시 재랭킹하지 않고, 세 기관 순위 평균값이 좋은
        # 종목을 순서대로 정확히 상위 50개 표시한다.
        cols = ['종목코드','종목명','업종','시가총액(억원)',
                '사모 절대매수 순위','투신 절대매수 순위','연기금 절대매수 순위','기관 절대매수금액 평균순위']
        d = all_df[cols].copy()
        return d.sort_values(
            ['기관 절대매수금액 평균순위','시가총액(억원)'],
            ascending=[True,False]
        ).head(50).reset_index(drop=True)

    def top_ratio(who):
        rank_col = f'{who} 시총대비 순위'
        cols = ['종목코드','종목명','업종','시가총액(억원)',f'{who} 매수(억원)',f'{who} 시총대비(%)',rank_col]
        d = all_df.loc[all_df[rank_col] <= 50, cols].copy()
        return d.sort_values([rank_col, f'{who} 시총대비(%)'], ascending=[True,False]).reset_index(drop=True)

    def top_amount(who):
        rank_col = f'{who} 절대매수 순위'
        cols = ['종목코드','종목명','업종','시가총액(억원)',f'{who} 매수(억원)',rank_col]
        d = all_df.loc[all_df[rank_col] <= 50, cols].copy()
        return d.sort_values([rank_col, f'{who} 매수(억원)'], ascending=[True,False]).reset_index(drop=True)

    return {
        'stock_count': len(codes),
        'missing_industry': int(sum(not industry.get(c) for c in codes)),
        'foreign_amt_top50': top_amount('외국인'),
        'institution_avg_cap_top50': top_avg_cap(),
        'institution_avg_amt_top50': top_avg_amt(),
        'private_cap_top50': top_ratio('사모'),
        'trust_cap_top50': top_ratio('투신'),
        'pension_cap_top50': top_ratio('연기금'),
        'foreign_cap_top50': top_ratio('외국인'),
        'private_amt_top50': top_amount('사모'),
        'trust_amt_top50': top_amount('투신'),
        'pension_amt_top50': top_amount('연기금'),
    }


def _style_kr_flow_df(df):
    if df is None or len(df) == 0:
        return df
    fmt = {}
    for c in df.columns:
        if c == '시가총액(억원)' or c.endswith('매수(억원)'):
            fmt[c] = '{:,.2f}'
        elif c.endswith('시총대비(%)'):
            fmt[c] = '{:.5f}'
        elif '평균순위' in c:
            fmt[c] = '{:.2f}'
        elif c.endswith('순위'):
            fmt[c] = '{:,.0f}'
    try:
        return df.style.format(fmt).background_gradient(subset=[c for c in df.columns if c.endswith('순위') or '평균순위' in c], cmap='Reds_r')
    except Exception:
        return df


def render_korea_daily_flow(result):
    if not isinstance(result, dict):
        st.error('저장된 수급 결과 형식을 읽을 수 없습니다.')
        return
    st.caption(f"분석대상 보통주 {int(result.get('stock_count',0)):,}개 · 업종 미매칭 {int(result.get('missing_industry',0)):,}개")
    st.caption('※ 매수대금은 KRX 투자주체별 거래대금_매수 기준이며 순매수가 아닙니다. 기관 평균순위는 사모·투신·연기금 3개 개별순위의 산술평균이며 다시 RANK하지 않습니다.')

    st.markdown('## 1. 가장중요한 외국인 금액과 수급 동향 평균 등수')
    important_sections = [
        ('1) 외국인 금액대비 매수 50등', 'foreign_amt_top50'),
        ('2) 사모·투신·연기금 시총대비 평균 매수대비 상위 50개', 'institution_avg_cap_top50'),
        ('3) 사모·투신·연기금 절대매수금액 평균 등수 대비 상위 50개', 'institution_avg_amt_top50'),
    ]
    for title, key in important_sections:
        st.markdown(f'### {title}')
        df = result.get(key)
        if isinstance(df, pd.DataFrame) and not df.empty:
            st.dataframe(_style_kr_flow_df(df), use_container_width=True, hide_index=True)
        else:
            st.info('조건에 해당하는 종목이 없습니다.')

    st.markdown('---')
    st.markdown('## 2. 개별 수급 동향 체크')
    individual_sections = [
        ('1) 사모 시가총액대비 매수 50등', 'private_cap_top50'),
        ('2) 투신 시가총액대비 매수 50등', 'trust_cap_top50'),
        ('3) 연금 시가총액대비 매수 50등', 'pension_cap_top50'),
        ('4) 외국인 시가총액대비 매수 50등', 'foreign_cap_top50'),
        ('5) 사모 절대매수금액 대비 매수 50등', 'private_amt_top50'),
        ('6) 투신 절대매수금액 대비 매수 50등', 'trust_amt_top50'),
        ('7) 연기금 절대매수금액 대비 매수 50등', 'pension_amt_top50'),
    ]
    for title, key in individual_sections:
        st.markdown(f'### {title}')
        df = result.get(key)
        if isinstance(df, pd.DataFrame) and not df.empty:
            st.dataframe(_style_kr_flow_df(df), use_container_width=True, hide_index=True)
        else:
            st.info('조건에 해당하는 종목이 없습니다.')


def run_korea_sio(excel_bytes):
    sheets = _sio_xlsx_sheets(excel_bytes)
    groups = _sio_read_categories(sheets)
    daily = _sio_read_daily(sheets)
    results = _sio_calculate(daily, groups)
    group_names = list(groups.keys())
    dates = [r['date'] for r in results[group_names[0]]]
    rows = []
    for i, date in enumerate(dates):
        row = {'날짜': date}
        for g in group_names:
            row[g] = results[g][i]['sio']
        for g in group_names:
            row[g + ' 상태'] = results[g][i]['state']
        rows.append(row)
    table = pd.DataFrame(rows)
    return {
        'table': table,
        'groups': group_names,
        'count': len(dates),
        'start': dates[0],
        'end': dates[-1],
    }


def render_korea_sio_result(result):
    if not isinstance(result, dict) or not isinstance(result.get('table'), pd.DataFrame):
        st.error('저장된 SIO 결과 형식을 읽을 수 없습니다. 관리자가 최신 엑셀로 한 번 다시 계산해 주세요.')
        return
    df = result['table'].copy()
    groups = result.get('groups') or [g for g in _SIO_GROUP_ORDER if g in df.columns]
    count = int(result.get('count') or len(df))
    start = result.get('start') or (str(df.iloc[0]['날짜']) if len(df) else '')
    end = result.get('end') or (str(df.iloc[-1]['날짜']) if len(df) else '')

    st.markdown('### SIO | 종목군별 시장 내부 강도')
    st.caption('과매도 ≤ -80%: 파란색 | 과매수 ≥ +80%: 빨간색 | 강한 과매수 ≥ +90%: 진빨간색 | 5거래일 이내 매수 전환 = Bottom 통과')
    st.caption(f"{count}거래일 · {start} ~ {end} · 분류: " + ', '.join(groups))

    def _style_row(row):
        styles = [''] * len(row)
        cols = list(row.index)
        for g in groups:
            if g not in cols:
                continue
            j = cols.index(g)
            v = row[g]
            css = ''
            if pd.notna(v):
                if v <= _SIO_OVER_SOLD:
                    css = 'background-color:#0B5CAD;color:#FFFFFF;font-weight:800;'
                elif v >= _SIO_STRONG_OVER_BOUGHT:
                    css = 'background-color:#8B0000;color:#FFFFFF;font-weight:800;'
                elif v >= _SIO_OVER_BOUGHT:
                    css = 'background-color:#D93A3A;color:#FFFFFF;font-weight:800;'
            styles[j] = css
            state_col = g + ' 상태'
            if state_col in cols:
                k = cols.index(state_col)
                styles[k] = css if css else ''
        return styles

    fmt = {g: (lambda x: '' if pd.isna(x) else f'{x:.2%}') for g in groups}
    styler = df.style.format(fmt).apply(_style_row, axis=1)
    st.dataframe(
        styler,
        use_container_width=True,
        hide_index=True,
        height=min(650, 38 * (len(df) + 1) + 8),
    )


KOREA_FG_SRC = '# ============================================================\n# Full Code\n# KOSPI/KOSDAQ Fear & Greed Index + EMA20 + Oscillator + Index\n# + Elder Impulse\n# + Daily DeMark TD Setup (custom: Sell=4, Buy=2)\n#\n# 그래프 표시 기간: 최근 1년\n#\n# Fear & Greed 구성:\n# 1. 125일 모멘텀\n# 2. ATM Put/Call\n# 3. VKOSPI\n# 4. 10년 국채선물지수 - 5년 국채선물 추종지수\n# 5. RSI 10일\n#\n# 주의:\n# - 그래프를 1년 온전히 표시하려면 엑셀 원본에 최소 약 1년 7~8개월 이상의\n#   데이터가 있는 것이 좋습니다.\n# - 125일 이동평균 계산 전 구간은 Fear & Greed 값이 NaN이므로 표시되지 않습니다.\n# ============================================================\n\nimport pandas as pd\nimport numpy as np\nimport matplotlib.pyplot as plt\nfrom sklearn.preprocessing import MinMaxScaler\n\n\n# ============================================================\n# 0) 기본 설정\n# ============================================================\n\nplt.rcParams[\'axes.unicode_minus\'] = False\n\n# 한글 폰트가 설치된 Colab 환경이라면 아래 줄 사용\n# plt.rcParams[\'font.family\'] = \'NanumGothic\'\n\n# 그래프 표시 기간\nDISPLAY_MONTHS = 12\n\n\n# =============================\n# 색상 팔레트\n# =============================\n\nCOL_FG_INDEX = \'#1565C0\'       # Fear & Greed Index\nCOL_FG_EMA20 = \'#F57C00\'       # F&G EMA20\nCOL_OSC = \'#6A5ACD\'            # Oscillator\nCOL_PRICE = \'#2F2F2F\'          # 지수 가격\n\nCOL_SUPERMA = \'#FF8C00\'\nCOL_GAP = \'#00B3B3\'\n\nGRID_ALPHA = 0.3\n\n\n# ============================================================\n# 1) 엑셀 업로드 및 로드\n# ============================================================\n\n\n\nfile_name = io.BytesIO(EXCEL_BYTES)\n\nkospi_df = pd.read_excel(\n    file_name,\n    sheet_name=\'KOSPI\'\n)\n\nkosdaq_df = pd.read_excel(\n    file_name,\n    sheet_name=\'KOSDAQ\'\n)\n\n# 개인 순매수와 KOSPI 지수 데이터\n# 첫 번째 열은 날짜, 두 번째 열은 KOSPI 종가, 세 번째 열은 개인 순매수대금(억원)\nindividual_df = pd.read_excel(\n    file_name,\n    sheet_name=\'개인순매수와코스피지수\'\n)\n\n\n# ============================================================\n# 2) Date 컬럼 처리\n# ============================================================\n\ndef ensure_date_col(df):\n    df = df.copy()\n\n    if \'Date\' not in df.columns:\n        df = df.rename(\n            columns={df.columns[0]: \'Date\'}\n        )\n\n    df[\'Date\'] = pd.to_datetime(\n        df[\'Date\'],\n        errors=\'coerce\'\n    )\n\n    df = df.dropna(\n        subset=[\'Date\']\n    ).copy()\n\n    df = df.sort_values(\'Date\').reset_index(drop=True)\n\n    return df\n\n\nkospi_df = ensure_date_col(kospi_df)\nkosdaq_df = ensure_date_col(kosdaq_df)\n\n\ndef prepare_individual_flow(df):\n    """\n    개인순매수와코스피지수 시트를 표준 형태로 정리합니다.\n\n    기대 구조\n    - 1열: 날짜\n    - 2열: KOSPI 종가지수\n    - 3열: 개인 순매수대금(일간, 억원)\n    """\n    df = df.copy()\n\n    if df.shape[1] < 3:\n        raise ValueError(\n            "\'개인순매수와코스피지수\' 시트에는 최소 3개 열이 필요합니다."\n        )\n\n    df = df.iloc[:, :3].copy()\n    df.columns = [\n        \'Date\',\n        \'KOSPI_Close\',\n        \'Individual_NetBuy_100M\'\n    ]\n\n    df[\'Date\'] = pd.to_datetime(\n        df[\'Date\'],\n        errors=\'coerce\'\n    )\n\n    for col in [\n        \'KOSPI_Close\',\n        \'Individual_NetBuy_100M\'\n    ]:\n        df[col] = pd.to_numeric(\n            df[col],\n            errors=\'coerce\'\n        )\n\n    df = (\n        df.dropna(\n            subset=[\n                \'Date\',\n                \'KOSPI_Close\',\n                \'Individual_NetBuy_100M\'\n            ]\n        )\n        .sort_values(\'Date\')\n        .drop_duplicates(\'Date\', keep=\'last\')\n        .reset_index(drop=True)\n    )\n\n    # X축: KOSPI 일간 수익률(%)\n    df[\'KOSPI_Return_Pct\'] = (\n        df[\'KOSPI_Close\']\n        .pct_change()\n        * 100\n    )\n\n    # Y축: 개인 일간 순매수대금(조원)\n    # 원본 단위가 억원이므로 10,000으로 나눔\n    df[\'Individual_NetBuy_Trillion\'] = (\n        df[\'Individual_NetBuy_100M\']\n        / 10000\n    )\n\n    # 3사분면: KOSPI 하락 + 개인 순매도\n    df[\'Is_Third_Quadrant\'] = (\n        (df[\'KOSPI_Return_Pct\'] < 0)\n        & (df[\'Individual_NetBuy_Trillion\'] < 0)\n    )\n\n    return df\n\n\nindividual_flow = prepare_individual_flow(individual_df)\n\n\n# ============================================================\n# 3) 수치형 컬럼 변환\n# ============================================================\n\nkospi_cols = [\n    \'5년 국채선물 추종 지수\',\n    \'10년국채선물지수\',\n    \'코스피 200 변동성지수\',\n    \'코스피\',\n    \'최근월물 CALL ATM\',\n    \'최근월물 PUT ATM\'\n]\n\nkosdaq_cols = [\n    \'5년 국채선물 추종 지수\',\n    \'10년국채선물지수\',\n    \'코스피 200 변동성지수\',\n    \'코스닥\',\n    \'최근월물 CALL ATM\',\n    \'최근월물 PUT ATM\'\n]\n\n\ndef convert_numeric_columns(df, columns):\n    df = df.copy()\n\n    for col in columns:\n        if col not in df.columns:\n            raise KeyError(\n                f"엑셀에 필요한 컬럼이 없습니다: {col}"\n            )\n\n        df[col] = pd.to_numeric(\n            df[col],\n            errors=\'coerce\'\n        )\n\n    return df\n\n\nkospi = convert_numeric_columns(\n    kospi_df,\n    kospi_cols\n)\n\nkosdaq = convert_numeric_columns(\n    kosdaq_df,\n    kosdaq_cols\n)\n\n\n# ============================================================\n# 4) RSI 계산\n# ============================================================\n\ndef calculate_rsi(df, col, window=10):\n    df = df.copy()\n\n    delta = df[col].diff()\n\n    gain = (\n        delta.where(delta > 0, 0)\n        .rolling(window=window)\n        .mean()\n    )\n\n    loss = (\n        -delta.where(delta < 0, 0)\n        .rolling(window=window)\n        .mean()\n    )\n\n    rs = gain / loss.replace(0, np.nan)\n\n    df[f\'RSI_{window}\'] = (\n        100 - (100 / (1 + rs))\n    )\n\n    df.loc[\n        (loss == 0) & (gain > 0),\n        f\'RSI_{window}\'\n    ] = 100\n\n    return df\n\n\n# ============================================================\n# 5) Fear & Greed Index 계산\n# ============================================================\n\ndef calculate_fear_greed(\n    df,\n    index_col,\n    vix_col,\n    call_col,\n    put_col,\n    bond5_col,\n    bond10_col\n):\n    df = df.copy()\n\n    # 125일 모멘텀\n    df[\'MA125\'] = (\n        df[index_col]\n        .rolling(window=125)\n        .mean()\n    )\n\n    df[\'Momentum\'] = (\n        (df[index_col] - df[\'MA125\'])\n        / df[\'MA125\']\n        * 100\n    )\n\n    # ATM Put/Call\n    df[\'PutCall\'] = (\n        df[put_col]\n        / df[call_col].replace(0, np.nan)\n    )\n\n    # 변동성\n    df[\'Volatility\'] = df[vix_col]\n\n    # 국채선물 스프레드\n    df[\'BondDiff\'] = (\n        df[bond10_col]\n        - df[bond5_col]\n    )\n\n    df.replace(\n        [np.inf, -np.inf],\n        np.nan,\n        inplace=True\n    )\n\n    features = [\n        \'Momentum\',\n        \'PutCall\',\n        \'Volatility\',\n        \'BondDiff\',\n        \'RSI_10\'\n    ]\n\n    valid = df.dropna(\n        subset=features\n    ).index\n\n    df[\'Fear_Greed_Index\'] = np.nan\n    df[\'Fear_Greed_Score\'] = np.nan\n\n    if len(valid) == 0:\n        return df\n\n    scaler = MinMaxScaler()\n\n    scaled_features = scaler.fit_transform(\n        df.loc[valid, features]\n    )\n\n    scaled_df = pd.DataFrame(\n        scaled_features,\n        index=valid,\n        columns=[\n            \'Momentum_Scaled\',\n            \'PutCall_Scaled\',\n            \'Volatility_Scaled\',\n            \'BondDiff_Scaled\',\n            \'RSI_Scaled\'\n        ]\n    )\n\n    for col in scaled_df.columns:\n        df.loc[valid, col] = scaled_df[col]\n\n    df.loc[valid, \'Fear_Greed_Index\'] = (\n        df.loc[valid, \'Momentum_Scaled\'] * 0.20\n        + (1 - df.loc[valid, \'PutCall_Scaled\']) * 0.20\n        + (1 - df.loc[valid, \'Volatility_Scaled\']) * 0.20\n        + df.loc[valid, \'BondDiff_Scaled\'] * 0.20\n        + df.loc[valid, \'RSI_Scaled\'] * 0.20\n    )\n\n    df.loc[valid, \'Fear_Greed_Score\'] = (\n        df.loc[valid, \'Fear_Greed_Index\']\n        * 100\n    )\n\n    return df\n\n\n# ============================================================\n# 6) Fear & Greed MACD 및 EMA20\n# ============================================================\n\ndef calculate_macd(df, col=\'Fear_Greed_Index\'):\n    df = df.copy()\n\n    ema12 = (\n        df[col]\n        .ewm(span=12, adjust=False)\n        .mean()\n    )\n\n    ema26 = (\n        df[col]\n        .ewm(span=26, adjust=False)\n        .mean()\n    )\n\n    macd = ema12 - ema26\n\n    signal = (\n        macd\n        .ewm(span=9, adjust=False)\n        .mean()\n    )\n\n    df[\'FG_MACD\'] = macd\n    df[\'FG_Signal\'] = signal\n    df[\'Oscillator\'] = df[\'FG_MACD\'] - df[\'FG_Signal\']\n\n    df[\'FG_EMA20\'] = (\n        df[col]\n        .ewm(span=20, adjust=False)\n        .mean()\n    )\n\n    df[\'FG_EMA20_Score\'] = (\n        df[\'FG_EMA20\']\n        * 100\n    )\n\n    return df\n\n\n# ============================================================\n# 7) SuperMA 및 Gap%\n# ============================================================\n\ndef add_super_ma_gap(df, price_col, label):\n    df = df.copy()\n\n    for window in [20, 60, 120, 200]:\n        df[f\'{label}_MA{window}\'] = (\n            df[price_col]\n            .rolling(window)\n            .mean()\n        )\n\n    ma_columns = [\n        f\'{label}_MA20\',\n        f\'{label}_MA60\',\n        f\'{label}_MA120\',\n        f\'{label}_MA200\'\n    ]\n\n    df[f\'{label}_SuperMA\'] = (\n        df[ma_columns]\n        .mean(axis=1)\n    )\n\n    df[f\'{label}_GapPct\'] = (\n        (\n            df[price_col]\n            - df[f\'{label}_SuperMA\']\n        )\n        / df[f\'{label}_SuperMA\']\n        * 100\n    )\n\n    return df\n\n\n# ============================================================\n# 8) Elder Impulse 구성 요소\n# ============================================================\n\ndef add_impulse_components(df, price_col, label):\n    df = df.copy()\n\n    df[f\'{label}_EMA13\'] = (\n        df[price_col]\n        .ewm(span=13, adjust=False)\n        .mean()\n    )\n\n    ema12 = (\n        df[price_col]\n        .ewm(span=12, adjust=False)\n        .mean()\n    )\n\n    ema26 = (\n        df[price_col]\n        .ewm(span=26, adjust=False)\n        .mean()\n    )\n\n    macd = ema12 - ema26\n\n    signal = (\n        macd\n        .ewm(span=9, adjust=False)\n        .mean()\n    )\n\n    df[f\'{label}_MACD_Hist\'] = (\n        macd - signal\n    )\n\n    return df\n\n\ndef get_impulse_colors(df, ema_col, macd_col):\n    colors = []\n\n    for i in range(len(df)):\n        if i == 0:\n            colors.append(\'gray\')\n            continue\n\n        ema_up = (\n            df[ema_col].iloc[i]\n            > df[ema_col].iloc[i - 1]\n        )\n\n        ema_down = (\n            df[ema_col].iloc[i]\n            < df[ema_col].iloc[i - 1]\n        )\n\n        macd_up = (\n            df[macd_col].iloc[i]\n            > df[macd_col].iloc[i - 1]\n        )\n\n        macd_down = (\n            df[macd_col].iloc[i]\n            < df[macd_col].iloc[i - 1]\n        )\n\n        if ema_up and macd_up:\n            colors.append(\'green\')\n\n        elif ema_down and macd_down:\n            colors.append(\'red\')\n\n        else:\n            colors.append(\'blue\')\n\n    return colors\n\n\n# ============================================================\n# 9) DeMark TD Setup\n# ============================================================\n\ndef add_td_setup_counts(\n    df,\n    price_col,\n    label=\'TD\'\n):\n    df = df.copy()\n\n    prices = df[price_col].values\n\n    sell = np.zeros(len(df))\n    buy = np.zeros(len(df))\n\n    for i in range(len(df)):\n\n        if (\n            i >= 4\n            and np.isfinite(prices[i])\n            and np.isfinite(prices[i - 4])\n            and prices[i] > prices[i - 4]\n        ):\n            sell[i] = sell[i - 1] + 1\n        else:\n            sell[i] = 0\n\n        if (\n            i >= 2\n            and np.isfinite(prices[i])\n            and np.isfinite(prices[i - 2])\n            and prices[i] < prices[i - 2]\n        ):\n            buy[i] = buy[i - 1] + 1\n        else:\n            buy[i] = 0\n\n    df[f\'{label}_SellSetup\'] = sell\n    df[f\'{label}_BuySetup\'] = buy\n\n    return df\n\n\n# ============================================================\n# 10) 전체 파이프라인 실행\n# ============================================================\n\nkospi = calculate_rsi(\n    kospi,\n    \'코스피\',\n    window=10\n)\n\nkosdaq = calculate_rsi(\n    kosdaq,\n    \'코스닥\',\n    window=10\n)\n\n\nkospi = calculate_fear_greed(\n    kospi,\n    index_col=\'코스피\',\n    vix_col=\'코스피 200 변동성지수\',\n    call_col=\'최근월물 CALL ATM\',\n    put_col=\'최근월물 PUT ATM\',\n    bond5_col=\'5년 국채선물 추종 지수\',\n    bond10_col=\'10년국채선물지수\'\n)\n\nkosdaq = calculate_fear_greed(\n    kosdaq,\n    index_col=\'코스닥\',\n    vix_col=\'코스피 200 변동성지수\',\n    call_col=\'최근월물 CALL ATM\',\n    put_col=\'최근월물 PUT ATM\',\n    bond5_col=\'5년 국채선물 추종 지수\',\n    bond10_col=\'10년국채선물지수\'\n)\n\n\nkospi = calculate_macd(\n    kospi,\n    col=\'Fear_Greed_Index\'\n)\n\nkosdaq = calculate_macd(\n    kosdaq,\n    col=\'Fear_Greed_Index\'\n)\n\n\nkospi = add_super_ma_gap(\n    kospi,\n    price_col=\'코스피\',\n    label=\'KOSPI\'\n)\n\nkosdaq = add_super_ma_gap(\n    kosdaq,\n    price_col=\'코스닥\',\n    label=\'KOSDAQ\'\n)\n\n\nkospi = add_impulse_components(\n    kospi,\n    price_col=\'코스피\',\n    label=\'KOSPI\'\n)\n\nkosdaq = add_impulse_components(\n    kosdaq,\n    price_col=\'코스닥\',\n    label=\'KOSDAQ\'\n)\n\n\nkospi = add_td_setup_counts(\n    kospi,\n    price_col=\'코스피\',\n    label=\'TD\'\n)\n\nkosdaq = add_td_setup_counts(\n    kosdaq,\n    price_col=\'코스닥\',\n    label=\'TD\'\n)\n\n\n# ============================================================\n# 11) 최근 1년 데이터\n# ============================================================\n\nkospi_cutoff = (\n    kospi[\'Date\'].max()\n    - pd.DateOffset(months=DISPLAY_MONTHS)\n)\n\nkosdaq_cutoff = (\n    kosdaq[\'Date\'].max()\n    - pd.DateOffset(months=DISPLAY_MONTHS)\n)\n\n\nrecent_kospi = kospi[\n    kospi[\'Date\'] >= kospi_cutoff\n].dropna(\n    subset=[\n        \'Fear_Greed_Score\',\n        \'FG_EMA20_Score\',\n        \'Oscillator\',\n        \'코스피\'\n    ]\n).copy()\n\n\nrecent_kosdaq = kosdaq[\n    kosdaq[\'Date\'] >= kosdaq_cutoff\n].dropna(\n    subset=[\n        \'Fear_Greed_Score\',\n        \'FG_EMA20_Score\',\n        \'Oscillator\',\n        \'코스닥\'\n    ]\n).copy()\n\n\n# ============================================================\n# 12) Fear & Greed 통합 그래프\n# ============================================================\n\ndef plot_fg(\n    df,\n    price_col,\n    title\n):\n    if df.empty:\n        print(f"{title}: 표시할 데이터가 없습니다.")\n        return\n\n    fig, ax_fg = plt.subplots(\n        figsize=(18, 8)\n    )\n\n    fig.subplots_adjust(\n        right=0.82\n    )\n\n    # 왼쪽 축: Fear & Greed Index\n    line_fg, = ax_fg.plot(\n        df[\'Date\'],\n        df[\'Fear_Greed_Score\'],\n        color=COL_FG_INDEX,\n        linewidth=2.5,\n        label=\'Fear & Greed Index\'\n    )\n\n    line_ema20, = ax_fg.plot(\n        df[\'Date\'],\n        df[\'FG_EMA20_Score\'],\n        color=COL_FG_EMA20,\n        linewidth=2.1,\n        label=\'F&G EMA20\'\n    )\n\n    ax_fg.set_ylim(\n        0,\n        100\n    )\n\n    ax_fg.set_ylabel(\n        \'Fear & Greed Index\',\n        color=COL_FG_INDEX,\n        fontsize=11\n    )\n\n    ax_fg.tick_params(\n        axis=\'y\',\n        labelcolor=COL_FG_INDEX\n    )\n\n    for level in [20, 50, 80]:\n        ax_fg.axhline(\n            level,\n            color=\'gray\',\n            linestyle=\'--\',\n            linewidth=0.8,\n            alpha=0.5,\n            label=\'_nolegend_\'\n        )\n\n    ax_fg.grid(\n        True,\n        alpha=GRID_ALPHA\n    )\n\n    ax_fg.set_xlabel(\'Date\')\n\n\n    # 오른쪽 축 1: 가격\n    ax_price = ax_fg.twinx()\n\n    line_price, = ax_price.plot(\n        df[\'Date\'],\n        df[price_col],\n        color=COL_PRICE,\n        linewidth=1.6,\n        alpha=0.48,\n        label=price_col\n    )\n\n    ax_price.set_ylabel(\n        price_col,\n        color=COL_PRICE,\n        fontsize=11\n    )\n\n    ax_price.tick_params(\n        axis=\'y\',\n        labelcolor=COL_PRICE\n    )\n\n\n    # 오른쪽 축 2: Oscillator\n    ax_osc = ax_fg.twinx()\n\n    ax_osc.spines[\'right\'].set_position(\n        (\'axes\', 1.11)\n    )\n\n    line_osc, = ax_osc.plot(\n        df[\'Date\'],\n        df[\'Oscillator\'],\n        color=COL_OSC,\n        linewidth=2.0,\n        label=\'Fear & Greed Oscillator\'\n    )\n\n    ax_osc.axhline(\n        0,\n        color=COL_OSC,\n        linewidth=0.9,\n        alpha=0.7,\n        label=\'_nolegend_\'\n    )\n\n    ax_osc.set_ylabel(\n        \'Oscillator\',\n        color=COL_OSC,\n        fontsize=11\n    )\n\n    ax_osc.tick_params(\n        axis=\'y\',\n        labelcolor=COL_OSC\n    )\n\n\n    latest = df.iloc[-1]\n\n    latest_fg = latest[\'Fear_Greed_Score\']\n    latest_ema = latest[\'FG_EMA20_Score\']\n    latest_osc = latest[\'Oscillator\']\n\n\n    lines = [\n        line_fg,\n        line_ema20,\n        line_osc,\n        line_price\n    ]\n\n    labels = [\n        line.get_label()\n        for line in lines\n    ]\n\n    ax_fg.legend(\n        lines,\n        labels,\n        loc=\'upper left\',\n        ncol=2,\n        frameon=True\n    )\n\n\n    ax_fg.set_title(\n        f\'{title}\\n\'\n        f\'Fear & Greed {latest_fg:.1f} | \'\n        f\'EMA20 {latest_ema:.1f} | \'\n        f\'Oscillator {latest_osc:.4f}\',\n        fontsize=14\n    )\n\n    plt.show()\n\n\nplot_fg(\n    recent_kospi,\n    price_col=\'코스피\',\n    title=\'KOSPI – Fear & Greed Index + EMA20 + Oscillator (1 Year)\'\n)\n\nplot_fg(\n    recent_kosdaq,\n    price_col=\'코스닥\',\n    title=\'KOSDAQ – Fear & Greed Index + EMA20 + Oscillator (1 Year)\'\n)\n\n\n# ============================================================\n# 13) Elder Impulse System 그래프\n# ============================================================\n\ndef plot_impulse(\n    df,\n    price_col,\n    ema_col,\n    macd_col,\n    title\n):\n    if df.empty:\n        print(f"{title}: 표시할 데이터가 없습니다.")\n        return\n\n    colors = get_impulse_colors(\n        df,\n        ema_col,\n        macd_col\n    )\n\n    plt.figure(\n        figsize=(18, 7)\n    )\n\n    plt.plot(\n        df[\'Date\'],\n        df[price_col],\n        color=COL_PRICE,\n        linewidth=1.5\n    )\n\n    plt.scatter(\n        df[\'Date\'],\n        df[price_col],\n        c=colors,\n        s=20\n    )\n\n    plt.grid(\n        True,\n        alpha=GRID_ALPHA\n    )\n\n    plt.title(title)\n\n    plt.tight_layout()\n\n    plt.show()\n\n\nplot_impulse(\n    recent_kospi,\n    price_col=\'코스피\',\n    ema_col=\'KOSPI_EMA13\',\n    macd_col=\'KOSPI_MACD_Hist\',\n    title=\'KOSPI – Elder Impulse System (1 Year)\'\n)\n\nplot_impulse(\n    recent_kosdaq,\n    price_col=\'코스닥\',\n    ema_col=\'KOSDAQ_EMA13\',\n    macd_col=\'KOSDAQ_MACD_Hist\',\n    title=\'KOSDAQ – Elder Impulse System (1 Year)\'\n)\n\n\n# ============================================================\n# 14) Daily DeMark TD Setup 그래프\n# ============================================================\n\ndef plot_demark_daily(\n    df,\n    price_col,\n    title,\n    display_months=12\n):\n    df = df.copy()\n\n    if df.empty:\n        print(f"{title}: 표시할 데이터가 없습니다.")\n        return\n\n    cutoff = (\n        df[\'Date\'].max()\n        - pd.DateOffset(months=display_months)\n    )\n\n    df = df[\n        df[\'Date\'] >= cutoff\n    ].copy()\n\n    if (\n        \'TD_SellSetup\' not in df.columns\n        or \'TD_BuySetup\' not in df.columns\n    ):\n        df = add_td_setup_counts(\n            df,\n            price_col,\n            label=\'TD\'\n        )\n\n    fig, ax_price = plt.subplots(\n        figsize=(18, 7)\n    )\n\n    line_price, = ax_price.plot(\n        df[\'Date\'],\n        df[price_col],\n        color=COL_PRICE,\n        linewidth=1.5,\n        label=price_col\n    )\n\n    ax_price.set_ylabel(\n        price_col,\n        color=COL_PRICE\n    )\n\n    ax_price.tick_params(\n        axis=\'y\',\n        labelcolor=COL_PRICE\n    )\n\n    ax_price.grid(\n        True,\n        alpha=GRID_ALPHA\n    )\n\n\n    ax_td = ax_price.twinx()\n\n    line_sell, = ax_td.plot(\n        df[\'Date\'],\n        df[\'TD_SellSetup\'],\n        color=\'red\',\n        linewidth=1.2,\n        label=\'TD Sell Setup\'\n    )\n\n    line_buy, = ax_td.plot(\n        df[\'Date\'],\n        df[\'TD_BuySetup\'],\n        color=\'blue\',\n        linewidth=1.2,\n        label=\'TD Buy Setup\'\n    )\n\n    ax_td.set_ylabel(\n        \'TD Setup Count\'\n    )\n\n    max_td = float(\n        df[\n            [\n                \'TD_SellSetup\',\n                \'TD_BuySetup\'\n            ]\n        ]\n        .max()\n        .max()\n    )\n\n    ax_td.set_ylim(\n        0,\n        max_td + 2\n    )\n\n\n    lines = [\n        line_price,\n        line_sell,\n        line_buy\n    ]\n\n    ax_price.legend(\n        lines,\n        [\n            line.get_label()\n            for line in lines\n        ],\n        loc=\'upper left\'\n    )\n\n    ax_price.set_title(title)\n\n    plt.tight_layout()\n\n    plt.show()\n\n\nplot_demark_daily(\n    kospi,\n    price_col=\'코스피\',\n    title=\'KOSPI – Daily DeMark TD Setup (Sell=4, Buy=2, 1 Year)\',\n    display_months=DISPLAY_MONTHS\n)\n\nplot_demark_daily(\n    kosdaq,\n    price_col=\'코스닥\',\n    title=\'KOSDAQ – Daily DeMark TD Setup (Sell=4, Buy=2, 1 Year)\',\n    display_months=DISPLAY_MONTHS\n)\n\n\n# ============================================================\n# 15) 최신 수치 출력\n# ============================================================\n\ndef print_latest_status(\n    df,\n    market_name,\n    price_col\n):\n    valid = df.dropna(\n        subset=[\n            \'Fear_Greed_Score\',\n            \'FG_EMA20_Score\',\n            \'FG_MACD\',\n            \'FG_Signal\',\n            \'Oscillator\',\n            price_col\n        ]\n    )\n\n    if valid.empty:\n        print(\n            f\'{market_name}: 계산 가능한 데이터가 없습니다.\'\n        )\n        return\n\n    latest = valid.iloc[-1]\n\n    print(\'=\' * 60)\n    print(f\'{market_name} 최신 Fear & Greed\')\n    print(\'=\' * 60)\n\n    print(\n        f"기준일: "\n        f"{latest[\'Date\'].strftime(\'%Y-%m-%d\')}"\n    )\n\n    print(\n        f"{price_col}: "\n        f"{latest[price_col]:,.2f}"\n    )\n\n    print(\n        f"Fear & Greed Index: "\n        f"{latest[\'Fear_Greed_Score\']:.2f}"\n    )\n\n    print(\n        f"F&G EMA20: "\n        f"{latest[\'FG_EMA20_Score\']:.2f}"\n    )\n\n    print(\n        f"MACD: "\n        f"{latest[\'FG_MACD\']:.6f}"\n    )\n\n    print(\n        f"Signal: "\n        f"{latest[\'FG_Signal\']:.6f}"\n    )\n\n    print(\n        f"Oscillator: "\n        f"{latest[\'Oscillator\']:.6f}"\n    )\n\n\nprint_latest_status(\n    kospi,\n    market_name=\'KOSPI\',\n    price_col=\'코스피\'\n)\n\nprint_latest_status(\n    kosdaq,\n    market_name=\'KOSDAQ\',\n    price_col=\'코스닥\'\n)\n\n# ============================================================\n# 16) 개인 수급 Capitulation(항복) 산점도\n# ============================================================\n\n# 판정 논리\n# - X축: KOSPI 일간 수익률(%)\n# - Y축: 개인 일간 순매수대금(조원)\n# - 3사분면: 지수 하락 + 개인 순매도\n# - 개인 항복(Capitulation): 3사분면이 2거래일 이상 연속 발생\n#\n# 색상\n# - 회색: 과거 데이터\n# - 주황: 올해 데이터(3사분면 제외)\n# - 노랑: 올해의 단발성 3사분면\n# - 빨강: 최신 연속 3사분면 구간(개인 항복 후보)\n\nCAPITULATION_MIN_CONSECUTIVE_DAYS = 2\nCAPITULATION_DISPLAY_MONTHS = 12\nLABEL_RETURN_THRESHOLD = 5.0       # 수익률 절대값이 이 이상이면 날짜 표시\nLABEL_FLOW_THRESHOLD = 1.5         # 개인 순매수 절대값(조원)이 이 이상이면 날짜 표시\n\n\ndef find_latest_true_streak(mask, min_length=2):\n    """\n    True가 연속된 가장 최근 구간의 인덱스를 반환합니다.\n    연속 길이가 min_length보다 짧으면 빈 리스트를 반환합니다.\n    """\n    mask = pd.Series(mask).fillna(False).astype(bool).reset_index(drop=True)\n\n    latest_streak = []\n    current_streak = []\n\n    for i, flag in enumerate(mask):\n        if flag:\n            current_streak.append(i)\n        else:\n            if len(current_streak) >= min_length:\n                latest_streak = current_streak.copy()\n            current_streak = []\n\n    if len(current_streak) >= min_length:\n        latest_streak = current_streak.copy()\n\n    return latest_streak\n\n\ndef plot_individual_capitulation(\n    df,\n    display_months=12,\n    min_consecutive_days=2\n):\n    df = df.copy().dropna(\n        subset=[\n            \'KOSPI_Return_Pct\',\n            \'Individual_NetBuy_Trillion\'\n        ]\n    )\n\n    if df.empty:\n        print(\'Individual capitulation chart: no data available.\')\n        return\n\n    cutoff = (\n        df[\'Date\'].max()\n        - pd.DateOffset(months=display_months)\n    )\n\n    plot_df = (\n        df[df[\'Date\'] >= cutoff]\n        .copy()\n        .reset_index(drop=True)\n    )\n\n    if plot_df.empty:\n        print(\'Individual capitulation chart: no data in the selected period.\')\n        return\n\n    latest_year = int(plot_df[\'Date\'].max().year)\n    is_current_year = plot_df[\'Date\'].dt.year == latest_year\n    is_q3 = plot_df[\'Is_Third_Quadrant\']\n\n    # 최신 연속 3사분면 구간만 빨간색으로 강조\n    latest_streak_positions = find_latest_true_streak(\n        is_q3,\n        min_length=min_consecutive_days\n    )\n\n    plot_df[\'Is_Capitulation\'] = False\n\n    if latest_streak_positions:\n        plot_df.loc[\n            latest_streak_positions,\n            \'Is_Capitulation\'\n        ] = True\n\n    fig, ax = plt.subplots(figsize=(14, 10))\n\n    x = plot_df[\'KOSPI_Return_Pct\']\n    y = plot_df[\'Individual_NetBuy_Trillion\']\n\n    # 축 범위를 데이터에 맞게 대칭적으로 설정\n    x_limit = max(5, np.ceil(np.nanmax(np.abs(x)) / 5) * 5)\n    y_limit = max(2, np.ceil(np.nanmax(np.abs(y)) / 2) * 2)\n\n    ax.set_xlim(-x_limit, x_limit)\n    ax.set_ylim(-y_limit, y_limit)\n\n    # 3사분면 음영\n    ax.axvspan(\n        -x_limit,\n        0,\n        ymin=0,\n        ymax=0.5,\n        color=\'#FFCDD2\',\n        alpha=0.45,\n        zorder=0\n    )\n\n    # 기준선\n    ax.axhline(0, color=\'gray\', linewidth=1.1)\n    ax.axvline(0, color=\'gray\', linewidth=1.1)\n\n    # 과거 데이터\n    historical = ~is_current_year\n    ax.scatter(\n        plot_df.loc[historical, \'KOSPI_Return_Pct\'],\n        plot_df.loc[historical, \'Individual_NetBuy_Trillion\'],\n        s=90,\n        color=\'#B0BEC5\',\n        edgecolor=\'#546E7A\',\n        linewidth=1.0,\n        alpha=0.82,\n        label=\'Historical Data\',\n        zorder=2\n    )\n\n    # 올해 일반 데이터\n    current_normal = (\n        is_current_year\n        & ~is_q3\n        & ~plot_df[\'Is_Capitulation\']\n    )\n    ax.scatter(\n        plot_df.loc[current_normal, \'KOSPI_Return_Pct\'],\n        plot_df.loc[current_normal, \'Individual_NetBuy_Trillion\'],\n        s=135,\n        color=\'#F57C00\',\n        edgecolor=\'#455A64\',\n        linewidth=1.2,\n        alpha=0.9,\n        label=f\'{latest_year}\',\n        zorder=3\n    )\n\n    # 올해 단발성 3사분면\n    current_q3 = (\n        is_current_year\n        & is_q3\n        & ~plot_df[\'Is_Capitulation\']\n    )\n    ax.scatter(\n        plot_df.loc[current_q3, \'KOSPI_Return_Pct\'],\n        plot_df.loc[current_q3, \'Individual_NetBuy_Trillion\'],\n        s=155,\n        color=\'#FFC107\',\n        edgecolor=\'#455A64\',\n        linewidth=1.3,\n        alpha=0.95,\n        label=\'Third Quadrant (Single Day)\',\n        zorder=4\n    )\n\n    # 개인 항복 후보\n    capitulation = plot_df[\'Is_Capitulation\']\n    ax.scatter(\n        plot_df.loc[capitulation, \'KOSPI_Return_Pct\'],\n        plot_df.loc[capitulation, \'Individual_NetBuy_Trillion\'],\n        s=300,\n        color=\'red\',\n        edgecolor=\'darkred\',\n        linewidth=1.5,\n        alpha=0.95,\n        label=\'Capitulation Candidate\',\n        zorder=6\n    )\n\n    # 전체 데이터 회귀선\n    if len(plot_df) >= 2 and x.nunique() >= 2:\n        slope, intercept = np.polyfit(x, y, 1)\n        x_line = np.linspace(x.min(), x.max(), 200)\n        y_line = slope * x_line + intercept\n\n        corr = x.corr(y)\n\n        ax.plot(\n            x_line,\n            y_line,\n            linestyle=\':\',\n            linewidth=3.0,\n            color=\'#1565C0\',\n            label=f\'Regression Line (Correlation {corr:.2f})\',\n            zorder=1\n        )\n\n    # 올해 중요 날짜와 항복 후보에 날짜 라벨 표시\n    label_mask = (\n        is_current_year\n        & (\n            (plot_df[\'KOSPI_Return_Pct\'].abs() >= LABEL_RETURN_THRESHOLD)\n            | (\n                plot_df[\'Individual_NetBuy_Trillion\'].abs()\n                >= LABEL_FLOW_THRESHOLD\n            )\n            | plot_df[\'Is_Capitulation\']\n        )\n    )\n\n    for _, row in plot_df[label_mask].iterrows():\n        date_label = row[\'Date\'].strftime(\'%b %d\')\n\n        if row[\'Is_Capitulation\']:\n            text_color = \'red\'\n            font_size = 13\n            font_weight = \'bold\'\n        elif row[\'Is_Third_Quadrant\']:\n            text_color = \'#8D6E00\'\n            font_size = 10\n            font_weight = \'bold\'\n        else:\n            text_color = \'#E65100\'\n            font_size = 10\n            font_weight = \'bold\'\n\n        # 점 위치에 따라 라벨 방향 자동 조절\n        x_offset = 8 if row[\'KOSPI_Return_Pct\'] >= 0 else -8\n        y_offset = 10 if row[\'Individual_NetBuy_Trillion\'] >= 0 else -14\n        horizontal_alignment = (\n            \'left\'\n            if x_offset > 0\n            else \'right\'\n        )\n\n        ax.annotate(\n            date_label,\n            xy=(\n                row[\'KOSPI_Return_Pct\'],\n                row[\'Individual_NetBuy_Trillion\']\n            ),\n            xytext=(x_offset, y_offset),\n            textcoords=\'offset points\',\n            ha=horizontal_alignment,\n            va=\'bottom\' if y_offset > 0 else \'top\',\n            fontsize=font_size,\n            fontweight=font_weight,\n            color=text_color,\n            zorder=7\n        )\n\n    ax.text(\n        -x_limit * 0.92,\n        -y_limit * 0.88,\n        \'Third Quadrant\\nKOSPI Down + Individuals Net Selling\',\n        color=\'red\',\n        fontsize=15,\n        fontweight=\'bold\',\n        ha=\'left\',\n        va=\'bottom\'\n    )\n\n    latest_row = plot_df.iloc[-1]\n    latest_date = latest_row[\'Date\'].strftime(\'%Y-%m-%d\')\n\n    if latest_row[\'Is_Capitulation\']:\n        status = (\n            f\'Capitulation candidate: \'\n            f\'{int(plot_df["Is_Capitulation"].sum())} consecutive trading days in Q3\'\n        )\n    elif latest_row[\'Is_Third_Quadrant\']:\n        status = \'Entered Q3: confirmation requires another day\'\n    else:\n        status = \'No individual capitulation signal\'\n\n    ax.set_title(\n        \'KOSPI Daily Return vs Individual Net Buying\\n\'\n        f\'As of {latest_date} | {status}\',\n        fontsize=16,\n        fontweight=\'bold\'\n    )\n\n    ax.set_xlabel(\'KOSPI Daily Return (%)\', fontsize=12)\n    ax.set_ylabel(\'Individual Net Buying (KRW Trillion)\', fontsize=12)\n    ax.grid(True, linestyle=\':\', alpha=0.35)\n    ax.legend(loc=\'best\', frameon=True)\n\n    plt.tight_layout()\n    plt.show()\n\n    return plot_df\n\n\ncapitulation_result = plot_individual_capitulation(\n    individual_flow,\n    display_months=CAPITULATION_DISPLAY_MONTHS,\n    min_consecutive_days=CAPITULATION_MIN_CONSECUTIVE_DAYS\n)\n\n\n# ============================================================\n# 17) 개인 항복 최신 상태 출력\n# ============================================================\n\ndef print_capitulation_status(\n    result_df,\n    min_consecutive_days=2\n):\n    if result_df is None or result_df.empty:\n        print(\'개인 항복 상태: 계산 가능한 데이터가 없습니다.\')\n        return\n\n    latest = result_df.iloc[-1]\n\n    # 마지막 날짜까지 이어진 현재 3사분면 연속 일수 계산\n    current_streak = 0\n\n    for flag in result_df[\'Is_Third_Quadrant\'].iloc[::-1]:\n        if bool(flag):\n            current_streak += 1\n        else:\n            break\n\n    print(\'=\' * 60)\n    print(\'개인 수급 Capitulation(항복) 최신 상태\')\n    print(\'=\' * 60)\n    print(f"기준일: {latest[\'Date\'].strftime(\'%Y-%m-%d\')}")\n    print(f"KOSPI 일간 수익률: {latest[\'KOSPI_Return_Pct\']:.2f}%")\n    print(\n        \'개인 순매수대금: \'\n        f"{latest[\'Individual_NetBuy_Trillion\']:.2f}조원"\n    )\n    print(f\'현재 3사분면 연속 일수: {current_streak}거래일\')\n\n    if current_streak >= min_consecutive_days:\n        print(\'판정: 개인 항복(Capitulation) 후보 발생\')\n        print(\n            \'해석: 지수 하락과 개인 순매도가 \'\n            f\'{current_streak}거래일 연속 동반되었습니다.\'\n        )\n    elif current_streak == 1:\n        print(\'판정: 3사분면 진입, 하루 더 확인 필요\')\n    else:\n        print(\'판정: 개인 항복 신호 없음\')\n\n\nprint_capitulation_status(\n    capitulation_result,\n    min_consecutive_days=CAPITULATION_MIN_CONSECUTIVE_DAYS\n)\n'

def run_korea_fear_greed(excel_bytes):
    """
    사용자 원본 한국 Fear & Greed 코드를 실행하되,
    GitHub에는 화면 재현에 필요한 결과만 남긴다.
    원본 Excel bytes, exec 전체 namespace, 함수/모듈은 저장하지 않는다.
    """
    buf = io.StringIO()
    shown = []
    figs = []
    old_show = plt.show

    def _display(obj):
        try:
            if hasattr(obj, "data") and not isinstance(obj, pd.DataFrame):
                obj = obj.data
        except Exception:
            pass
        shown.append(obj)

    def _show(*args, **kwargs):
        try:
            fig = plt.gcf()
            titles = []
            for _ax in fig.axes:
                try:
                    titles.append(str(_ax.get_title()))
                except Exception:
                    pass

            # KOSPI/KOSDAQ Fear & Greed 통합 차트 2개만 저장한다.
            title_text = " ".join(titles).lower()
            if "fear & greed index + ema20 + oscillator" not in title_text:
                plt.close(fig)
                return

            marker = _figure_png_marker(fig, dpi=105)
            if marker is not None:
                figs.append(marker)
            plt.close(fig)
        except Exception:
            pass

    ns = {
        "__name__": "__main__",
        "pd": pd, "np": np, "plt": plt, "io": io,
        "display": _display, "EXCEL_BYTES": excel_bytes,
    }
    try:
        plt.show = _show
        with contextlib.redirect_stdout(buf):
            exec(KOREA_FG_SRC, ns, ns)

        payload = {
            "compact_kr_fg": True,
            "graphs_only": True,
            "figs": figs,
        }
        return True, payload, None
    except Exception:
        payload = {
            "compact_kr_fg": True,
            "graphs_only": True,
            "figs": figs,
        }
        return False, payload, traceback.format_exc()
    finally:
        plt.show = old_show
        plt.close("all")


def render_korea_fear_greed_result(r):
    """새 경량 저장본 + 과거 저장본(6튜플/5튜플)을 모두 표시."""
    if r is None:
        return

    ok = False
    payload = None
    err = None

    # v11.9+ compact result
    if isinstance(r, tuple) and len(r) >= 2 and isinstance(r[1], dict) and r[1].get("compact_kr_fg"):
        ok = bool(r[0])
        payload = r[1]
        err = r[2] if len(r) >= 3 else None

    # v11.8 이전 result: (ok, ns, figs, shown, stdout, err)
    elif isinstance(r, tuple) and len(r) in (5, 6):
        ok = bool(r[0])
        ns = r[1] if isinstance(r[1], dict) else {}
        figs = r[2] if len(r) > 2 else []
        stdout = r[4] if len(r) > 4 else ""
        err = r[5] if len(r) > 5 else None
        payload = {
            "compact_kr_fg": True,
            "kospi": ns.get("kospi"),
            "kosdaq": ns.get("kosdaq"),
            "figs": figs,
            "stdout": stdout,
        }

    else:
        st.error("저장된 한국 피어앤그리드 결과 형식을 읽을 수 없습니다. 관리자에서 한 번 다시 계산해 주세요.")
        return

    if not ok:
        st.error("한국 피어앤그리드 계산 중 오류가 발생했습니다.")
        if err:
            with st.expander("오류 상세"):
                st.code(str(err))
        return

    c1, c2 = st.columns(2)
    for col, market, price_col, key in [
        (c1, "KOSPI", "코스피", "kospi"),
        (c2, "KOSDAQ", "코스닥", "kosdaq"),
    ]:
        df = payload.get(key)
        with col:
            st.subheader(market)
            if isinstance(df, pd.DataFrame):
                need = ["Fear_Greed_Score", "FG_EMA20_Score", "Oscillator", price_col]
                if all(x in df.columns for x in need):
                    valid = df.dropna(subset=need)
                    if not valid.empty:
                        last = valid.iloc[-1]
                        a, b, c = st.columns(3)
                        a.metric("Fear & Greed", f"{last['Fear_Greed_Score']:.1f}")
                        b.metric("EMA20", f"{last['FG_EMA20_Score']:.1f}")
                        c.metric("Oscillator", f"{last['Oscillator']:.4f}")

    figs = payload.get("figs") or []
    if figs:
        st.divider()
        st.subheader("차트")
        for fig in figs:
            # 과거 저장본에 Elder Impulse / 개인 순매수 Capitulation 산점도가 남아 있어도 화면에서는 제외
            if isinstance(fig, dict) and fig.get("__dashboard_chartdata__"):
                _titles = [
                    str(_ax.get("title", ""))
                    for _ax in fig.get("axes", [])
                    if isinstance(_ax, dict)
                ]
                _titles_l = [t.lower() for t in _titles]
                if any("elder impulse" in _t for _t in _titles_l):
                    continue
                if any(("individual net buying" in _t) or ("capitulation" in _t) for _t in _titles_l):
                    continue
                # v11.14 이전 저장본에 남아 있는 '내용 없는 흰 그래프'도 표시하지 않음
                _axes = fig.get("axes", [])
                _has_drawable = any(
                    bool(_ax.get("lines")) or bool(_ax.get("bars"))
                    for _ax in _axes if isinstance(_ax, dict)
                )
                if not _has_drawable:
                    continue
            _render_saved_fig(fig)

    stdout = payload.get("stdout") or ""
    if stdout.strip():
        with st.expander("계산 결과 상세"):
            st.text(stdout)

# 안전한 세션 상태 초기화: 배포/재시작/기존 브라우저 세션에서도 KeyError 방지
_SAFE_STATE_DEFAULTS = {
    "liq_result": None, "fg_result": None, "canary_result": None, "trend_result": None,
    "rotation_result": None, "ai_result": None, "jp_tw_market_result": None, "us_sector_result": None, "kr_sector_result": None, "kr_flow_result": None, "kr_fg_result": None, "kr_sio_result": None,
    "tw_revenue_result": None, "kr_monthly_result": None, "us_monthly_result": None, "us_inverse_result": None,
    "liq_updated": None, "fg_updated": None, "canary_updated": None, "trend_updated": None,
    "rotation_updated": None, "ai_updated": None, "jp_tw_market_updated": None, "us_sector_updated": None, "kr_sector_updated": None, "kr_flow_updated": None, "kr_fg_updated": None, "kr_sio_updated": None,
    "tw_revenue_updated": None, "kr_monthly_updated": None, "us_monthly_updated": None, "us_inverse_updated": None,
}
for _k, _v in _SAFE_STATE_DEFAULTS.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v

PAGE_STORAGE_KEY = {
    "미국 유동성 체크": "liq",
    "미국 피어앤그리드 오실레이터": "fg",
    "미국 위험신호": "us_inverse",
    "한국 피어앤그리드 오실레이터": "kr_fg",
    "한국 과매도 과매수 점검": "kr_sio",
    "주요일정": "kr_schedule",
    "주요 미국 ETF 시세": "us_etf_charts",
    "AI하드웨어 주가 모멘텀 점검": "ai",
    "일본과 대만 테크 시세 점검": "jp_tw_market",
    "대만 월별 매출": "tw_revenue",
    "주요 수주잔고": "kr_backlog",
    "미국 52주 신고가 전략": "rotation",
    "미국 인버스 혼용 전략": "us_inverse",
    "미국 ETF 소라티노 및 상대강도": "us_sector",
    "한국 ETF 소라티노 및 상대강도": "kr_sector",
    "한국 ETF 좌수증가": "kr_etf_shares",
    "한국 일별 수급 동향 점검": "kr_flow",
    "업종 수급 오실레이터": "kr_sector_osc",
    "한국 월단위 리밸런싱 투자전략": "kr_monthly",
    "미국 월단위 리밸런싱 투자전략": "us_monthly",
}
load_active_result_only(PAGE_STORAGE_KEY.get(ACTIVE_PAGE))

if ACTIVE_PAGE == "미국 유동성 체크":
    st.subheader("미국 유동성 체크")
    updated_caption("liq")
    if st.button("🔄 유동성 최신 데이터 업데이트", key="upd_liq", disabled=not IS_ADMIN):
        with st.spinner("유동성 계산 중..."):
            st.session_state.liq_result=run_liquidity()
            st.session_state.liq_updated=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            persist_current_result("liq")
    r=st.session_state.liq_result
    if r is None:
        st.info("저장된 결과가 없습니다. 위 버튼을 눌러 처음 계산하세요.")
    elif r[0]:
        render_run(r)
    else:
        st.error("유동성 계산 오류"); st.code(r[2][-12000:],language="text")

if ACTIVE_PAGE == "미국 피어앤그리드 오실레이터":
    st.subheader("미국 피어앤그리드 오실레이터")
    st.caption("S&P500 / NASDAQ Fear & Greed 차트만 표시합니다.")
    updated_caption("fg")
    if st.button("🔄 Fear & Greed 최신 데이터 업데이트", key="upd_fg", disabled=not IS_ADMIN):
        with st.spinner("Fear & Greed 계산 및 그래프 생성 중..."):
            st.session_state.fg_result=run_fg()
            st.session_state.fg_updated=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            persist_current_result("fg")
    r=st.session_state.fg_result
    if r is None:
        st.info("저장된 결과가 없습니다. 위 버튼을 눌러 처음 계산하세요.")
    elif r[0]:
        render_us_fear_greed_graphs_only(r)
    else:
        st.error("Fear & Greed 계산 오류"); st.code(r[2][-12000:],language="text")

if ACTIVE_PAGE == "미국 위험신호":
    st.subheader("미국 증시 위험 신호 · QQQ / TIP / HYG·IEI")
    st.caption("미국 인버스 혼용 전략과 동일한 HTS Excel 및 계산 결과를 사용합니다. Yahoo Finance 미사용.")
    _shared_inverse_update("canary")
    summary = _inverse_current_summary(st.session_state.us_inverse_result)
    if summary is None:
        st.info("신용 안전핀 4개월선 버전의 저장 결과가 없습니다. 관리자가 공통 HTS Excel로 계산·저장하면 두 메뉴에 동시에 반영됩니다.")
    else:
        updated_caption("us_inverse")
        if summary.get("latest_is_provisional"):
            _render_credit_risk_signal(summary["preview_signal"], summary.get("next_allocation"), "최신 월중 위험신호 · 다음 달 예비")
        _render_credit_risk_signal(summary["confirmed_signal"], summary.get("current_allocation"), "최근 월말 확정 신호 · 실제 운용 기준")
        st.caption("QQQ·TIP 모두 6개월선 상회 시 상승장. 상승장 내 HYG/IEI 4개월선 이하 또는 기존 변동성 2배 안전핀 발동 시 QQQ 50%·현금 50%. 월중 신호는 예비이며 매매는 월말 확정 기준입니다.")


if ACTIVE_PAGE == "미국 52주 신고가 전략":
    st.subheader("미국 52주 신고가 전략")
    st.caption("HTS Excel 수정종가를 읽어 개선 52W + 성장 ETF 전환 전략을 계산합니다. 이 항목은 Yahoo Finance를 사용하지 않습니다.")
    updated_caption("rotation")
    if IS_ADMIN:
        uploaded = st.file_uploader(
            "📂 미국 ETF 공통 Excel 업로드 · DB 시트 (일자, SPY, QQQ, ETF 수정종가)",
            type=["xlsx", "xls"],
            key="us_etf_shared_rotation_upload",
        )
        excel_bytes, excel_name = _remember_us_etf_excel(uploaded)
        if excel_bytes is not None:
            st.caption(f"공통 입력파일: {excel_name} · 같은 관리자 세션에서 미국 ETF 소라티노/상대강도에도 재사용됩니다.")
            if st.button("▶ 이 Excel로 미국 52주 개선전략 계산 · 저장", key="upd_rotation_excel"):
                with st.spinner("Excel 수정종가로 개선 52W 전략 계산 중..."):
                    st.session_state.rotation_result = run_rotation(excel_bytes)
                    if st.session_state.rotation_result[0]:
                        st.session_state.rotation_updated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        persist_current_result("rotation")
                        st.success("계산 완료. 현재 포지션·다음 주문·성과만 압축 저장했습니다.")
                    else:
                        st.error("미국 52주 개선전략 계산 중 오류가 발생했습니다.")
                        if len(st.session_state.rotation_result) > 2 and st.session_state.rotation_result[2]:
                            with st.expander("오류 상세 보기"):
                                st.code(str(st.session_state.rotation_result[2])[-16000:], language="text")
        else:
            st.info("관리자 전용: 미국 ETF 수정종가 Excel을 선택하세요.")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자 접속으로 Excel을 다시 읽거나 Yahoo 데이터를 받지 않습니다.")

    r = st.session_state.rotation_result
    if r is None:
        st.info("저장된 결과가 없습니다. 관리자가 미국 ETF Excel로 한 번 계산·저장하면 이후 저장 결과를 조회할 수 있습니다.")
    else:
        render_rotation_simple(r)

# ============================================================
# v11.78: 주요 미국 ETF 시세 — Finviz 일봉 이미지 경량 스냅샷
# DB 시트의 헤더 순서를 그대로 사용. 회원 조회 시 외부 요청 없음.
# ============================================================
US_ETF_CHARTS = (
    ('QQQ', '나스닥100'), ('SPY', 'S&P500'),
    ('XLK', '정보기술'), ('XLC', '커뮤니케이션 서비스'),
    ('XLY', '경기소비재'), ('XLP', '필수소비재'), ('XLI', '산업재'),
    ('XLB', '소재'), ('XLE', '에너지'), ('XLF', '금융'),
    ('XLV', '헬스케어'), ('XLU', '유틸리티'), ('XLRE', '부동산'),
    ('SOXX', '반도체'), ('IGV', '소프트웨어'), ('SKYY', '클라우드 컴퓨팅'),
    ('FDN', '인터넷 기업'), ('BUG', '사이버보안'),
    ('XOP', '석유·가스 탐사 및 생산'), ('OIH', '유전 서비스'),
    ('CRAK', '정유'), ('AMLP', '에너지 인프라·MLP'), ('URA', '우라늄·원자력'),
    ('KRE', '미국 지역은행'), ('IAI', '증권사·거래소'), ('KIE', '보험'),
    ('BIZD', '기업개발회사(BDC)·기업대출'), ('IBB', '바이오테크'),
    ('IHI', '의료기기'), ('IHF', '의료 서비스·건강보험'), ('IHE', '미국 제약'),
    ('ARKG', '유전체 혁신'), ('GNOM', '유전체·바이오테크'),
    ('XRT', '소매유통'), ('XHB', '주택건설'), ('PEJ', '레저·엔터테인먼트'),
    ('PBJ', '식음료'), ('ITA', '항공우주·방산'), ('IYT', '운송'),
    ('TOLZ', '글로벌 핵심 인프라'), ('CGW', '글로벌 수자원'),
    ('AIRR', '미국 산업재·산업 리쇼어링'), ('GDX', '금광주'),
    ('SIL', '은광주'), ('SLX', '철강'), ('COPX', '구리 광산'),
    ('REMX', '희토류·전략금속'), ('MOO', '농업 관련 기업'), ('WOOD', '목재·산림'),
    ('ICLN', '글로벌 청정에너지'), ('TAN', '태양광'), ('FAN', '풍력'),
    ('GRID', '스마트그리드·전력망'), ('IYZ', '미국 통신'),
    ('LIT', '리튬·배터리'), ('SEA', '글로벌 해운'),
    ('CARZ', '미래 자동차·모빌리티'), ('UFO', '우주산업'), ('ROBO', '로봇·자동화'),
)
US_ETF_CHART_KEY = 'us_etf_charts'
US_ETF_INTERVAL = 4.0  # 단일 순차 요청, 요청 간 최소 4초
US_ETF_IMAGE_LIMIT = 45 * 1024  # 이미지당 최대 45 KiB
US_ETF_COOLDOWN = 20 * 3600
US_ETF_BLOCK_COOLDOWN = 24 * 3600

@st.cache_resource(show_spinner=False)
def _us_etf_update_lock():
    import threading
    return threading.Lock()


def _us_etf_chart_now():
    from datetime import timezone
    return datetime.now(timezone(timedelta(hours=9))).strftime('%Y-%m-%d %H:%M:%S KST')


def _us_etf_compress_image(raw):
    """축/가격/출처 로고를 자르지 않고 원본 비율 유지. 원본 파일은 보관하지 않음."""
    from PIL import Image
    with Image.open(io.BytesIO(raw)) as source:
        if not (250 <= source.width <= 4000 and 120 <= source.height <= 3000):
            raise ValueError('차트 이미지 크기가 예상 범위를 벗어났습니다.')
        source.load()
        img = source.convert('RGB')
    # 선과 작은 글씨에 유리한 indexed PNG를 우선, 필요 시 JPEG로 경량화.
    resampling = getattr(Image, 'Resampling', Image)
    img.thumbnail((900, 600), resampling.LANCZOS)
    for width in (900, 800, 720, 640):
        candidate = img.copy()
        candidate.thumbnail((width, 600), resampling.LANCZOS)
        png = io.BytesIO()
        candidate.quantize(colors=128).save(png, format='PNG', optimize=True)
        if png.tell() <= US_ETF_IMAGE_LIMIT:
            return png.getvalue()
        for quality in (88, 82, 76):
            jpeg = io.BytesIO()
            candidate.save(jpeg, format='JPEG', quality=quality, optimize=True, subsampling=0)
            if jpeg.tell() <= US_ETF_IMAGE_LIMIT:
                return jpeg.getvalue()
    raise ValueError('가독성 유지를 위한 이미지 용량 제한을 충족하지 못했습니다.')


def _us_etf_chart_cooldown(result, now=None):
    now = time.time() if now is None else now
    return max(0, float((result or {}).get('next_allowed', 0) or 0) - now)


def _us_etf_fetch_charts(previous, progress):
    """관리자 호출 전용. 차단 우회/병렬 요청/자동 재시도 없음."""
    started = time.time()
    old = (previous or {}).get('charts', {})
    charts = {t: old[t] for t, _ in US_ETF_CHARTS if t in old}
    fresh, errors = [], []
    blocked = False
    retry_after = 0
    with requests.Session() as sess:
        # 명시적인 앱 식별. 브라우저 위장, 프록시, 도메인 전환을 하지 않음.
        sess.headers.update({'User-Agent': 'TaerinsDadMarketDashboard/11.78',
                             'Accept': 'image/png,image/jpeg,image/gif,image/webp',
                             'Referer': 'https://finviz.com/'})
        for i, (ticker, _) in enumerate(US_ETF_CHARTS):
            if i:
                time.sleep(US_ETF_INTERVAL)
            progress.progress(i / len(US_ETF_CHARTS), text=f'{i+1}/{len(US_ETF_CHARTS)} · {ticker} 차트 확인 중')
            try:
                # Colab의 일봉 캔들/기술적 분석/large 차트 파라미터 사용.
                with sess.get('https://charts2.finviz.com/chart.ashx',
                              params={'t': ticker, 'ty': 'c', 'ta': '1', 'p': 'd', 's': 'l'},
                              timeout=(8, 15), stream=True, allow_redirects=False) as response:
                    status = response.status_code
                    if status != 200:
                        blocked = status in (401, 403, 429, 503) or 300 <= status < 400
                        if response.headers.get('Retry-After'):
                            blocked = True
                            from email.utils import parsedate_to_datetime
                            try:
                                retry_after = max(0, int(response.headers['Retry-After']))
                            except (ValueError, TypeError):
                                try: retry_after = max(0, parsedate_to_datetime(response.headers['Retry-After']).timestamp() - time.time())
                                except Exception: pass
                        errors.append(f'{ticker}: HTTP {status} — 추가 요청 중단')
                        break
                    if not response.headers.get('Content-Type', '').lower().startswith('image/'):
                        blocked = True
                        errors.append(f'{ticker}: 이미지가 아닌 응답 — 추가 요청 중단')
                        break
                    raw = bytearray()
                    for chunk in response.iter_content(chunk_size=16384):
                        raw.extend(chunk)
                        if len(raw) > 2 * 1024 * 1024:
                            raise ValueError('원본 이미지 크기 제한 초과')
                packed = _us_etf_compress_image(bytes(raw))
                charts[ticker] = {'image': packed, 'captured': _us_etf_chart_now()}
                fresh.append(ticker)
            except Exception as exc:
                errors.append(f'{ticker}: {type(exc).__name__} — {str(exc)[:180]} · 추가 요청 중단')
                break
    progress.empty()
    return {'charts': charts, 'fresh': fresh, 'errors': errors,
            'attempted': _us_etf_chart_now(), 'attempt_epoch': started,
            'next_allowed': time.time() + max(US_ETF_BLOCK_COOLDOWN if blocked else US_ETF_COOLDOWN, retry_after),
            'blocked': blocked}


def render_us_etf_charts():
    st.subheader('주요 미국 ETF 시세')
    st.caption('Finviz 일봉 캔들 차트 · ETF 59개 · 엑셀 DB 순서 · 실시간 스트리밍이 아닌 마지막 저장 이미지')
    key = US_ETF_CHART_KEY
    result = st.session_state.get(key + '_result')
    if IS_ADMIN:
        st.caption('관리자 전용: 단일 순차 요청(4초 간격), 기본 20시간 재호출 제한, 차단 신호 시 최소 24시간 중단. 회원은 저장 이미지만 조회합니다.')
        st.caption('Finviz 자동 수집 및 회원 대상 이미지 제공에 필요한 이용 허락을 확인한 뒤 업데이트하세요.')
        if _us_etf_chart_cooldown(result) > 0:
            st.info(f'다음 수집 가능까지 약 {_us_etf_chart_cooldown(result)/3600:.1f}시간 남았습니다.')
        if st.button('🔄 주요 미국 ETF 차트 업데이트', key='upd_us_etf_charts',
                     disabled=not GH_TOKEN or _us_etf_chart_cooldown(result) > 0):
            lock = _us_etf_update_lock()
            if not lock.acquire(blocking=False):
                st.warning('다른 관리자 세션에서 이미 수집 중입니다.')
            else:
                try:
                    # 기존 세션 캐시가 오래되어도 최신 GitHub 결과의 제한을 우선 확인.
                    _github_fetch_raw_cached.clear()
                    latest, latest_updated = github_load_result(key)
                    if latest is None:
                        # 로드 실패와 실제 최초 실행(404)을 구별해 기존 이미지 덮어쓰기 방지.
                        check = requests.get(
                            f"https://api.github.com/repos/{GH_OWNER}/{GH_DATA_REPO}/contents/dashboard_data/{key}.pkl",
                            headers=_gh_headers(), params={"ref": GH_BRANCH}, timeout=20)
                        if check.status_code != 404:
                            raise RuntimeError(f"최신 저장본 확인 실패(HTTP {check.status_code}) — 안전을 위해 수집하지 않습니다.")
                    previous = latest if latest is not None else result
                    if _us_etf_chart_cooldown(previous) > 0:
                        st.warning('최근 수집 기록이 있어 중복 요청을 하지 않았습니다.')
                        if latest is not None:
                            st.session_state[key + '_result'] = latest
                            st.session_state[key + '_updated'] = latest_updated
                    else:
                        # 먼저 실행 기록을 저장해 앱 재시작/중복 클릭 시 재요청을 제한.
                        reservation = dict(previous or {})
                        reservation.update({'next_allowed': time.time() + US_ETF_BLOCK_COOLDOWN,
                                            'attempted': _us_etf_chart_now()})
                        stamp = latest_updated or st.session_state.get(key + '_updated') or _us_etf_chart_now()
                        ok, msg = github_save_result(key, reservation, stamp)
                        if not ok:
                            st.error('수집 제한 기록 저장 실패 — 외부 요청을 시작하지 않았습니다. ' + msg)
                        else:
                            st.session_state[key + '_result'] = reservation
                            st.session_state[key + '_updated'] = stamp
                            progress = st.progress(0, text='Finviz 차트 순차 수집 준비')
                            new = _us_etf_fetch_charts(previous, progress)
                            stamp = new['attempted'] if new['fresh'] else stamp
                            ok, msg = github_save_result(key, new, stamp)
                            if ok:
                                st.session_state[key + '_result'] = new
                                st.session_state[key + '_updated'] = stamp
                                st.success(f"신규 차트 {len(new['fresh'])}/{len(US_ETF_CHARTS)}개 · {msg}")
                            else:
                                st.error('새 차트 저장 실패 — 기존 저장본을 유지합니다. ' + msg)
                except Exception as exc:
                    st.error(f'ETF 차트 업데이트 중단: {exc}')
                finally:
                    lock.release()
        if not GH_TOKEN:
            st.warning('GitHub 저장 토큰이 설정되지 않아 외부 요청을 시작하지 않습니다.')
    result = st.session_state.get(key + '_result') or {}
    charts = result.get('charts', {})
    if result.get('attempted'):
        st.caption('최근 수집 시도: ' + result['attempted'])
    if result.get('errors'):
        st.warning('최근 수집이 중단되었습니다. 이전에 저장한 차트는 유지되며, 각 차트의 수집 시각을 확인하세요.')
        if IS_ADMIN:
            st.caption(' / '.join(result['errors']))
    if not charts:
        st.info('저장된 차트가 없습니다. 관리자가 최초 업데이트를 완료하면 표시됩니다.')
        return
    total = sum(len(v['image']) for v in charts.values())
    st.caption(f'저장 차트 {len(charts)}/{len(US_ETF_CHARTS)}개 · 이미지 합계 {total/1024/1024:.2f} MB · 출처: Finviz')
    layout = st.radio('차트 배치', ['3열', '2열'], horizontal=True, key='us_etf_chart_layout')
    ncols = 3 if layout == '3열' else 2
    fresh = set(result.get('fresh', []))
    for offset in range(0, len(US_ETF_CHARTS), ncols):
        for col, (ticker, desc) in zip(st.columns(ncols), US_ETF_CHARTS[offset:offset+ncols]):
            with col:
                st.markdown(f'**{ticker} · {desc}**')
                item = charts.get(ticker)
                if item:
                    st.image(item['image'], use_container_width=True)
                    st.caption('수집: ' + item['captured'] + (' · 이전 저장본' if ticker not in fresh else ''))
                else:
                    st.caption('아직 저장된 차트 없음')
    st.caption('출처: Finviz (finviz.com) · 수집 시각은 거래일/정규장 종가 확정 시각과 다를 수 있습니다.')


if ACTIVE_PAGE == '주요 미국 ETF 시세':
    render_us_etf_charts()


if ACTIVE_PAGE == "AI하드웨어 주가 모멘텀 점검":
    st.subheader("AI하드웨어 주가 모멘텀 점검")
    st.caption("표/텍스트는 숨기고 그래프만 표시합니다.")
    updated_caption("ai")
    if st.button("🔄 AI하드웨어 주가 모멘텀 최신 데이터 업데이트", key="upd_ai", disabled=not IS_ADMIN):
        with st.spinner("AI하드웨어 주가 모멘텀 계산 중..."):
            time.sleep(2)
            st.session_state.ai_result=run_ai()
            if st.session_state.ai_result[0]:
                st.session_state.ai_updated=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                persist_current_result("ai")
                st.success("업데이트 완료. 그래프만 저장/표시합니다.")
    r=st.session_state.ai_result
    if r is None:
        st.info("저장된 결과가 없습니다. 관리자가 위 버튼을 눌러 처음 계산하면 이후 저장 결과를 그대로 표시합니다.")
    elif r[0]:
        render_ai_graphs_only(r)
    else:
        st.error("AI하드웨어 주가 모멘텀 계산 오류")
        render_ai_graphs_only(r)


# ============================================================
# 일본 + 대만 시세점검
# ============================================================
if ACTIVE_PAGE == "일본과 대만 테크 시세 점검":
    st.subheader("일본과 대만 테크 시세 점검")
    st.caption("일본·대만 핵심 반도체/AI 공급망 종목 · 일간/5일/20일 수익률 · Breadth · 글로벌 테마 Strength Score")
    st.caption("원본 Google Colab의 print → 표 → 그래프 출력 순서를 그대로 표시합니다. 방문자는 저장된 마지막 결과만 조회합니다.")
    updated_caption("jp_tw_market")
    if IS_ADMIN:
        st.warning("관리자 전용 업데이트입니다. Yahoo Finance에서 일본·대만 시세를 받아 계산합니다.")
        if st.button("🔄 일본·대만 시세 최신 데이터 업데이트", key="upd_jp_tw_market"):
            with st.spinner("일본·대만 핵심 종목 시세와 테마 강도를 계산 중입니다..."):
                time.sleep(2)
                st.session_state.jp_tw_market_result = run_jp_tw_market()
                if st.session_state.jp_tw_market_result[0]:
                    st.session_state.jp_tw_market_updated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    persist_current_result("jp_tw_market")
                    st.success("업데이트 완료. Colab 출력 순서와 그래프 좌표를 압축 저장했습니다.")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자 접속으로 Yahoo 데이터를 다시 받지 않습니다.")

    r = st.session_state.jp_tw_market_result
    if r is None:
        st.info("저장된 결과가 없습니다. 관리자가 한 번 업데이트하면 이후 저장 결과를 표시합니다.")
    elif r[0]:
        render_colab_result(r)
    else:
        st.error("일본·대만 시세점검 계산 오류")
        render_colab_result(r)


# ============================================================
# 대만 기업 월별 매출 · 공식 MOPS
# ============================================================
if ACTIVE_PAGE == "대만 월별 매출":
    st.subheader("대만 기업 월별 매출")
    st.caption("AI·반도체 공급망 관심종목 · MOPS/TWSE/TPEX 공식 월매출 · 현재 연도 포함 최근 4개 연도 자동 유지")
    st.caption("분류는 제공해주신 레퍼런스 화면의 26개 밸류체인 구성을 참고했고, 실제 매출 숫자는 대만 공식 공시에서 직접 가져옵니다.")
    updated_caption("tw_revenue")
    if IS_ADMIN:
        st.info("현재 연도 포함 최근 4개 연도를 유지합니다. 새 종목이 추가되면 4개 연도를 자동 백필하고, 평소 업데이트는 최근 3개월만 다시 확인합니다.")
        if st.button("🔄 대만 월매출 최신 데이터 업데이트", key="upd_tw_revenue"):
            with st.spinner("공식 MOPS 월매출을 확인하고 있습니다. 새 종목/새 정책 첫 실행은 최근 4개 연도 백필 때문에 시간이 조금 걸릴 수 있습니다..."):
                try:
                    st.session_state.tw_revenue_result = update_taiwan_revenue(st.session_state.get("tw_revenue_result"))
                    st.session_state.tw_revenue_updated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    persist_current_result("tw_revenue")
                    st.success("대만 월매출을 저장했습니다. 이후 방문자는 저장된 숫자로만 그래프를 봅니다.")
                except Exception as e:
                    st.error(f"대만 월매출 업데이트 오류: {e}")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자 접속으로 MOPS가 호출되지 않습니다.")
    render_taiwan_revenue(st.session_state.get("tw_revenue_result"))



# ============================================================
# v11.35 월단위 전략 핵심 요약 · Colab식 줄바꿈 출력 수정
# ============================================================
def _month_label(period):
    try:
        p = pd.Period(period, freq="M")
        return f"{p.year}년 {p.month}월"
    except Exception:
        return str(period)


def _mode_korean(mode, market):
    mode = str(mode or "")
    if market == "KR":
        mapping = {
            "TREND": "추세",
            "RECOVERY_LEADER_PULLBACK": "회복 · 과거 리더 눌림",
            "RECOVERY_CASH": "회복 · 현금",
            "CONTRARIAN_KOSPI": "역추세 · KOSPI",
            "CONTRARIAN_KOSPI_FG_BOOST": "역추세 · KOSPI + F&G 확대",
            "CASH": "현금",
        }
        if mode.startswith("NON_TREND_V22_WEAK"):
            return "비추세 · 약세 보정"
        if mode.startswith("NON_TREND"):
            return "비추세"
        return mapping.get(mode, mode)
    mapping = {
        "NASDAQ_INTERNAL_TOP1": "NASDAQ 독주 · 내부 Top1",
        "NASDAQ_INTERNAL_TOP1_CAP50": "NASDAQ 독주 · 내부 Top1 50% 제한",
        "NASDAQ100_FALLBACK_CAP50": "NASDAQ 독주 · NASDAQ100 50% 제한",
        "NASDAQ100_FALLBACK": "NASDAQ 독주 · NASDAQ100",
        "SUPER_BULL_NASDAQ100": "초광범위 강세 · NASDAQ100",
        "SUPER_BULL_SP500": "초광범위 강세 · S&P500",
        "RS3M_TOP2": "선택적 업종 강세 · 3M RS Top2",
        "NON_TREND_RANK6M_SKIP1M": "비추세 · Rank Momentum",
        "NON_TREND_RANK6M_SKIP1M_METAL": "비추세 · Rank Momentum + 금속",
        "RECOVERY": "회복 · 과거 리더",
        "RECOVERY_METAL": "회복 · 금속",
        "RECOVERY_CASH": "회복 · 현금",
        "DEEP_WEAKNESS_SP500": "깊은 약세 · S&P500 역추세",
        "DEEP_METAL": "깊은 약세 · 금속",
        "DEEP_CASH": "깊은 약세 · 현금",
        "CASH": "현금",
    }
    return mapping.get(mode, mode)


def _fmt_pct(v, digits=0, signed=False):
    try:
        if pd.isna(v): return "-"
        return f"{float(v):+.{digits}%}" if signed else f"{float(v):.{digits}%}"
    except Exception:
        return "-"


def _fmt_num(v, digits=2):
    try:
        if pd.isna(v): return "-"
        return f"{float(v):.{digits}f}"
    except Exception:
        return "-"


def _clean_asset_text(v):
    txt = "" if v is None else str(v).strip()
    return "현금" if (not txt or txt.lower() in ("nan", "none")) else txt


def _monthly_signal_pair(result):
    """
    월단위 전략의 두 신호를 '행 번호'가 아니라 신호의 의미로 구분합니다.

    - current: Effective_Date가 실제 날짜로 존재하고, 최신 데이터일까지 이미 적용된
      가장 최근 확정 신호 -> 이번달 실제 운용 포지션
    - preview: 최신 Signal_Date이면서 Effective_Date가 NaT인 신호
      -> 최신 데이터를 월말로 가정한 다음달 임시 체크 신호

    따라서 국내 104/105, 미국 116/117처럼 DataFrame 행 번호가 계속 바뀌어도
    자동으로 확정/임시 신호를 판별합니다.
    """
    try:
        ok, payload, *_ = result
    except Exception:
        return None
    if not ok or not isinstance(payload, dict):
        return None

    summary = payload.get("dashboard_monthly_summary")
    if not isinstance(summary, dict):
        return None

    signals = summary.get("signals")
    latest_data_date = summary.get("latest_data_date")
    if not isinstance(signals, pd.DataFrame) or signals.empty or latest_data_date is None:
        return None

    sig = signals.copy()
    sig["Signal_Date"] = pd.to_datetime(sig["Signal_Date"], errors="coerce")
    if "Effective_Date" not in sig.columns:
        sig["Effective_Date"] = pd.NaT
    sig["Effective_Date"] = pd.to_datetime(sig["Effective_Date"], errors="coerce")
    sig = sig.dropna(subset=["Signal_Date"]).sort_values(["Signal_Date", "Effective_Date"], na_position="last")
    if sig.empty:
        return None

    latest_data_date = pd.Timestamp(latest_data_date)
    latest_period = latest_data_date.to_period("M")

    # 1) 다음달 미리 체크: 최신 행 중 아직 실제 체결일이 없는 신호를 우선
    preview_candidates = sig[
        sig["Effective_Date"].isna()
        & (sig["Signal_Date"] <= latest_data_date)
    ]
    preview = preview_candidates.iloc[-1] if not preview_candidates.empty else sig.iloc[-1]

    # 2) 이번달 실제 운용: 실제 적용일이 있고 최신 데이터일까지 이미 적용된 가장 최근 신호
    current_candidates = sig[
        sig["Effective_Date"].notna()
        & (sig["Effective_Date"] <= latest_data_date)
    ]
    if not current_candidates.empty:
        current = current_candidates.sort_values(["Effective_Date", "Signal_Date"]).iloc[-1]
    else:
        # 예외적으로 Effective_Date가 모두 없다면 preview 직전 신호를 사용
        before_preview = sig[sig["Signal_Date"] < pd.Timestamp(preview["Signal_Date"])]
        current = before_preview.iloc[-1] if not before_preview.empty else preview

    return {
        "latest_data_date": latest_data_date,
        "current_period": latest_period,
        "next_period": latest_period + 1,
        "current": current,
        "preview": preview,
    }




def _fmt_raw_text(v, empty=""):
    try:
        if pd.isna(v):
            return empty
    except Exception:
        pass
    txt = "" if v is None else str(v).strip()
    return txt if txt and txt.lower() not in ("nan", "none") else empty


def _us_selected_label(row):
    """선택된 ETF가 없으면 빈 문자열 대신 현금 포지션을 표시한다."""
    selected = _fmt_raw_text(row.get("Selected"))
    try:
        exp = float(row.get("Final_Exposure", 0) or 0)
        cash = float(row.get("Cash_Exposure", max(0.0, 1.0-exp)) or 0)
    except (TypeError, ValueError):
        exp, cash = 0.0, 1.0
    if exp < 1e-9:
        return f"현금 {_fmt_pct(cash)}"
    return selected or "투자 대상 미선정"


def _us_position_summary(row):
    """대시보드 월별 포지션은 주식/현금 비중을 동시에 표시한다."""
    exp = float(row.get("Final_Exposure", 0) or 0)
    cash = float(row.get("Cash_Exposure", max(0.0, 1.0-exp)) or 0)
    if exp < 1e-9:
        return f"주식 0% · 현금 {_fmt_pct(cash)}"
    return f"{_us_selected_label(row)} / 주식 {_fmt_pct(exp)} · 현금 {_fmt_pct(cash)}"


def _monthly_console_text(row, market, title):
    """원본 Google Colab의 '현재 최종 신호' 출력 형식을 그대로 재현."""
    line = "=" * (100 if market == "US" else 80)
    out = [line, title, line]

    if market == "KR":
        nt_base = row.get("NonTrend_Base_Exposure", np.nan)
        out += [
            f"신호일            : {_fmt_signal_date(row.get('Signal_Date'))}",
            f"다음 적용일       : {_fmt_signal_date(row.get('Effective_Date'))}",
            f"현재 상태         : {_fmt_raw_text(row.get('Mode'))}",
            f"Breadth           : {_fmt_pct(row.get('Breadth'), 2)}",
            f"KOSPI 252일 DD    : {_fmt_pct(row.get('KOSPI_DD_252'), 2)}",
            f"기본 KOSPI 비중   : {_fmt_pct(row.get('Base_KOSPI_Exposure'), 0)}",
            f"최종 투자비중     : {_fmt_pct(row.get('Final_Exposure'), 0)}",
            f"현금비중          : {_fmt_pct(row.get('Cash_Exposure'), 0)}",
            f"F&G Index         : {_fmt_num(row.get('FG_Index'), 2)}",
            f"F&G Oscillator    : {_fmt_num(row.get('FG_Oscillator'), 4)}",
            f"F&G Signal        : {_fmt_num(row.get('FG_Signal'), 4)}",
            f"F&G Histogram     : {_fmt_num(row.get('FG_Histogram'), 4)}",
            f"과매도 확대 신호  : {bool(row.get('FG_Oversold_Rebound', False))}",
            f"KOSPI MA200       : {_fmt_num(row.get('KOSPI_MA200'), 2)}",
            f"KOSPI 6M 모멘텀   : {_fmt_pct(row.get('KOSPI_AbsMomentum_6M'), 2)}",
            f"비추세 기본비중   : {_fmt_pct(nt_base, 0) if pd.notna(nt_base) else '-'}",
            f"비추세 상태       : {_fmt_raw_text(row.get('NonTrend_Regime'))}",
            f"투자 대상         : {_fmt_raw_text(row.get('Current_Holdings'))}",
            f"회복 후보         : {_fmt_raw_text(row.get('Recovery_Candidates'))}",
            f"Top3              : {_fmt_raw_text(row.get('Top3'))}",
            f"Top5              : {_fmt_raw_text(row.get('Top5'))}",
        ]
    else:
        out += [
            f"신호일: {_fmt_signal_date(row.get('Signal_Date'))}",
            f"다음 거래일 종가 체결일: {_fmt_signal_date(row.get('Effective_Date'))}",
            f"모드: {_fmt_raw_text(row.get('Mode'))}",
            f"Breadth: {_fmt_pct(row.get('Breadth'), 2)}",
            f"NASDAQ/S&P RS 6M: {_fmt_pct(row.get('NASDAQ_SP500_RS6M'), 2, True)}",
            f"NASDAQ 강세: {bool(row.get('NASDAQ_Strong', False))}",
            f"최종 투자비중: {_fmt_pct(row.get('Final_Exposure'), 0)}",
            f"현금비중: {_fmt_pct(row.get('Cash_Exposure'), 0)}",
            f"선택: {_us_selected_label(row)}",
            f"3M RS Top2: {_fmt_raw_text(row.get('RS3M_Top2'))}",
            f"6M RS Top3: {_fmt_raw_text(row.get('RS6M_Top3'))}",
            f"비추세 Rank Momentum Top3: {_fmt_raw_text(row.get('NonTrend_Rank6M_Skip1M_Top3'))}",
        ]
    return "\n".join(out)



def _monthly_signal_rows(row, market):
    """확정/임시 신호를 화면에서 한 줄씩 또렷하게 보여줄 행 목록."""
    if market == "KR":
        nt_base = row.get("NonTrend_Base_Exposure", np.nan)
        return [
            ("신호일", _fmt_signal_date(row.get("Signal_Date"))),
            ("다음 적용일", _fmt_signal_date(row.get("Effective_Date"))),
            ("현재 상태", _fmt_raw_text(row.get("Mode"))),
            ("Breadth", _fmt_pct(row.get("Breadth"), 2)),
            ("KOSPI 252일 DD", _fmt_pct(row.get("KOSPI_DD_252"), 2)),
            ("기본 KOSPI 비중", _fmt_pct(row.get("Base_KOSPI_Exposure"), 0)),
            ("최종 투자비중", _fmt_pct(row.get("Final_Exposure"), 0)),
            ("현금비중", _fmt_pct(row.get("Cash_Exposure"), 0)),
            ("F&G Index", _fmt_num(row.get("FG_Index"), 2)),
            ("F&G Oscillator", _fmt_num(row.get("FG_Oscillator"), 4)),
            ("F&G Signal", _fmt_num(row.get("FG_Signal"), 4)),
            ("F&G Histogram", _fmt_num(row.get("FG_Histogram"), 4)),
            ("과매도 확대 신호", str(bool(row.get("FG_Oversold_Rebound", False)))),
            ("KOSPI MA200", _fmt_num(row.get("KOSPI_MA200"), 2)),
            ("KOSPI 6M 모멘텀", _fmt_pct(row.get("KOSPI_AbsMomentum_6M"), 2)),
            ("비추세 기본비중", _fmt_pct(nt_base, 0) if pd.notna(nt_base) else "-"),
            ("비추세 상태", _fmt_raw_text(row.get("NonTrend_Regime")) or "-"),
            ("투자 대상", _fmt_raw_text(row.get("Current_Holdings")) or "-"),
            ("회복 후보", _fmt_raw_text(row.get("Recovery_Candidates")) or "-"),
            ("Top3", _fmt_raw_text(row.get("Top3")) or "-"),
            ("Top5", _fmt_raw_text(row.get("Top5")) or "-"),
        ]
    return [
        ("신호일", _fmt_signal_date(row.get("Signal_Date"))),
        ("다음 거래일 종가 체결일", _fmt_signal_date(row.get("Effective_Date"))),
        ("모드", _fmt_raw_text(row.get("Mode"))),
        ("Breadth", _fmt_pct(row.get("Breadth"), 2)),
        ("NASDAQ/S&P RS 6M", _fmt_pct(row.get("NASDAQ_SP500_RS6M"), 2, True)),
        ("NASDAQ 강세", str(bool(row.get("NASDAQ_Strong", False)))),
        ("최종 투자비중", _fmt_pct(row.get("Final_Exposure"), 0)),
        ("현금비중", _fmt_pct(row.get("Cash_Exposure"), 0)),
        ("선택", _us_selected_label(row)),
        ("3M RS Top2", _fmt_raw_text(row.get("RS3M_Top2")) or "-"),
        ("6M RS Top3", _fmt_raw_text(row.get("RS6M_Top3")) or "-"),
        ("비추세 Rank Momentum Top3", _fmt_raw_text(row.get("NonTrend_Rank6M_Skip1M_Top3")) or "-"),
    ]


def _render_monthly_signal_panel(row, market, title, subtitle, status="confirmed"):
    """st.code 대신 각 항목을 별도 줄로 렌더링해 모바일/PC 모두 줄바꿈을 보장."""
    import html as _html
    rows = _monthly_signal_rows(row, market)
    status_text = "이번달 실제 운용 · 확정" if status == "confirmed" else "다음달 예상 · 임시"
    status_class = "confirmed" if status == "confirmed" else "preview"

    row_html = "".join(
        f'<div class="td-monthly-row">'
        f'<div class="td-monthly-label">{_html.escape(str(k))}</div>'
        f'<div class="td-monthly-value">{_html.escape(str(v))}</div>'
        f'</div>'
        for k, v in rows
    )

    st.markdown(
        f"""
        <div class="td-monthly-panel {status_class}">
          <div class="td-monthly-head">
            <div>
              <div class="td-monthly-badge">{_html.escape(status_text)}</div>
              <div class="td-monthly-title">{_html.escape(title)}</div>
              <div class="td-monthly-sub">{_html.escape(subtitle)}</div>
            </div>
          </div>
          <div class="td-monthly-grid">{row_html}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_monthly_colab_result(result, market):
    """
    기존 표·그래프는 그대로 보여주되, 원본 Colab의 '현재 최종 신호' 텍스트는 숨긴다.
    최종 신호는 위의 '이번달 확정 / 다음달 임시' 2개 패널에서 이미 각각 표시한다.
    """
    if result is None:
        return
    try:
        ok, payload, txt, shown, figs = result
    except Exception:
        st.error("저장 결과 형식을 읽을 수 없습니다.")
        return

    if not isinstance(payload, dict) or payload.get("colab_events") is None:
        # 이전 저장형식 fallback
        render_colab_result(result)
        return

    events = payload.get("colab_events") or []
    import html as _html

    st.markdown("""
    <style>
    .colab-output{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;white-space:pre-wrap;line-height:1.48;
      background:transparent;border:0;padding:2px 0 8px 0;margin:0;color:inherit;font-size:.92rem}
    .colab-table-wrap{overflow-x:auto;margin:4px 0 18px 0}
    table.colab-static-table{border-collapse:collapse;font-size:.88rem;white-space:nowrap;background:transparent}
    table.colab-static-table th,table.colab-static-table td{border:1px solid rgba(128,128,128,.28);padding:5px 8px;text-align:right}
    table.colab-static-table th{font-weight:700;background:rgba(128,128,128,.08)}
    </style>
    """, unsafe_allow_html=True)

    for ev in events:
        typ = ev.get("type") if isinstance(ev, dict) else None
        if typ == "text":
            t = ev.get("text", "")
            if not t.strip():
                continue
            # 국내/미국 원본의 '최신 한 건만' 출력하는 최종신호 블록은 중복/혼동되므로 숨김
            if market == "KR" and "현재 최종 V2.3 신호" in t:
                continue
            if market == "US" and "현재 최종 신호" in t:
                continue
            if market == "US":
                _omit_us_old = (
                    "[SPY 변동성 비중 제한]", "SPY 최근 60일 변동성:",
                    "과거 3년 변동성 중앙값:", "현재/중앙값 배율:",
                    "SPY 변동성 비중 제한:",
                )
                t = "\n".join(line for line in t.splitlines()
                              if not any(marker in line for marker in _omit_us_old))
                if not t.strip():
                    continue
            st.markdown(f'<pre class="colab-output">{_html.escape(t)}</pre>', unsafe_allow_html=True)
        elif typ == "table":
            _render_static_df(ev.get("data"))
        elif typ == "html":
            h = ev.get("html", "")
            if h:
                st.markdown(f'<div class="colab-table-wrap">{h}</div>', unsafe_allow_html=True)
        elif typ == "figure":
            _render_saved_fig(ev.get("figure"))


def render_monthly_strategy_highlights(result, market):
    pair = _monthly_signal_pair(result)
    if pair is None:
        st.info("이번달/다음달 신호 데이터가 저장되지 않은 이전 결과입니다. 관리자에서 최신 Excel로 한 번 다시 계산·저장해주세요.")
        return

    cur, pre = pair["current"], pair["preview"]
    latest = pair["latest_data_date"]
    current_period, next_period = pair["current_period"], pair["next_period"]

    # 1) 이번달 실제 운용 확정 신호
    st.markdown(f"### ✅ {_month_label(current_period)} 실제 운용 포지션 · 확정")
    st.caption(
        f"직전 월말에 확정되어 이번 달 한 달 동안 실제 운용 기준으로 보는 신호입니다. "
        f"신호일 {_fmt_signal_date(cur.get('Signal_Date'))} → "
        f"적용일 {_fmt_signal_date(cur.get('Effective_Date'))}"
    )
    current_text = _monthly_console_text(
        cur,
        market,
        f"{_month_label(current_period)} 실제 운용 포지션 · 확정",
    )
    # raw HTML <pre>는 Streamlit Markdown 처리 과정에서 줄바꿈이 합쳐질 수 있어
    # st.code를 사용해 Google Colab처럼 개행을 확실히 보존한다.
    st.code(current_text, language="text")

    # 2) 다음달 예상 임시 신호
    st.markdown(f"### 🟡 {_month_label(next_period)} 예상 포지션 · 임시 체크")
    st.caption(
        f"{latest.strftime('%Y-%m-%d')} 현재까지의 데이터를 월말로 가정해 미리 계산한 신호입니다. "
        "아직 Effective_Date가 NaT이므로 실제 매매 신호가 아니며 월말 전까지 바뀔 수 있습니다."
    )
    preview_text = _monthly_console_text(
        pre,
        market,
        f"{_month_label(next_period)} 예상 포지션 · 임시 체크",
    )
    st.code(preview_text, language="text")

    if market == "KR":
        cur_asset = _clean_asset_text(cur.get("Current_Holdings"))
        pre_asset = _clean_asset_text(pre.get("Current_Holdings"))
    else:
        cur_asset = _us_selected_label(cur)
        pre_asset = _us_selected_label(pre)

    cur_exp = float(cur.get("Final_Exposure", 0) or 0)
    pre_exp = float(pre.get("Final_Exposure", 0) or 0)
    same = (
        cur_asset == pre_asset
        and str(cur.get("Mode")) == str(pre.get("Mode"))
        and abs(pre_exp - cur_exp) < 1e-9
    )

    st.markdown("### 🧭 현재 포지션 → 다음달 예상 포지션 해석")
    if market == "US":
        cur_summary = _us_position_summary(cur)
        pre_summary = _us_position_summary(pre)
        head = (
            f"현재 데이터 기준 다음달에도 **{pre_summary}** 유지 예상"
            if same
            else f"이번달 **{cur_summary}** → 다음달 미리 체크 **{pre_summary}**"
        )
    else:
        head = (
            f"현재 데이터 기준으로는 다음달에도 **{pre_asset} {_fmt_pct(pre_exp)}** 유지 예상"
            if same
            else f"이번달 **{cur_asset} {_fmt_pct(cur_exp)}** → 다음달 미리 체크 **{pre_asset} {_fmt_pct(pre_exp)}**"
        )
    lines = [head]

    if market == "KR":
        cb, pb = cur.get("Breadth", np.nan), pre.get("Breadth", np.nan)
        cdd, pdd = cur.get("KOSPI_DD_252", np.nan), pre.get("KOSPI_DD_252", np.nan)
        cfg, pfg = cur.get("FG_Index", np.nan), pre.get("FG_Index", np.nan)
        lines.append(
            f"Breadth **{_fmt_pct(cb,1)} → {_fmt_pct(pb,1)}**, "
            f"KOSPI 252일 DD **{_fmt_pct(cdd,1)} → {_fmt_pct(pdd,1)}**, "
            f"F&G **{_fmt_num(cfg,1)} → {_fmt_num(pfg,1)}**"
        )
        pmode = str(pre.get("Mode", ""))
        if pmode.startswith("CONTRARIAN_KOSPI"):
            base = pre.get("Base_KOSPI_Exposure", np.nan)
            boost = bool(pre.get("FG_Oversold_Rebound", False))
            lines.append(
                f"Breadth 30% 미만 **역추세 구간**. KOSPI 낙폭 단계의 기본비중은 **{_fmt_pct(base)}**, "
                f"F&G 과매도 확대 신호는 **{'ON' if boost else 'OFF'}**"
            )
        elif pmode == "TREND":
            if bool(pre.get("V26_3M_RS_Rerank", False)):
                lines.append("Breadth 60~75% **추세 구간**: 종가>120일선·6M RS>0인 업종 중 **3개월 RS Top3** 선택 (기존 Top5 완충 유지)")
            else:
                lines.append("Breadth 60% 이상 **추세 구간**으로 기존 6개월 RS + 주간 가점 상위 업종 중심 100% 운용")
        elif pmode.startswith("NON_TREND"):
            lines.append("Breadth 40~60% **비추세 구간**으로 Top3 상대모멘텀 강도에 따라 투자비중 조절")
        elif pmode.startswith("RECOVERY"):
            lines.append("Breadth 30~40% **회복 구간**으로 과거 리더의 눌림 후보 여부를 추적")
    else:
        cb, pb = cur.get("Breadth", np.nan), pre.get("Breadth", np.nan)
        crs, prs = cur.get("NASDAQ_SP500_RS6M", np.nan), pre.get("NASDAQ_SP500_RS6M", np.nan)
        lines.append(
            f"Breadth **{_fmt_pct(cb,1)} → {_fmt_pct(pb,1)}**, "
            f"NASDAQ/S&P 6M RS **{_fmt_pct(crs,1,True)} → {_fmt_pct(prs,1,True)}**"
        )
        pmode = str(pre.get("Mode", ""))
        if pmode.startswith("NASDAQ_INTERNAL_TOP1") or pmode.startswith("NASDAQ100_FALLBACK"):
            cap = "Breadth 30% 미만이라 50% 제한" if pd.notna(pb) and float(pb) < 0.30 else "Breadth 30% 이상이라 100% 운용 가능"
            lines.append(
                f"NASDAQ 독주 조건은 **{'유지' if bool(pre.get('NASDAQ_Strong', False)) else '해제'}**. 현재 규칙상 {cap}"
            )
        elif pmode.startswith("SUPER_BULL"):
            lines.append("Breadth 70% 이상 **초광범위 강세(SUPER70)**로 S&P500과 NASDAQ100의 1M·3M·6M 평균 모멘텀 비교")
        elif pmode == "RS3M_TOP2":
            lines.append("Breadth 60~70% **선택적 업종 강세**로 3개월 RS Top2 운용")
        elif pmode.startswith("NON_TREND"):
            lines.append("Breadth 40~60% **비추세**로 최근 1개월을 제외한 6개월 Rank Momentum Top3 사용 · 업종 최대 25%와 금속 보조 최대 50%")
        elif pmode.startswith("RECOVERY"):
            lines.append("Breadth 30~40% **회복**으로 과거 리더 눌림 또는 금속 Overlay 추적")
        elif pmode == "DEEP_CASH":
            lines.append("Breadth 30% 미만 **깊은 약세**. S&P500 낙폭 단계 매수조건과 금속 ETF 적격조건이 모두 충족되지 않아 **주식 0% · 현금 100% 대기**")
        elif pmode.startswith("DEEP"):
            lines.append("Breadth 30% 미만 **깊은 약세**로 S&P500 낙폭 단계 또는 금속 Overlay 적용")

    delta = pre_exp - cur_exp
    if abs(delta) >= 0.005:
        if market == "US":
            lines.append(
                f"주식 비중 **{_fmt_pct(cur_exp)} → {_fmt_pct(pre_exp)} ({delta*100:+.0f}%p)**, "
                f"현금 비중 **{_fmt_pct(1-cur_exp)} → {_fmt_pct(1-pre_exp)} ({-delta*100:+.0f}%p)**"
            )
        else:
            lines.append(
                f"투자비중은 이번달 대비 **{abs(delta):.0%}p {'늘어나는' if delta > 0 else '줄어드는'} 방향**"
            )

    st.info("\n\n".join(lines))
    st.caption("※ 다음달 미리 체크는 최신 데이터일까지를 월말로 가정한 시뮬레이션이며, 실제 리밸런싱은 월말 확정 신호를 사용합니다.")


# ============================================================
# v11.69 · 회원 홈: 월간 전략의 경량 요약만 조회
# ============================================================
def _home_monthly_snapshot(result, updated):
    pair = _monthly_signal_pair(result)
    if pair is None:
        return None
    out = {"latest": str(pair["latest_data_date"].date()), "updated": str(updated or ""),
           "current_period": str(pair["current_period"]), "next_period": str(pair["next_period"])}
    for key in ("current", "preview"):
        row = pair[key]
        try:
            stock = float(row.get("Final_Exposure", np.nan))
            cash = float(row.get("Cash_Exposure", np.nan))
            if not (np.isfinite(stock) and np.isfinite(cash) and 0 <= stock <= 1.00000001 and 0 <= cash <= 1.00000001 and abs(stock + cash - 1) < 1e-6):
                return None
        except (TypeError, ValueError):
            return None
        breadth = row.get("Breadth", np.nan)
        out[key] = {"stock": stock, "cash": cash, "mode": _fmt_raw_text(row.get("Mode")),
                    "signal": _fmt_signal_date(row.get("Signal_Date")),
                    "effective": _fmt_signal_date(row.get("Effective_Date")),
                    "breadth": float(breadth) if pd.notna(breadth) else None}
    # Never promote a preview with no actual effective date to confirmed.
    if out["current"]["effective"] in ("NaT", "None", ""):
        out["current"] = None
    if out["preview"]["effective"] not in ("NaT", "None", "") or out["preview"]["signal"] != out["latest"]:
        out["preview"] = None
    return out


@st.cache_data(ttl=60, show_spinner=False, max_entries=1)
def _home_file_versions():
    # Directory metadata only, not the full strategy payloads.
    url = f"https://api.github.com/repos/{GH_OWNER}/{GH_DATA_REPO}/contents/dashboard_data"
    r = requests.get(url, headers=_gh_headers(), params={"ref": GH_BRANCH}, timeout=15)
    r.raise_for_status()
    return {item["name"]: item.get("sha") for item in r.json() if isinstance(item, dict) and item.get("type") == "file"}


def _home_read_uncached(key):
    # Legacy fallback: read one result at a time, never put full data in a home cache/session.
    url = f"https://api.github.com/repos/{GH_OWNER}/{GH_DATA_REPO}/contents/dashboard_data/{key}.pkl"
    headers = _gh_headers().copy()
    headers["Accept"] = "application/vnd.github.raw+json"
    r = requests.get(url, headers=headers, params={"ref": GH_BRANCH}, timeout=60)
    r.raise_for_status()
    raw = r.content
    obj = pickle.loads(gzip.decompress(raw) if raw[:2] == b"\x1f\x8b" else raw)
    return obj.get("result"), obj.get("updated")


@st.cache_data(ttl=86400, show_spinner=False, max_entries=8)
def _home_load_snapshot(key, source_sha, summary_sha):
    # SHA-keyed cache contains only tiny dictionaries. A changed file invalidates the key.
    if not source_sha:
        return None
    if summary_sha:
        try:
            snapshot, _ = _home_read_uncached(key + "_home")
            if isinstance(snapshot, dict) and snapshot.get("source_sha") == source_sha:
                return snapshot
        except Exception:
            pass
    # Existing deployments do not yet have a summary. Extract from the existing saved result.
    result, updated = _home_read_uncached(key)
    try:
        return _home_monthly_snapshot(result, updated)
    finally:
        del result
        gc.collect()


def _render_home_allocation(label, data, market):
    import html as _html
    esc = lambda v: _html.escape(str(v))
    if not data:
        st.info("확인 가능한 저장 신호가 없습니다.")
        return
    stock, cash = data["stock"] * 100, data["cash"] * 100
    mode = _mode_korean(data.get("mode"), market)
    breadth = data.get("breadth")
    breadth_text = f"{breadth:.1%}" if breadth is not None else "-"
    st.markdown(f"""<div class="card" style="margin:8px 0 12px;min-height:0">
      <div class="label">{esc(label)}</div>
      <div style="display:flex;justify-content:space-between;gap:8px;margin:8px 0;font-weight:800;font-size:1.15rem">
        <span>주식 {stock:.0f}%</span><span>현금 {cash:.0f}%</span></div>
      <div role="img" aria-label="주식 {stock:.0f}%, 현금 {cash:.0f}%" style="display:flex;height:13px;border-radius:8px;overflow:hidden;background:#66758a;margin-bottom:12px">
        <div style="width:{stock:.6f}%;background:#4f9cff"></div><div style="width:{cash:.6f}%;background:#66758a"></div></div>
      <div class="sub">{esc(mode)} · Breadth120 {esc(breadth_text)}</div>
      <div class="sub">신호일 {esc(data.get('signal','-'))}{' · 적용일 '+esc(data['effective']) if data.get('effective') not in ('NaT','None','') else ''}</div>
    </div>""", unsafe_allow_html=True)


def render_home():
    st.subheader("국장 · 미장 월간 주식/현금 비중")
    st.caption("자동 연동: 투자전략 → 한국 월단위 리밸런싱 투자전략 / 미국 월단위 리밸런싱 투자전략")
    st.caption("각 시장별 월말 목표비중입니다. 다음 달 잠정 비중은 최신 종가를 월말로 가정한 값이며, 실제 보유비중이나 확정 매매 신호가 아닙니다. 미국 금속 ETF도 투자비중에 포함됩니다.")
    if st.button("저장된 비중 새로고침", key="refresh_home_allocation"):
        _home_file_versions.clear()
        _home_load_snapshot.clear()
    try:
        versions = _home_file_versions()
    except Exception:
        st.warning("저장소의 최신 버전을 확인할 수 없습니다. 잠시 후 새로고침해 주세요.")
        return
    columns = st.columns(2)
    for col, key, market, title in zip(columns, ("kr_monthly", "us_monthly"), ("KR", "US"), ("🇰🇷 국장", "🇺🇸 미장")):
        with col:
            st.markdown("### " + title)
            try:
                snapshot = _home_load_snapshot(key, versions.get(key + ".pkl"), versions.get(key + "_home.pkl"))
            except Exception:
                snapshot = None
            if not snapshot:
                st.info("저장된 월단위 전략 신호를 확인할 수 없습니다. 해당 투자전략 메뉴에서 업데이트해 주세요.")
                continue
            st.caption(f"데이터 기준일 {snapshot['latest']} · 저장 {snapshot['updated']}")
            _render_home_allocation(_month_label(snapshot['current_period']) + " 확정 목표", snapshot['current'], market)
            _render_home_allocation(_month_label(snapshot['next_period']) + " 잠정 목표", snapshot['preview'], market)
            if snapshot['current'] and snapshot['preview']:
                delta = (snapshot['preview']['stock'] - snapshot['current']['stock']) * 100
                st.caption(f"다음 달 잠정 주식비중 변화: {delta:+.0f}%p")
    st.caption("관리자가 연결된 월단위 전략을 계산·저장하면 홈도 자동 반영됩니다. 홈에서 전략을 다시 계산하지 않습니다. 두 시장은 각각 100% 기준이며 합산 계좌 비중이 아닙니다.")


if ACTIVE_PAGE == "홈":
    render_home()


# ============================================================
# 한국 월단위 리밸런싱 투자전략 · V2.6
# ============================================================
if ACTIVE_PAGE == "한국 월단위 리밸런싱 투자전략":
    st.subheader("한국 월단위 리밸런싱 투자전략")
    st.caption("V2.6 · 월말 리밸런싱 · Breadth 60~75% 구간 3개월 RS Top3 / 26주 가점 / 회복·역추세 / 3년 중앙값 ×2 적응형 변동성 방어 / Fear & Greed")
    st.caption("데이터 소스: HTS에서 직접 수집한 코스피·ETF 일별 종가 Excel")
    st.caption("업로드한 Excel은 저장하지 않고 계산 결과만 GitHub에 저장합니다. 방문자는 마지막 저장 결과만 조회합니다.")
    updated_caption("kr_monthly")

    if IS_ADMIN:
        st.warning("관리자 전용 계산입니다. HTS에서 직접 수집한 최신 국내 ETF 종가 Excel(.xlsx)을 올린 뒤 계산하세요.")
        kr_monthly_file = st.file_uploader(
            "국내 월단위 전략 Excel 업로드",
            type=["xlsx"],
            key="kr_monthly_excel_upload",
            help="HTS 파일 기준: '데이터' 시트, A열 날짜 / B열 코스피 / C열 이후 ETF 종가",
        )
        if st.button(
            "📥 국내 월단위 리밸런싱 전략 계산 및 저장",
            key="run_kr_monthly",
            disabled=(kr_monthly_file is None),
        ):
            with st.spinner("국내 월단위 리밸런싱 V2.6을 계산 중입니다..."):
                try:
                    excel_bytes = kr_monthly_file.getvalue()
                    st.session_state.kr_monthly_result = run_kr_monthly_rebalance(
                        excel_bytes,
                        kr_monthly_file.name,
                    )
                    if st.session_state.kr_monthly_result[0]:
                        st.session_state.kr_monthly_updated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        persist_current_result("kr_monthly")
                        st.success("국내 월단위 리밸런싱 전략 계산·저장 완료")
                    else:
                        st.error("국내 월단위 리밸런싱 전략 계산 중 오류가 발생했습니다.")
                except Exception as e:
                    st.error(f"국내 월단위 전략 실행 오류: {e}")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자에게는 Excel 업로드/계산 기능이 표시되지 않습니다.")

    r = st.session_state.kr_monthly_result
    if r is None:
        st.info("저장된 결과가 없습니다. 관리자가 최신 Excel을 한 번 업로드해 계산하면 이후 회원은 저장 결과를 조회할 수 있습니다.")
    elif r[0]:
        render_monthly_strategy_highlights(r, "KR")
        st.markdown("---")
        st.markdown("### 원본 전략 표·그래프")
        st.caption("최근 신호 표와 기존 그래프는 그대로 표시합니다. 원본의 '현재 최종 신호 1건' 출력은 위의 확정/임시 2개 결과와 중복되어 숨겼습니다.")
        render_monthly_colab_result(r, "KR")
    else:
        st.error("국내 월단위 리밸런싱 전략 계산 오류")
        render_colab_result(r)


# ============================================================
# 미국 월단위 리밸런싱 투자전략 · V8.2 RESEARCH_TWO
# ============================================================
if ACTIVE_PAGE == "미국 월단위 리밸런싱 투자전략":
    st.subheader("미국 월단위 리밸런싱 투자전략")
    st.caption("미국 월단위 개선안 2조건 · 52개 ETF · Breadth 70% · NASDAQ RS +3.5% · 비추세 업종 최대 25% + 금속 보조 50% · 전체기간 백테스트")
    st.caption("데이터 소스: HTS에서 직접 수집한 미국 ETF 일별 종가 Excel")
    st.caption("업로드한 Excel은 저장하지 않고 계산 결과만 GitHub에 저장합니다. 방문자는 마지막 저장 결과만 조회합니다.")
    updated_caption("us_monthly")

    if IS_ADMIN:
        st.warning("관리자 전용 계산입니다. HTS에서 직접 수집한 최신 미국 ETF 종가 Excel(.xlsx)을 올린 뒤 계산하세요.")
        us_monthly_file = st.file_uploader(
            "미국 월단위 전략 Excel 업로드",
            type=["xlsx"],
            key="us_monthly_excel_upload",
            help="HTS 파일 기준: 첫 시트, A열 날짜 / B열 이후 SPY·SOXX·QQQ 등 티커 헤더의 ETF 종가. 기존 36개는 필수, 추가 16개는 유효 종가 127일 이상이면 자동 편입됩니다. XLV/XLY/XLC/IWM/RSP는 월단위 전략에서 자동 무시합니다.",
        )
        if st.button(
            "📥 미국 월단위 리밸런싱 전략 계산 및 저장",
            key="run_us_monthly",
            disabled=(us_monthly_file is None),
        ):
            with st.spinner("미국 월단위 리밸런싱 V8.2를 계산 중입니다..."):
                try:
                    excel_bytes = us_monthly_file.getvalue()
                    st.session_state.us_monthly_result = run_us_monthly_rebalance(
                        excel_bytes,
                        us_monthly_file.name,
                    )
                    if st.session_state.us_monthly_result[0]:
                        st.session_state.us_monthly_updated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        persist_current_result("us_monthly")
                        st.success("미국 월단위 리밸런싱 전략 계산·저장 완료")
                    else:
                        st.error("미국 월단위 리밸런싱 전략 계산 중 오류가 발생했습니다.")
                        if IS_ADMIN and len(st.session_state.us_monthly_result) > 2 and st.session_state.us_monthly_result[2]:
                            with st.expander("오류 상세 보기"):
                                st.code(str(st.session_state.us_monthly_result[2])[-12000:], language="text")
                except Exception as e:
                    st.error(f"미국 월단위 전략 실행 오류: {e}")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자에게는 Excel 업로드/계산 기능이 표시되지 않습니다.")

    r = st.session_state.us_monthly_result
    if r is None:
        st.info("저장된 결과가 없습니다. 관리자가 최신 Excel을 한 번 업로드해 계산하면 이후 회원은 저장 결과를 조회할 수 있습니다.")
    elif r[0]:
        render_monthly_strategy_highlights(r, "US")
        st.markdown("---")
        st.markdown("### 원본 전략 표·그래프")
        st.caption("최근 신호 표와 기존 그래프는 그대로 표시합니다. 원본의 '현재 최종 신호 1건' 출력은 위의 확정/임시 2개 결과와 중복되어 숨겼습니다.")
        render_monthly_colab_result(r, "US")
    else:
        st.error("미국 월단위 리밸런싱 전략 계산 오류")
        render_colab_result(r)



# ============================================================
# 투자전략 · 미국 인버스 혼용 전략 · 최종 조건부 월간 리밸런싱
# ============================================================
if ACTIVE_PAGE == "미국 인버스 혼용 전략":
    st.subheader("미국 인버스 혼용 전략")
    st.caption("QQQ·TIP 6개월 추세 · HYG/IEI 4개월 신용 안전핀 · 기존 변동성 2배 안전핀 · 조건부 QLD/SOXX 및 하락장 PSQ 전환")
    st.caption("미국 위험신호와 같은 HTS Excel · 월말에만 신호 확정 · 원본 Excel 미저장 · 두 메뉴 공통 GitHub 결과")
    _shared_inverse_update("inverse")
    r = st.session_state.us_inverse_result
    if _inverse_current_summary(r) is None:
        st.info("신용 안전핀 4개월선 버전의 저장 결과가 없습니다. 관리자가 공통 HTS Excel로 계산·저장하면 두 메뉴에 동시에 반영됩니다.")
    else:
        updated_caption("us_inverse")
        render_us_inverse_mixed(r)

if ACTIVE_PAGE == "미국 ETF 소라티노 및 상대강도":
    st.subheader("미국 ETF 소라티노 및 상대강도")
    st.caption("52주 신고가 전략과 같은 HTS Excel 수정종가를 사용해 Mansfield RS · 모멘텀 · Sortino · 정배열을 계산합니다. Yahoo Finance를 사용하지 않습니다.")
    updated_caption("us_sector")
    if IS_ADMIN:
        uploaded = st.file_uploader(
            "📂 미국 ETF 공통 Excel 업로드 · DB 시트 (일자, SPY, QQQ, ETF 수정종가)",
            type=["xlsx", "xls"],
            key="us_etf_shared_sector_upload",
        )
        excel_bytes, excel_name = _remember_us_etf_excel(uploaded)
        if excel_bytes is not None:
            st.caption(f"공통 입력파일: {excel_name} · 52주 개선전략과 동일한 가격 검증을 거친 뒤 분석합니다.")
            if st.button("▶ 이 Excel로 미국 ETF 소라티노·상대강도 계산 · 저장", key="upd_us_sector_excel"):
                with st.spinner("Excel 수정종가로 Mansfield RS · Momentum · Sortino · 정배열 계산 중..."):
                    st.session_state.us_sector_result = run_us_sector(excel_bytes)
                    if st.session_state.us_sector_result[0]:
                        st.session_state.us_sector_updated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        persist_current_result("us_sector")
                        st.success("계산 완료. Colab형 표·그래프 출력 순서를 저장했습니다.")
                    else:
                        st.error("미국 ETF 소라티노·상대강도 계산 오류")
                        if len(st.session_state.us_sector_result) > 2 and st.session_state.us_sector_result[2]:
                            with st.expander("오류 상세 보기"):
                                st.code(str(st.session_state.us_sector_result[2])[-16000:], language="text")
        else:
            st.info("관리자 전용: 미국 ETF 수정종가 Excel을 선택하세요.")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자 접속으로 Excel을 다시 읽거나 Yahoo 데이터를 받지 않습니다.")

    r = st.session_state.us_sector_result
    if r is None:
        st.info("저장된 결과가 없습니다. 관리자가 미국 ETF Excel로 한 번 계산·저장하면 이후 저장 결과를 조회할 수 있습니다.")
    elif r[0]:
        render_us_sector_colab(r[1])
    else:
        st.error("미국 ETF 소라티노·상대강도 계산 오류")
        if isinstance(r, tuple) and len(r) > 2 and r[2]:
            st.code(str(r[2])[-16000:], language="text")

if ACTIVE_PAGE == "한국 ETF 소라티노 및 상대강도":
    st.subheader("한국 ETF 소라티노 및 상대강도")
    st.caption("엑셀 '데이터' 시트의 DATE / 코스피 / 업종 ETF 가격열을 사용해 전체 분석 로직을 실행합니다.")
    st.caption("업로드한 원본 코드를 거의 그대로 실행하고, 결과도 Google Colab처럼 print → 표 → 그래프 순서로 표시합니다. 변동성 조정 모멘텀은 이평선 조건 없는 1개만, Sortino는 10일선/20일선/10주선 이상 3개를 유지합니다.")
    if IS_ADMIN:
        uploaded=st.file_uploader("📂 국내시장 최신 엑셀 업로드", type=["xlsx","xls"], key="kr_sector_excel")
        if uploaded is None:
            st.info("관리자 전용: 엑셀을 선택한 뒤 계산 버튼을 누르세요.")
        else:
            st.caption(f"선택 파일: {uploaded.name}")
            if st.button("▶ 업로드한 엑셀로 국내 주도업종 계산 · 저장", key="run_kr_sector"):
                with st.spinner("Mansfield RS · Momentum · Sortino · Breadth · 정배열 · 52주 전략까지 계산 중..."):
                    st.session_state.kr_sector_result=run_korea_sector(uploaded.getvalue())
                    if st.session_state.kr_sector_result[0]:
                        st.session_state.kr_sector_updated=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        persist_current_result("kr_sector")
                        st.success("계산 완료. Colab형 출력 순서를 저장했습니다. 표/텍스트와 그래프 좌표를 gzip 압축 저장하므로 스크린샷을 누적하지 않습니다.")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자 접속으로 계산하거나 엑셀을 다시 읽지 않습니다.")
    updated_caption("kr_sector")
    r=st.session_state.kr_sector_result
    if r is None:
        st.info("저장된 한국 ETF 소라티노·상대강도 결과가 없습니다. 관리자가 엑셀을 올려 한 번 계산하면 이후 계속 유지됩니다.")
    elif r[0]:
        render_korea_sector_compact(r[1])
    else:
        st.error("한국 ETF 소라티노·상대강도 계산 오류")
        st.code(r[2][-16000:],language="text")


# ============================================================
# 한국 일별 수급 동향 점검 · 관리자 KRX 엑셀 업로드형
# ============================================================
_etfs_DATE_RE = re.compile(r'^(?:19|20)\d{6}$')

_etfs_NAME_PREFIX = re.compile(r'^(?:KODEX|TIGER|ACE|RISE|SOL|PLUS|HANARO|KOSEF|KIWOOM|TIMEFOLIO|KoAct|KOACT|1Q|WON|BNK|FOCUS|ARIRANG|TREX|KINDEX|KBSTAR|SMART|MASTER|WOORI|TRUSTON|UNICORN|DS|DAISHIN|HK|KCGI|WOORI|ITF|히어로즈)\s+',re.I)

_etfs_SECTORS = [
 ('반도체/장비', ['반도체','hbm','파운드리','메모리반도체','반도체소부장','dram','낸드','칩스']),
 ('2차전지/배터리', ['2차전지','배터리','리튬','이차전지','전기차배터리']),
 ('전력/원전', ['전력','원자력','원전','전선','송배전','변압기','전력기기','에너지인프라','smr','전력설비']),
 ('방산/우주', ['방산','방위','우주','항공우주','방위산업']),
 ('조선/해운', ['조선','해운','조선업','선박']),
 ('바이오/헬스', ['바이오','헬스케어','제약','의료','신약','의약']),
 ('금융/은행', ['은행','금융','보험','증권','금융지주']),
 ('로봇/AI', ['로봇','휴머노이드','인공지능','ai','인공지능','자율주행']),
 ('자동차/모빌리티', ['자동차','미래차','모빌리티','전기차','전장']),
 ('IT/소프트웨어', ['소프트웨어','인터넷','게임','클라우드','200it','it플러스','테크','정보기술','플랫폼','빅테크']),
 ('소비/유통', ['소비','화장품','뷰티','여행','레저','식품','음식료','패션','유통','엔터','미디어','콘텐츠','한류','kpop','k-pop']),
 ('건설/인프라', ['건설','인프라','부동산','리츠','건축','산업재']),
 ('에너지/정유', ['정유','석유','에너지','신재생','태양광','수소','풍력']),
 ('소재/철강', ['철강','비철','구리','소재','희토류','광산']),
 ('배당/가치', ['고배당','배당','밸류업','주주환원','가치주','우량주']),
]

_etfs_OVERSEAS_WORDS = ['미국','중국','차이나','일본','인도','인디아','대만','베트남','홍콩','글로벌','선진국','신흥국','유럽','프랑스','독일','영국','브라질','멕시코','아시아','나스닥','nasdaq','s&p','sp500','다우존스','dow','러셀','russell','msci world','미국채','엔비디아','테슬라','애플','마이크로소프트','일본','us ','usd','인도네시아','항셍','해외','중화권','미중','유로존','필라델피아','월드','world','인도니프티']

_etfs_BONDS_WORDS=['채권','국고채','국채','단기채','머니마켓','금리','cd금리','sofr','kofr','mmf','통안채','종합채','회사채','우량채','krf','특수은행채','파킹','달러단기','예금','금융채','현금','초단기','rp액티브']

_etfs_COMMODITY_WORDS=['금현물','금선물','은선물','귀금속','원유','천연가스','wti','브렌트','원자재','구리선물','달러선물','엔선물','통화선물','골드선물','은현물']

_etfs_STRATEGY_WORDS=['커버드콜','coveredcall','타겟데일리','타겟위클리','옵션프리미엄']

_etfs_DERIVATIVE_WORDS=['레버리지','인버스','2x','3x','-2x','-1x']

def _etfs_is_broad_index(name):
    n=_etfs_NAME_PREFIX.sub('',name.strip()).strip().lower().replace(' ','')
    # 코스피200, 코스닥150, KRX300, 코스피, 코스닥, 200, 200TR/200선물/200동일가중.
    # 반도체TOP10 / 200IT 같은 업종 지수는 여기 포함되지 않음.
    patterns=[
      r'^(?:코스피|kospi)(?:200|100|50)?(?:tr|선물|레버리지|인버스|동일가중|액티브|중소형|위클리|타겟|$|\()',
      r'^(?:코스닥|kosdaq)(?:150|100|50)?(?:tr|선물|레버리지|인버스|동일가중|액티브|위클리|타겟|$|\()',
      r'^krx(?:300|100|200|종합)(?:tr|레버리지|액티브|$|\()',
      r'^200(?:tr|선물|레버리지|인버스|동일가중|액티브|커버드콜|위클리|타겟|$|\()',
      r'^150(?:tr|선물|레버리지|인버스|액티브|$|\()',
      r'^(?:msci|ftse)korea(?:tr|액티브|$|\()',
      r'^한국(?:시장|종합주가지수)(?:$|\()',
    ]
    return any(re.search(p,n) for p in patterns)

def _etfs_classify(name):
    s=str(name).lower().replace(' ','')
    broad=_etfs_is_broad_index(str(name))
    if any(x in s for x in _etfs_DERIVATIVE_WORDS): kind='레버리지·인버스'
    elif any(x in s for x in _etfs_STRATEGY_WORDS): kind='커버드콜·옵션'
    elif any(x in s for x in _etfs_BONDS_WORDS): kind='채권·금리·현금'
    elif any(x in s for x in _etfs_COMMODITY_WORDS): kind='원자재·통화'
    elif any(x in s for x in _etfs_OVERSEAS_WORDS): kind='해외주식'
    elif broad: kind='국내 시장대표지수'
    else: kind='국내주식·기타'
    sector='기타/미분류'
    for label,words in _etfs_SECTORS:
        if any(w in s for w in words):
            sector=label;break
    # broad index and derivatives never contribute to domestic sector view;
    # coverage is deliberately conservative and independently reviewable.
    sector_target=(kind=='국내주식·기타' and sector!='기타/미분류')
    return {'유형':kind,'업종':sector,'지수ETF': '제외' if broad else '포함',
            '지수제외대상':not broad,'업종대상':sector_target}

def _etfs_normalize_code(v):
    if v is None:return ''
    if isinstance(v,(int,float)) and int(v)==v:return str(int(v)).zfill(6)
    s=str(v).strip().upper()
    if not s:return ''
    if re.fullmatch(r'\d+(?:\.0+)?',s):return s.split('.')[0].zfill(6)
    return s

def _etfs_numeric(v):
    if v is None or str(v).strip()=='': return None
    try:
        x = float(str(v).replace(',','').replace('%','').strip())
        return x if x == x and abs(x) != float('inf') else None
    except (TypeError, ValueError): return None

def _etfs_safe_growth(a,b):
    return b/a-1 if a is not None and b is not None and a>0 else None

def run_etf_share_top30(uploaded_bytes):
    from openpyxl import load_workbook
    columns = ["종목코드", "ETF명", "1일 좌수증감률", "3거래일 좌수증감률", "5거래일 좌수증감률"]
    book = load_workbook(io.BytesIO(uploaded_bytes), read_only=True, data_only=True)
    try:
        dates = []
        for name in book.sheetnames:
            if _etfs_DATE_RE.fullmatch(name):
                try: datetime.strptime(name, "%Y%m%d")
                except ValueError: continue
                dates.append(name)
        dates = sorted(dates)[-6:]
        if len(dates) < 2:
            raise ValueError("YYYYMMDD 날짜 시트가 최소 2개 필요합니다.")
        history = []
        for day in dates:
            rows = iter(book[day].values)
            header = next(rows, ())
            head = [re.sub(r"\s+", "", str(v or "")) for v in header]
            try: ci, ni, si = [head.index(x) for x in ("종목코드", "종목명", "상장좌수")]
            except ValueError: raise ValueError(f"{day}: 종목코드·종목명·상장좌수 헤더를 확인하세요.")
            values = {}
            for row in rows:
                code = _etfs_normalize_code(row[ci])
                if not code or code in values: continue
                shares = _etfs_numeric(row[si])
                if shares is None or shares <= 0: continue
                values[code] = (str(row[ni] or "").strip(), shares)
            if not values: raise ValueError(f"{day}: 유효 ETF 없음")
            history.append(values)
    finally:
        book.close()
    result = []
    for code in sorted(history[-1].keys() & history[-2].keys()):
        name = history[-1][code][0]
        if not _etfs_classify(name)["업종대상"]: continue
        def growth(k):
            if len(history) < k+1 or any(code not in h for h in history[-k-1:]): return None
            return _etfs_safe_growth(history[-k-1][code][1], history[-1][code][1])
        result.append([code, name, growth(1), growth(3), growth(5)])
    df = pd.DataFrame(result, columns=columns)
    for col in columns[2:]: df[col] = pd.to_numeric(df[col], errors="coerce")
    # 동일한 업종_증가Top30 구성: 5일(부족시 3일/1일) 양수 순위, 이후 1일 내림차순 표시
    sortcol = columns[4] if len(dates)>=6 else columns[3] if len(dates)>=4 else columns[2]
    df = df.loc[df[sortcol]>0].sort_values([sortcol, columns[2]], ascending=False, kind="stable") if sortcol != columns[2] else df.loc[df[sortcol]>0].sort_values(sortcol, ascending=False, kind="stable")
    df = df.head(30).sort_values(columns[2], ascending=False, kind="stable").reset_index(drop=True)
    return {"table":df, "date":dates[-1], "sort_basis":sortcol, "observations":len(dates)}


if ACTIVE_PAGE == "한국 ETF 좌수증가":
    st.subheader("한국 ETF 좌수증가")
    st.caption("국내 업종·테마 ETF · 업종_증가Top30 · 1일 좌수증감률 내림차순")
    if IS_ADMIN:
        etfs_file = st.file_uploader("KRX ETF 상장좌수 원천 엑셀 업로드", type=["xlsx"], key="kr_etf_shares_upload")
        if etfs_file is not None and st.button("계산 · GitHub 저장", key="kr_etf_shares_run"):
            with st.spinner("ETF 좌수증감률 계산 중..."):
                try:
                    new_result = run_etf_share_top30(etfs_file.getvalue())
                    new_updated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    ok, msg = github_save_result("kr_etf_shares", new_result, new_updated)
                    if ok:
                        st.session_state["kr_etf_shares_result"] = new_result
                        st.session_state["kr_etf_shares_updated"] = new_updated
                        st.success(msg)
                    else: st.error(msg)
                except Exception as exc:
                    st.error(f"계산 또는 저장 실패: {exc}")
    updated_caption("kr_etf_shares")
    r = st.session_state.get("kr_etf_shares_result")
    if r is None:
        st.info("관리자가 원천 엑셀을 업로드하여 저장하면 최신 표가 표시됩니다.")
    else:
        st.caption(f"기준일: {r['date']} · 선정 기준: {r['sort_basis']} 양수 상위 30개 · 표시 순서: 1일 내림차순")
        if r["observations"] < 6:
            st.caption("관측일 부족으로 3일 또는 5일 수치는 공란일 수 있습니다.")
        st.caption("날짜 시트가 연속 거래일이어야 정확한 거래일 증감률입니다. 상장좌수 분할·병합 등에 유의하세요.")
        df = r["table"]
        st.dataframe(df.style.format({c:"{:+.2%}" for c in df.columns[2:]}, na_rep="—"), hide_index=True, use_container_width=True)

if ACTIVE_PAGE == "한국 일별 수급 동향 점검":
    st.subheader("한국 일별 수급 동향 점검")
    st.caption("KRX 사모·투신·연기금·외국인 매수대금과 시가총액을 이용한 당일 수급 순위")
    st.caption("필요 시트: 사모 / 투신 / 연기금 / 외국인 / 시가총액 / 코스피업종 / 코스닥업종")

    if IS_ADMIN:
        flow_file = st.file_uploader(
            "📂 거래소 수급데이터 및 시가총액 엑셀 업로드",
            type=["xlsx","xlsm"],
            key="kr_flow_excel",
            help="KRX 원본 7개 시트를 가진 파일을 업로드합니다. 결과 엑셀을 다시 올릴 필요는 없습니다.",
        )
        if flow_file is None:
            st.info("관리자 전용: 거래소 수급·시가총액 파일을 선택한 뒤 계산 버튼을 누르세요.")
        else:
            st.caption(f"선택 파일: {flow_file.name}")
            if st.button("▶ 한국 일별 수급 순위 계산 · 저장", key="run_kr_flow"):
                with st.spinner("사모·투신·연기금·외국인 매수대금과 시가총액 순위를 계산 중..."):
                    try:
                        result = run_korea_daily_flow(flow_file.getvalue())
                        st.session_state["kr_flow_result"] = result
                        st.session_state["kr_flow_updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        ok, msg = persist_current_result("kr_flow")
                        if ok:
                            st.success(f"계산 + GitHub 영구저장 완료 · {msg}")
                    except Exception:
                        st.error("한국 일별 수급 계산 중 오류가 발생해 기존 저장 결과는 덮어쓰지 않았습니다.")
                        st.code(traceback.format_exc()[-16000:], language="text")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자 접속으로 엑셀을 읽거나 다시 계산하지 않습니다.")

    updated_caption("kr_flow")
    r = st.session_state.get("kr_flow_result")
    if r is None:
        st.info("저장된 한국 일별 수급 결과가 없습니다. 관리자가 거래소 수급데이터 엑셀을 업로드해 한 번 계산·저장하면 이후 접속에서도 그대로 유지됩니다.")
    else:
        render_korea_daily_flow(r)



# ============================================================
# 한국 SIO 과매도·과매수: 관리자 엑셀 업로드형
# ============================================================
if ACTIVE_PAGE == "한국 과매도 과매수 점검":
    st.header("한국 과매도 과매수 점검")
    st.caption("SIO · 코스피200 / 코스닥150 / 코스피대형주 시장 내부 강도")

    if IS_ADMIN:
        sio_file = st.file_uploader(
            "📂 SIO 기초데이터 최신 엑셀 업로드",
            type=["xlsx"],
            key="kr_sio_excel",
            help="날짜 시트(예: 20261016 또는 2026-10-16)를 계속 추가하면, 다시 업로드·계산할 때 시계열이 자동으로 늘어납니다.",
        )
        if sio_file is not None:
            st.caption(f"선택 파일: {sio_file.name}")
            if st.button("▶ 업로드한 엑셀로 SIO 계산 · 저장", key="run_kr_sio"):
                with st.spinner("종목군별 SIO 계산 중..."):
                    try:
                        result = run_korea_sio(sio_file.getvalue())
                        st.session_state["kr_sio_result"] = result
                        st.session_state["kr_sio_updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        save_ok, save_msg = persist_current_result("kr_sio")
                        if save_ok:
                            st.success(f"계산 + GitHub 영구저장 완료 · {save_msg}")
                    except Exception as e:
                        st.error("SIO 계산 중 오류가 발생해 기존 저장 결과는 덮어쓰지 않았습니다.")
                        st.code(traceback.format_exc()[-12000:], language="text")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자 접속으로 엑셀을 읽거나 다시 계산하지 않습니다.")

    updated_caption("kr_sio")
    r = st.session_state.get("kr_sio_result")
    if r is None:
        st.info("저장된 SIO 결과가 없습니다. 관리자가 SIO 기초데이터 엑셀을 업로드해 한 번 계산·저장하면 이후 접속에서도 그대로 유지됩니다.")
    else:
        render_korea_sio_result(r)


# ============================================================
# 한국 과열·공포: 관리자 엑셀 업로드형
# ============================================================
if ACTIVE_PAGE == "한국 피어앤그리드 오실레이터":
    st.header("한국 피어앤그리드 오실레이터 · KOSPI & KOSDAQ")
    st.caption("KOSPI / KOSDAQ Fear & Greed 차트만 표시합니다.")

    if IS_ADMIN:
        kr_fg_file = st.file_uploader(
            "📂 한국 피어앤그리드 최신 엑셀 업로드",
            type=["xlsx", "xlsm"],
            key="kr_fg_excel"
        )
        if kr_fg_file is not None:
            st.caption(f"선택 파일: {kr_fg_file.name}")
            if st.button("▶ 업로드한 엑셀로 한국 피어앤그리드 계산 · 저장", key="run_kr_fg"):
                with st.spinner("한국 Fear & Greed 및 보조지표 계산 중..."):
                    result = run_korea_fear_greed(kr_fg_file.getvalue())
                    st.session_state["kr_fg_result"] = result

                    if result[0]:
                        st.session_state["kr_fg_updated"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        save_ok, save_msg = persist_current_result("kr_fg")

                        if save_ok:
                            # 실제 GitHub에서 즉시 다시 읽어 저장까지 확인
                            chk_result, chk_updated = github_load_result("kr_fg")
                            if chk_result is not None:
                                st.success(f"계산 + GitHub 영구저장 확인 완료 · {save_msg}")
                            else:
                                st.error("계산은 완료됐지만 GitHub 재조회 확인에 실패했습니다. 저장소의 dashboard_data/kr_fg.pkl을 확인하세요.")
                        # save 실패 메시지는 persist_current_result에서 이미 출력
                    else:
                        st.error("계산 중 오류가 발생해 기존 저장 결과는 덮어쓰지 않았습니다.")
    else:
        st.caption("최신 저장 결과를 조회하는 화면입니다. 방문자 접속으로 엑셀을 다시 읽거나 계산하지 않습니다.")

    if st.session_state.get("kr_fg_updated"):
        st.caption(f"마지막 업데이트: {st.session_state.get('kr_fg_updated')}")

    r = st.session_state.get("kr_fg_result")
    if r is None:
        st.info("저장된 결과가 없습니다. 관리자가 최신 엑셀을 업로드해 한 번 계산·저장하면 이후 접속에서도 그대로 유지됩니다.")
    else:
        render_korea_fear_greed_graphs_only(r)



# 업종 수급 오실레이터: 엑셀 내 고정 그림만 추출, 원본 시계열은 저장하지 않음.
def extract_sector_oscillator_images(file_obj, filename, sheet_name="업종그래프"):
    def rels_path(part):
        return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part)+".rels")
    def resolve(part, target):
        return posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join(posixpath.dirname(part), target))
    with zipfile.ZipFile(file_obj) as z:
        def xml(part):
            if z.getinfo(part).file_size > 5_000_000:
                raise ValueError("엑셀 그림 구조가 너무 큽니다.")
            return ET.fromstring(z.read(part))
        def rels(part):
            return {r.get("Id"): resolve(part,r.get("Target")) for r in xml(rels_path(part)) if r.get("TargetMode") != "External" and r.get("Target")}
        rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        embed = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
        wb = "xl/workbook.xml"
        sheet = next((e for e in xml(wb).findall(".//{*}sheet") if e.get("name") == sheet_name), None)
        if sheet is None: raise ValueError(f"{sheet_name} 시트가 없습니다.")
        part = rels(wb)[sheet.get(rid)]
        sheet_rels = rels(part)
        entries = []
        total = 0
        for drawing in xml(part).findall("{*}drawing"):
            dpart = sheet_rels[drawing.get(rid)]
            dr = rels(dpart)
            for anchor in xml(dpart):
                pic = anchor.find("{*}pic")
                if pic is None: continue
                pos = anchor.find("{*}from")
                row = int(pos.findtext("{*}row", "0")) if pos is not None else 0
                col = int(pos.findtext("{*}col", "0")) if pos is not None else 0
                prop = pic.find(".//{*}cNvPr")
                blip = pic.find(".//{*}blip")
                if blip is None or blip.get(embed) not in dr: continue
                media = dr[blip.get(embed)]
                if not media.startswith("xl/media/") or not media.lower().endswith(".png"):
                    raise ValueError("고정 PNG 그림 형식만 지원합니다.")
                size = z.getinfo(media).file_size
                total += size
                if total > 12_000_000 or len(entries) >= 120:
                    raise ValueError("그림 용량 또는 개수 제한을 초과했습니다.")
                raw = z.read(media)
                if not raw.startswith(b"\x89PNG\r\n\x1a\n"): raise ValueError("잘못된 PNG 그림입니다.")
                label = (prop.get("descr") or prop.get("name") or "업종 그래프") if prop is not None else "업종 그래프"
                entries.append((row, col, label.replace(" 수급 오실레이터 고정 그림", ""), raw))
        if not entries: raise ValueError(f"{sheet_name} 시트에서 고정 그림을 찾지 못했습니다.")
    entries.sort(key=lambda x: (x[0], x[1]))
    match = re.search(r"(20\d{2})[.\-_]?(\d{2})[.\-_]?(\d{2})", filename)
    date = "파일명에서 확인되지 않음"
    if match:
        try: date = datetime(*map(int, match.groups())).strftime("%Y-%m-%d")
        except ValueError: pass
    return {"date":date, "images":[{"name":x[2],"png":x[3]} for x in entries]}

if ACTIVE_PAGE == "업종 수급 오실레이터":
    st.subheader("업종 수급 오실레이터")
    st.caption("업종그래프 시트의 원본 고정 PNG · 엑셀 배치 순서 그대로 · 재계산 없음")
    if IS_ADMIN:
        osc_upload = st.file_uploader("업종오실레이터 고정그림 엑셀 업로드", type=["xlsx"], key="kr_sector_osc_upload")
        if osc_upload is not None and st.button("그림 추출 · GitHub 저장", key="kr_sector_osc_save"):
            try:
                osc_upload.seek(0)
                new_osc = extract_sector_oscillator_images(osc_upload, osc_upload.name)
                osc_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                ok, msg = github_save_result("kr_sector_osc", new_osc, osc_time)
                if ok:
                    st.session_state["kr_sector_osc_result"] = new_osc
                    st.session_state["kr_sector_osc_updated"] = osc_time
                    st.success(msg)
                else: st.error(msg)
            except Exception as exc: st.error(f"그림 추출 또는 저장 실패: {exc}")
    updated_caption("kr_sector_osc")
    osc_result = st.session_state.get("kr_sector_osc_result")
    if not osc_result:
        st.info("관리자가 고정그림 엑셀을 업로드하여 저장하면 표시됩니다.")
    else:
        pictures = osc_result["images"]
        st.caption(f"기준일(파일명): {osc_result['date']} · 총 {len(pictures)}개 업종")
        # 원본 3열 크기 유지, 페이지 구분 없이 전체 업종을 세로 스크롤로 표시.
        # 모바일은 기존 CSS로 1열. 저장/로딩 구조는 기존과 동일.
        for offset in range(0,len(pictures),3):
            for col, picture in zip(st.columns(3), pictures[offset:offset+3]):
                with col:
                    st.image(picture["png"], caption=picture["name"], use_container_width=True)



# v11.73: 일정 시트만 읽고 표시용 4개 열만 저장

def read_member_schedule(file_bytes):
    from openpyxl import load_workbook
    book = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    try:
        if "일정" not in book.sheetnames:
            raise ValueError("'일정' 시트가 없습니다.")
        ws = book["일정"]
        records = []
        header_found = False
        year = ""
        def clean(v):
            return "" if v is None else str(v).strip()
        for row in ws.iter_rows(min_col=2, max_col=5, values_only=True):
            y, period, subject, detail = map(clean, row)
            if not header_found:
                if (period, subject, detail) == ("시기", "관련종목 및 업종", "내용"):
                    header_found = True
                continue
            if y:
                year = y
            if not any((period, subject, detail)):
                continue
            records.append({"연도": year, "시기": period, "관련종목 및 업종": subject, "내용": detail})
        if not header_found or not records:
            raise ValueError("일정 시트의 헤더 또는 일정 데이터가 없습니다.")
        return {"rows": records}
    finally:
        book.close()

if ACTIVE_PAGE == "주요일정":
    st.subheader("주요일정")
    st.caption("카페라떼 회원용 일정 및 수주잔고 엑셀의 ‘일정’ 시트 기준 · 원본 순서 유지")
    if IS_ADMIN:
        schedule_upload = st.file_uploader("회원용 일정 엑셀 업로드", type=["xlsx"], key="kr_schedule_upload")
        if schedule_upload is not None and st.button("일정 업데이트 · GitHub 저장", key="kr_schedule_save"):
            try:
                new_schedule = read_member_schedule(schedule_upload.getvalue())
                schedule_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                ok, msg = github_save_result("kr_schedule", new_schedule, schedule_time)
                if ok:
                    st.session_state["kr_schedule_result"] = new_schedule
                    st.session_state["kr_schedule_updated"] = schedule_time
                    st.success(msg)
                else:
                    st.error(msg)
            except Exception as exc:
                st.error(f"일정 읽기 또는 저장 실패: {exc}")
    updated_caption("kr_schedule")
    schedule_result = st.session_state.get("kr_schedule_result")
    if not schedule_result:
        st.info("관리자가 일정 엑셀을 업로드하면 최신 일정이 표시됩니다.")
    else:
        schedule_df = pd.DataFrame(schedule_result["rows"], columns=["연도", "시기", "관련종목 및 업종", "내용"])
        st.caption(f"전체 {len(schedule_df)}개 일정")
        import html as _schedule_html
        # HTML 표는 긴 설명을 줄바꿈하여 원문 전체를 표시한다.
        _schedule_table = schedule_df.to_html(index=False, escape=True, border=0, classes="td-schedule-table")
        st.markdown("""<style>
        .td-schedule-wrap{overflow-x:auto;width:100%;}
        .td-schedule-table{width:100%;min-width:720px;border-collapse:collapse;table-layout:fixed;font-size:.88rem;}
        .td-schedule-table th,.td-schedule-table td{padding:9px 10px;border:1px solid #2a3958;text-align:left;vertical-align:top;white-space:pre-wrap;overflow-wrap:anywhere;}
        .td-schedule-table th,.td-schedule-table td{background:transparent;}
        .td-schedule-table th:nth-child(1){width:9%;}.td-schedule-table th:nth-child(2){width:19%;}.td-schedule-table th:nth-child(3){width:29%;}.td-schedule-table th:nth-child(4){width:43%;}
        </style>""" + '<div class="td-schedule-wrap">' + _schedule_table + '</div>', unsafe_allow_html=True)


# v11.74: 주요 수주잔고 — 동일 엑셀의 주요수주잔고 시트 내 PNG만 보관
if ACTIVE_PAGE == "주요 수주잔고":
    st.subheader("주요 수주잔고")
    st.caption("카페라떼 회원용 일정 및 수주잔고 엑셀 · 주요수주잔고 시트의 원본 그림 · 재계산 없음")
    if IS_ADMIN:
        backlog_upload = st.file_uploader("회원용 일정 및 수주잔고 엑셀 업로드", type=["xlsx"], key="kr_backlog_upload")
        if backlog_upload is not None and st.button("수주잔고 그림 추출 · GitHub 저장", key="kr_backlog_save"):
            try:
                backlog_upload.seek(0)
                new_backlog = extract_sector_oscillator_images(backlog_upload, backlog_upload.name, sheet_name="주요수주잔고")
                backlog_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                ok, msg = github_save_result("kr_backlog", new_backlog, backlog_time)
                if ok:
                    st.session_state["kr_backlog_result"] = new_backlog
                    st.session_state["kr_backlog_updated"] = backlog_time
                    st.success(msg)
                else:
                    st.error(msg)
            except Exception as exc:
                st.error(f"그림 추출 또는 저장 실패: {exc}")
    updated_caption("kr_backlog")
    backlog_result = st.session_state.get("kr_backlog_result")
    if not backlog_result:
        st.info("관리자가 회원용 엑셀을 업로드하면 주요 수주잔고 그래프가 표시됩니다.")
    else:
        pictures = backlog_result["images"]
        st.caption(f"총 {len(pictures)}개 그래프 · 엑셀 배치 순서")
        for offset in range(0, len(pictures), 3):
            for col, picture in zip(st.columns(3), pictures[offset:offset+3]):
                with col:
                    st.image(picture["png"], use_container_width=True)
