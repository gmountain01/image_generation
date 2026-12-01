# -*- coding: utf-8 -*-
"""4권(AI 이미지·영상·음악) 진행 현황 사이트 데이터 생성 → index.html 의 /*DATA*/ 구간을 갈아 끼운다.
근거: 00_자료조사/교사AI도서_전수조사_20261028.xlsx(도서), 00_기획서/toc_cache.jsonl + 01_자료조사/toc_extra.jsonl(예스24 목차),
      01_자료조사/3·4권_시장조사_에듀테크·이미지동영상_20261125.docx 2장 "4권 툴 목록"(툴 정보)
실행: python build_site.py
"""
import json, re
from pathlib import Path
import openpyxl

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent

# 툴: 시장조사 2장 표(29종). 판정 ◎ 학생 직접 사용 가능 / ○ 교사 중심(학생은 조건부) / △ 교사만. alias = 목차에서 찾을 이름
TOOLS = [
 # 이름, 분류, 교실 활용 예, 한국어, 무료·교육용, 이용 연령, 워터마크·저작권, 판정, 별칭, 링크
 ("캔바 AI(Magic Media·Dream Lab)", "이미지", "수업자료·학생 포스터 이미지", "O", "K-12 교육용 100% 무료", "교육용 학생 가능, 13세 미만 보호자 동의", "관리자 AI 권한 제어, 학생 콘텐츠 학습 안 함", "◎", ["캔바", "Canva", "Magic Media", "매직 미디어"], "https://www.canva.com/ko_kr/education/"),
 ("Adobe Express 교육용 / Firefly", "이미지", "포스터, 색칠 도안", "교육 페이지 O", "초중고 무료", "교사 초대·학교 발급, 외부 모델 18+", "상업적 안전 학습, 학생 안전검색", "◎", ["Adobe Express", "어도비 익스프레스", "Firefly", "파이어플라이"], "https://www.adobe.com/education/express/"),
 ("제미나이 이미지(나노바나나 2)", "이미지", "과학 개념 그림", "O", "개인 무료, Workspace for Education 포함", "개인 만 14+, 학교 계정 전 연령(18세 미만 편집·업로드 제한)", "SynthID", "◎(학교 계정)", ["나노바나나", "나노 바나나", "Nano Banana", "Imagen", "이마젠"], "https://gemini.google.com/"),
 ("챗GPT 이미지", "이미지", "역사 장면 삽화", "O", "무료(횟수 비공개)", "13+, 18세 미만 보호자 허락", "C2PA+SynthID", "○", ["DALL", "달리E", "달리·E", "달리 E", "GPT 이미지", "GPT-4o 이미지", "챗GPT 이미지", "ChatGPT 이미지"], "https://chatgpt.com/"),
 ("MS Copilot 이미지(옛 Designer)", "이미지", "대화형 생성", "O", "무료, M365 교육용", "13+, 학교 계정 13~17세 허용", "미확인", "○", ["Copilot 이미지", "코파일럿 이미지", "MS Designer", "MS 디자이너", "Image Creator", "빙 이미지", "Bing Image"], "https://copilot.microsoft.com/"),
 ("미리캔버스 AI", "이미지", "AI 드로잉, AI PPT", "국산", "11개 시도교육청 교직원 약 38만 명 무료", "미확인", "미확인", "○", ["미리캔버스"], "https://www.miricanvas.com/"),
 ("투닝", "웹툰", "문장→웹툰, 역사 인물", "국산", "충남교육청 전 교직원 무상(~2027)", "미확인", "미확인", "◎(교육청 환경)", ["투닝", "Tooning"], "https://tooning.io/"),
 ("오토드로우", "그림 보조", "낙서→클립아트", "미확인", "완전 무료, 로그인 없음", "계정 없음", "—", "◎", ["오토드로우", "AutoDraw"], "https://www.autodraw.com/"),
 ("미드저니", "이미지", "고품질 일러스트", "미확인", "유료(월 10달러~)", "13+, 16세 미만 보호자", "플랜별 상이", "△", ["미드저니", "Midjourney"], "https://www.midjourney.com/"),
 ("Ideogram", "이미지", "글자 포함 포스터", "미확인", "주 30크레딧", "13+, 유료 18+", "플랜별 상이", "△", ["Ideogram", "아이디오그램"], "https://ideogram.ai/"),
 ("구글 Flow(Veo·나노바나나)", "영상 생성", "도입용 짧은 영상", "미확인", "하루 50크레딧(교육 계정 포함)", "18+", "SynthID, 한국은 가시 워터마크", "△", ["Veo", "베오", "Google Flow", "구글 Flow", "구글 플로우", "Whisk", "위스크"], "https://labs.google/flow"),
 ("Kling", "영상 생성", "이미지→영상", "미확인", "하루 66크레딧(2차 출처), 워터마크", "13+(미성년 보호자 동의)", "상업 이용 불가", "△", ["Kling", "클링"], "https://klingai.com/"),
 ("Runway", "영상 생성", "영상 생성·편집", "약관 한국어", "1회 125크레딧, 워터마크", "13+, 18세 미만 보호자", "무료 워터마크", "△", ["Runway", "런웨이"], "https://runwayml.com/"),
 ("Hailuo", "영상 생성", "텍스트·이미지→영상", "미확인", "1회 크레딧(3일 소멸)", "16+", "표시 의무", "△", ["Hailuo", "하이루오"], "https://hailuoai.video/"),
 ("Pika", "영상 생성", "짧은 효과 영상", "미확인", "무료(비상업, 워터마크)", "13+", "무료 워터마크", "△", ["Pika", "피카"], "https://pika.art/"),
 ("캔바 영상 생성(Veo 3)", "영상 생성", "소리 포함 8초 영상", "O", "Pro 등 월 5회, 교육용 포함 미확인", "캔바 기준", "미확인", "△", ["캔바 AI 영상", "캔바 영상 생성"], "https://www.canva.com/ko_kr/ai-video-generator/"),
 ("NotebookLM 동영상 개요", "해설 영상", "자료→해설 영상", "O", "Workspace for Education", "학교 계정 18세 미만 가능(관리자 설정)", "—", "◎", ["비디오 개요", "동영상 개요", "영상 개요", "Video Overview"], "https://notebooklm.google"),
 ("HeyGen", "아바타", "영어 안내 영상 더빙", "O", "무료(워터마크)", "18+", "무료 워터마크", "△", ["HeyGen", "헤이젠"], "https://www.heygen.com/"),
 ("Synthesia", "아바타", "아바타 영상", "O", "무료(워터마크)", "18세 미만 불가", "무료 워터마크", "△", ["Synthesia", "신디시아", "신세시아"], "https://www.synthesia.io/"),
 ("D-ID", "아바타", "사진→말하는 아바타", "미확인", "14일 체험", "미확인", "체험 워터마크", "△", ["D-ID", "디아이디"], "https://www.d-id.com/"),
 ("Vrew(브루)", "편집", "자동 자막, 텍스트→영상", "국산", "무료 플랜, 2026-12-01 10단계 개편", "미확인(1인 1계정)", "미확인", "○", ["Vrew", "브루"], "https://vrew.ai/ko/"),
 ("CapCut(캡컷)", "편집", "템플릿 편집", "O", "무료+인앱", "한국 14+ 또는 16+(출처 상충)", "미확인, 얼굴 바꾸기 기능", "△", ["CapCut", "캡컷"], "https://www.capcut.com/ko-kr/"),
 ("Clipchamp", "편집", "브라우저 편집", "미확인", "M365 A3/A5 포함", "미확인(COPPA 준수)", "미확인", "◎(학교 M365)", ["Clipchamp", "클립챔프"], "https://clipchamp.com/"),
 ("구글 Vids", "편집", "슬라이드형 영상, 아바타", "O", "개인 무료(AI 월 6~10회), 교육용 만들기는 Plus 등", "미확인", "SynthID 추정(미확인)", "○", ["Vids", "구글 비즈"], "https://workspace.google.com/products/vids/"),
 ("캔바 비디오", "편집", "템플릿 편집", "O", "교육용 무료", "캔바 교육용 기준", "미확인", "◎", ["캔바 비디오", "캔바 동영상", "캔바 영상", "Canva 동영상", "Canva 영상"], "https://www.canva.com/ko_kr/video-editor/"),
 ("Suno", "음악", "학급 노래", "미확인", "무료는 비상업·출처 표기", "13+, 13~17세 보호자 동의", "무료곡 상업 이용 불가", "○", ["Suno", "수노"], "https://suno.com/"),
 ("구글 Lyria 3(제미나이 앱)", "음악", "30초 곡", "O", "제미나이 앱 내", "18+", "SynthID", "△", ["Lyria", "리리아"], "https://deepmind.google/models/lyria/"),
 ("Napkin AI", "시각자료", "글→도식", "미확인", "주 500크레딧", "13+, 18세 미만 보호자", "—", "○", ["Napkin", "냅킨"], "https://www.napkin.ai/"),
 ("Gamma", "시각자료", "AI 발표자료", "O", "가입 시 400크레딧 1회", "미확인", "—", "△", ["감마", "Gamma"], "https://gamma.app/"),
]

SKIP_CAT = {"바이브코딩"}
# 제목만으로도 4권 참고 도서로 보는 말
TITLE_RE = re.compile(r"이미지|영상|동영상|웹툰|그림책|쇼츠|미술|음악|캔바")

# 화면에서 묶는 큰 분류 (TOOLS 의 세부 분류 → 묶음)
GROUP = {
 "이미지": "이미지 생성",
 "웹툰": "웹툰·그림 보조", "그림 보조": "웹툰·그림 보조",
 "영상 생성": "영상 생성",
 "해설 영상": "아바타·해설 영상", "아바타": "아바타·해설 영상",
 "편집": "영상 편집",
 "음악": "음악·시각자료", "시각자료": "음악·시각자료",
}


def load_books():
    ws = openpyxl.load_workbook(ROOT / "00_자료조사/교사AI도서_전수조사_20261028.xlsx", read_only=True)["전수조사DB"]
    rows = list(ws.iter_rows(values_only=True))
    H = rows[0]
    return [dict(zip(H, r)) for r in rows[1:]]


def load_toc():
    toc = {}
    for p in [ROOT / "00_기획서/toc_cache.jsonl", HERE / "01_자료조사/toc_extra.jsonl"]:
        for line in p.open(encoding="utf-8"):
            d = json.loads(line)
            # 예전 캐시는 목차 뒤에 예스24 '펼쳐보기접어보기' 버튼·스크립트가 붙어 있음
            t = (d.get("toc") or "").split("펼쳐보기")[0].lstrip(">").strip()
            if t:
                toc[d["url"]] = t
    return toc


# 목차 정리: 글은 원문 그대로, 기호·쪽 번호·부속 줄(머리말 등)을 걷어내고 줄마다 단계(1~4)를 붙인다 → [[단계, 글], ...]
FRONT = re.compile(r"^(머리말|머리글|추천사|프롤로그|에필로그|들어가며|들어가는 ?(말|글)|시작하며|시작하는 글|마치며|나가며|맺음말|작가의 말|"
                   r"이 책의 (구성|200% 활용법|특징)|책의 구성|더 알아보기|찾아보기|독자지원센터|참고문헌|저자 소개|감사의 글)(\s|$)")
LEAD = re.compile(r"^(┗|└|ㄴ|[-–·•●▶■□○*]|_+)\s*")
PAGE = re.compile(r"\s+[0-9]{1,3}(\s[0-9]{1,2})?$")


KINDS = [  # (단계 우선순위, 패턴) 위에서부터 먼저 맞는 것. 책마다 나온 것만 1~4단계로 다시 매긴다
    (0, re.compile(r"^\[?\s*(PART|Part|part)\s*\.?\s*([0-9]+|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+)|^\[?\s*(제\s*)?[0-9]+\s*부(?![가-힣])")),
    (1, re.compile(r"^(CHAPTER|Chapter|chapter)\s*\.?\s*[0-9]+|^(제\s*)?[0-9]+\s*장(?![가-힣])|^부록")),
    (2, re.compile(r"^(SECTION|Section|LESSON|Lesson|_?Class|UNIT|Unit)\b|^[0-9]+\s*-\s*[0-9]+(?![0-9])|^[0-9]+\.[0-9]+\s")),
    (3, re.compile(r"^[0-9]{1,3}\s*[.|]?\s+\S|^(실습|Step|STEP)\s*[0-9]+")),
    (3.5, re.compile(r"^\[[^\]]+\]")),
    (4, re.compile(r"^([가-하]\.|[0-9]+\)|[①-⑳]|※|팁:)")),
]


def clean_toc(text):
    raw = [l.rstrip() for l in text.split("\n") if l.strip()]
    # 쪽 번호가 줄 끝에 붙은 책(30% 이상)만 떼기
    strip_pg = sum(bool(PAGE.search(l)) for l in raw) >= 0.3 * max(1, len(raw))
    rows = []  # [표기 단계 또는 None(바로 위 줄의 아래), 글]
    for l in raw:
        indent = len(l) - len(l.lstrip())
        t = l.strip()
        if re.fullmatch(r"[=\-_~·.\s]+", t):
            continue
        t = t.strip("|").strip()
        if strip_pg:
            t = PAGE.sub("", t)
        lead = LEAD.match(t)
        t = LEAD.sub("", t)
        t = re.sub(r"\s*\|\s*", " · ", t).strip(" ·")
        t = re.sub(r"\s{2,}", " ", t)
        if not t or FRONT.match(t):
            continue
        # 기호·들여쓰기로 시작한 줄과 번호 없는 줄은 표기 단계 없이 '바로 위 줄의 아래'
        kind = None if lead or indent >= 2 else next((k for k, p in KINDS if p.match(t)), None)
        rows.append([kind, t])
    # 표기 단계는 이 책에 나온 것만 1부터 다시 매기고, 나머지 줄은 위 표기 줄 + 1 (최대 5)
    rank = {k: i + 1 for i, k in enumerate(sorted({k for k, _ in rows if k is not None}))}
    out, cur = [], 0
    for k, t in rows:
        if k is None:
            out.append([min(cur + 1, 5), t])
        else:
            cur = min(rank[k], 4)
            out.append([cur, t])
    return out


def _check_toc():
    r = clean_toc("머리말\nPART 01. 시작\nPreview 들어가기\n01 챗GPT 시작하기\n    ┗ 대비해요.\n2장 둘째\n가. 세부\n===\n| 시작 | 기준\n찾아보기")
    assert r == [[1, "PART 01. 시작"], [2, "Preview 들어가기"], [3, "01 챗GPT 시작하기"], [4, "대비해요."],
                 [2, "2장 둘째"], [4, "가. 세부"], [5, "시작 · 기준"]], r


def hits(text, aliases):
    # 'ZEP'이 'ZEP 퀴즈' 안에서도 잡히는 건 허용(ZEP 퀴즈는 ZEP 서비스라서)
    return any(a in text for a in aliases)


def main():
    _check_toc()
    toc = load_toc()
    books = []
    for r in load_books():
        if r["구분"] != "A_본조사" or r["주제분류"] in SKIP_CAT:
            continue
        t = toc.get(r["예스24 링크"]) or ""
        hay = " ".join(str(x or "") for x in (r["도서명"], r["부제"], r["주요 툴"], t))
        used = [i for i, tool in enumerate(TOOLS) if hits(hay, tool[8])]
        if not used and not TITLE_RE.search(r["도서명"] or ""):
            continue
        books.append({
            "id": r["No"], "title": r["도서명"], "sub": r["부제"] or "", "author": r["저자"] or "",
            "authorType": r["저자유형"] or "", "pub": r["출판사"] or "", "date": str(r["출간일"] or "")[:10],
            "pages": r["쪽수"], "sales": r["판매지수"] or 0, "level": r["학교급"] or "", "cat": r["주제분류"],
            "summary": r["책소개(요약)"] or "", "url": r["예스24 링크"] or "", "toc": clean_toc(t), "tools": used,
        })
    books.sort(key=lambda b: -(b["sales"] or 0))
    tools = [dict(zip(["name", "cat", "ai", "ko", "free", "age", "mark", "verdict", "alias", "url"], t)) for t in TOOLS]
    research = json.loads((HERE / "01_자료조사/툴_공식자료_20261201.json").read_text(encoding="utf-8"))
    for i, tool in enumerate(tools):
        for prefix, changes in research.items():
            if tool["name"].startswith(prefix):
                tool.update(changes)
                break
        if tool["name"] == "Kling":
            tool["free"] = "무료 크레딧 수량·갱신 주기 확인 필요"
            tool["mark"] = "플랜별 워터마크·상업 이용 조건 확인 필요"
        tool["group"] = GROUP.get(tool["cat"], "기타")
        tool["books"] = [b["id"] for b in books if i in b["tools"]]
    data = json.dumps({"tools": tools, "books": books}, ensure_ascii=False, separators=(",", ":"))
    data = data.replace("</", "<\\/")
    page = HERE / "index.html"
    s = page.read_text(encoding="utf-8")
    s, n = re.subn(r"/\*DATA\*/.*?/\*DATA\*/", lambda m: "/*DATA*/" + data + "/*DATA*/", s, flags=re.S)
    assert n == 1, "index.html 에 /*DATA*/ 구간이 없음"
    page.write_text(s, encoding="utf-8")
    # GitHub Pages 용 완성본: 아티팩트가 붙여 주던 문서 틀(doctype·head·기본 리셋)을 직접 붙인다
    (HERE / "docs").mkdir(exist_ok=True)
    (HERE / "docs/index.html").write_text(
        '<!doctype html><html lang="ko"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">'
        '<style>body{margin:0}img{max-width:100%}[hidden]{display:none!important}</style></head><body>\n'
        + s + '\n</body></html>\n', encoding="utf-8")
    print(f"툴 {len(tools)}종, 도서 {len(books)}권, 목차 있는 책 {sum(1 for b in books if b['toc'])}권")


if __name__ == "__main__":
    main()
