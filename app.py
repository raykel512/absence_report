import streamlit as st
from docx import Document
from io import BytesIO
from datetime import date, timedelta
import pandas as pd
# from workalendar.asia import SouthKorea # 공휴일 제외 라이브러리 (선택 사항, 현재는 미포함)

st.set_page_config(page_title="자동 결석 신고서 생성기", layout="centered")
st.title("📝 자동 결석 신고서 생성")
st.caption("Word 템플릿 파일에 데이터를 채워 넣어 신고서를 즉시 다운로드합니다.")

# ----------------------------------------------------
# A. 데이터 입력값 설정
# ----------------------------------------------------

# 예시 학생 명단 (선택 박스용)
STUDENTS = {
    "10101": {"학년": 1, "반": 1, "번호": 1, "이름": "김철수"},
    "10102": {"학년": 1, "반": 1, "번호": 2, "이름": "이영희"},
    "20315": {"학년": 2, "반": 3, "번호": 15, "이름": "박민재"},
    # 실제 학생 명단으로 대체해야 합니다 (예: Google Sheet에서 불러오기)
}

st.subheader("1. 결석 학생 정보 입력")
# 학생 선택 후 자동으로 학년/반/번호가 채워지도록 설정
student_options = {f"{s['학년']}-{s['반']}-{s['번호']} {s['이름']}": k for k, s in STUDENTS.items()}
selected_key = st.selectbox(
    "학생 선택",
    options=list(student_options.keys()),
    index=None
)

if selected_key:
    student_data = STUDENTS[student_options[selected_key]]
    
    # 템플릿 채우기에 사용될 총 일수 계산 (간단 버전: 단순 일수 차이)
    def calculate_days(start, end):
        # 공휴일 및 주말 제외 로직은 추가 구현이 필요합니다.
        # 현재는 단순히 날짜 차이만 계산합니다.
        if start > end:
            return 0
        return (end - start).days + 1
        
    st.subheader("2. 결석 기간 및 사유")
    
    col1, col2 = st.columns(2)
    with col1:
        start_date = st.date_input("시작일", date.today())
    with col2:
        end_date = st.date_input("종료일", date.today())
    
    total_days = calculate_days(start_date, end_date)
    st.markdown(f"**👉 총 결석 예상 일수 (단순 계산): {total_days}일** (※ 공휴일/휴무일 미포함 로직 추가 필요)")
        
    reason = st.text_area("결석 사유 (신고서 사유 항목)", "독감으로 인한 자가 격리")
    
    # 담임교사 확인서용 결석 종류 선택 (질병/인정/기타)
    st.subheader("3. 결석 종류 및 첨부 서류 정보")
    absence_type = st.radio(
        "결석 종류 선택 (담임 확인서용)",
        options=['질병', '인정', '기타'],
        index=0
    )
    
    etc_doc = st.text_input("기타 첨부 서류 명칭 (없으면 비워두세요)", "")
    
    # ----------------------------------------------------
    # B. 워드 템플릿 처리 함수
    # ----------------------------------------------------
    
    @st.cache_resource
    def get_template_document(path):
        """템플릿 문서를 캐시하여 반복 로딩 방지"""
        try:
            return Document(path)
        except Exception as e:
            st.error(f"템플릿 파일 '{path}' 로드 실패. 파일이 있는지 확인하세요.")
            st.stop()
            
    def fill_docx_template(data):
        document = get_template_document("absence_template.docx")

        # 체크박스(표)를 위한 X/공백 매핑
        chk_질병 = 'X' if absence_type == '질병' else ' '
        chk_인정 = 'X' if absence_type == '인정' else ' '
        chk_기타 = 'X' if absence_type == '기타' else ' '

        replacements = {
            "{{학년}}": str(data["학년"]),
            "{{반}}": str(data["반"]),
            "{{번호}}": str(data["번호"]),
            "{{학생_이름}}": data["이름"],
            "{{일간}}": str(data["총_일수"]),
            "{{사유}}": data["사유"],
            
            # 날짜 분리
            "{{시작_월}}": str(data["시작일"].month),
            "{{시작_일}}": str(data["시작일"].day),
            "{{종료_월}}": str(data["종료일"].month),
            "{{종료_일}}": str(data["종료일"].day),
            "{{제출_월}}": str(date.today().month),
            "{{제출_일}}": str(date.today().day),
            "{{확인_월}}": str(date.today().month),
            "{{확인_일}}": str(date.today().day),

            # 체크박스/기타 서류
            "{{기타_서류}}": etc_doc,
            "{{결석종류_질병}}": chk_질병,
            "{{결석종류_인정}}": chk_인정,
            "{{결석종류_기타}}": chk_기타,
            
        }

        # 문서의 모든 단락과 테이블에서 플레이스홀더를 찾아서 대체
        # 1) 단락 내 텍스트 대체
        for p in document.paragraphs:
            for key, value in replacements.items():
                if key in p.text:
                    p.text = p.text.replace(key, str(value))
                    
        # 2) 테이블 내 텍스트 대체 (신고서 양식에 테이블이 많이 쓰이므로 중요)
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for key, value in replacements.items():
                            if key in p.text:
                                p.text = p.text.replace(key, str(value))
                                
        return document

    # ----------------------------------------------------
    # C. 파일 생성 및 다운로드
    # ----------------------------------------------------
    
    # 최종 대체 데이터 조합
    final_data = {
        "학년": student_data["학년"],
        "반": student_data["반"],
        "번호": student_data["번호"],
        "이름": student_data["이름"],
        "총_일수": total_days,
        "시작일": start_date,
        "종료일": end_date,
        "사유": reason,
    }

    st.markdown("---")
    if st.button("결석 신고서 생성 및 다운로드", use_container_width=True):
        st.subheader("4. 결과 확인")
        
        doc = fill_docx_template(final_data)
        
        if doc:
            doc_buffer = BytesIO()
            doc.save(doc_buffer)
            doc_buffer.seek(0)
            
            file_name = f"결석신고서_{final_data['이름']}_{final_data['시작일'].strftime('%Y%m%d')}.docx"
            
            st.download_button(
                label=f"📥 {file_name} 다운로드",
                data=doc_buffer,
                file_name=file_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
            st.success("신고서 생성이 완료되었습니다! 다운로드 후 인쇄하여 사용하세요.")
            st.balloons()

else:
    st.info("먼저 결석한 학생을 선택해주세요.")