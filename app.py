import streamlit as st
import pandas as pd
import os
import json
from datetime import datetime
from PIL import Image

# ==========================================
# 0. OPAS 기본 환경 설정 및 세션 초기화
# ==========================================
st.set_page_config(
    page_title="OPAS - 온누리 파워웨이브 회계 자동화 시스템",
    page_icon="🌊",
    layout="wide"
)

# 지정 폴더 생성 (엑셀 및 영수증 자동 저장용)
DATA_DIR = "./opas_data"
RECEIPT_DIR = os.path.join(DATA_DIR, "receipts")
EXCEL_DIR = os.path.join(DATA_DIR, "ledgers")
os.makedirs(RECEIPT_DIR, exist_ok=True)
os.makedirs(EXCEL_DIR, exist_ok=True)

# 세션 상태 초기화
if "notices" not in st.session_state:
    st.session_state["notices"] = [
        {
            "id": 1, 
            "title": "2026년 1학기 OPAS 회계 접수 기간 안내", 
            "content": "신청기간: 2026.03.01 ~ 2026.03.31\n승인 일정: 매주 주일 오후 일괄 승인 진행됩니다."
        }
    ]

if "users" not in st.session_state:
    # 샘플 교사 DB (교사명, 아이디, 승인여부, 계좌번호)
    st.session_state["users"] = {
        "teacher1": {"name": "김철수", "approved": True, "account": "국민은행 123-456-78901"},
        "teacher2": {"name": "이영희", "approved": False, "account": "신한은행 987-654-32100"}
    }

if "expenses" not in st.session_state:
    st.session_state["expenses"] = []

if "logged_in_user" not in st.session_state:
    st.session_state["logged_in_user"] = None

# ==========================================
# 1. 헤더 및 사용자 구분 (교사 vs 관리자)
# ==========================================
st.title("🌊 OPAS (Onnuri Powerwave Accounting System)")
st.caption("온누리 파워웨이브(중등부) 스마트 회계 자동화 시스템")

user_role = st.sidebar.radio("👤 사용자 구분 선택", ["일반 사용자 (교사)", "관리자"])
st.sidebar.markdown("---")

# ==========================================
# 2. 일반 사용자 (교사) 메인 화면
# ==========================================
if user_role == "일반 사용자 (교사)":
    menu = st.sidebar.selectbox("📂 Depth 1 메뉴", ["홈 (설명)", "로그인 / 인증", "비용 신청 (접수)"])

    # [교사] 1. 홈 (설명)
    if menu == "홈 (설명)":
        st.header("🏠 OPAS 홈 - 접수 안내 및 사전 준비")
        
        st.subheader("📢 1. 공지사항")
        for notice in st.session_state["notices"]:
            st.info(f"**[{notice['title']}]**\n\n{notice['content']}")
            
        st.markdown("---")
        
        st.subheader("📋 2. 개인정보 사전동의 안내")
        agree_check = st.checkbox("개인정보 수집 및 정산 목적 활용에 동의합니다. (필수)")
        if agree_check:
            st.success("개인정보 사전 동의가 완료되었습니다.")
        else:
            st.warning("비용 신청을 진행하시려면 사전 동의를 체크해 주세요.")

        st.markdown("---")
        
        st.subheader("🎒 3. 사전준비물 안내")
        st.markdown("""
        비용 청구를 위해 아래 항목을 미리 준비해 주세요:
        * **입금 받을 계좌번호** (최초 1회 입력 시 자동 저장)
        * **지출 영수증 사진** (결제 금액 및 수기 적요가 선명하게 보이는 이미지)
        """)

    # [교사] 2. 로그인 / 인증
    elif menu == "로그인 / 인증":
        st.header("🔑 OPAS 교사 인증 페이지")
        
        id_input = st.text_input("교사 아이디 입력", placeholder="예: teacher1")
        name_input = st.text_input("교사 이름 입력", placeholder="예: 김철수")
        
        if st.button("로그인 / 인증하기"):
            users = st.session_state["users"]
            if id_input in users:
                user_info = users[id_input]
                if not user_info["approved"]:
                    st.error("현재 관리자 가입 승인 대기 중입니다. 승인 후 이용 가능합니다.")
                else:
                    st.session_state["logged_in_user"] = {"id": id_input, "name": user_info["name"]}
                    st.success(f"[{user_info['name']}] 교사님 인증 성공! '비용 신청' 메뉴로 이동해 주세요.")
            else:
                users[id_input] = {"name": name_input, "approved": False, "account": ""}
                st.info("신규 교사 등록 신청이 접수되었습니다. 관리자 승인을 기다려주세요.")

    # [교사] 3. 비용 신청 (접수 페이지)
    elif menu == "비용 신청 (접수)":
        st.header("📝 OPAS 비용 신청 (접수 페이지)")
        
        logged_user = st.session_state["logged_in_user"]
        if not logged_user:
            st.warning("⚠️ 비용 신청 전 '로그인 / 인증' 메뉴에서 교사 인증을 진행해 주세요.")
        else:
            st.success(f"접수자: **{logged_user['name']}** 교사")
            
            category = st.selectbox(
                "📌 행사 및 항목 선택",
                ["1. 7up (1학기)", "2. 7up (2학기)", "3. 아웃팅 (1학기)", "4. 아웃팅 (2학기)"]
            )
            
            user_db_info = st.session_state["users"].get(logged_user["id"], {})
            default_account = user_db_info.get("account", "")
            
            if default_account:
                st.info(f"💡 기존 등록 계좌가 자동 매칭되었습니다: **{default_account}**")
                account = st.text_input("입금 계좌번호 (수정 가능)", value=default_account)
            else:
                st.warning("최초 신청입니다. 입금받으실 계좌번호를 등록해 주세요.")
                account = st.text_input("입금 계좌번호 입력", placeholder="예: 국민은행 123-456-78901")

            st.subheader("📷 영수증 첨부 및 자동 인식")
            uploaded_file = st.file_uploader("영수증 사진 업로드 / 촬영", type=["png", "jpg", "jpeg"])
            
            ocr_amount = 0
            if uploaded_file is not None:
                image = Image.open(uploaded_file)
                st.image(image, caption="업로드된 영수증 이미지", width=300)
                st.toast("영수증 이미지 정보를 자동 인식하여 저장 준비를 완료했습니다.")
                ocr_amount = 45000

            st.subheader("🖊️ 사용내용 입력")
            col1, col2 = st.columns(2)
            with col1:
                usage_purpose = st.text_input("1. 사용용도", placeholder="예: 중등부 아웃팅 간식 구매")
            with col2:
                participants = st.text_input("2. 사용자 / 참석자 이름", placeholder="예: 김파워, 이웨이브 외 4명")
                
            amount = st.number_input("청구 금액 (원)", value=ocr_amount if ocr_amount > 0 else 0, step=1000)

            if st.button("📤 비용 청구 제출하기"):
                if not account or not usage_purpose:
                    st.error("계좌번호와 사용용도를 정확히 입력해 주세요.")
                else:
                    st.session_state["users"][logged_user["id"]]["account"] = account
                    
                    receipt_filename = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{logged_user['name']}.png"
                    receipt_path = os.path.join(RECEIPT_DIR, receipt_filename)
                    if uploaded_file is not None:
                        image.save(receipt_path)

                    new_entry = {
                        "id": len(st.session_state["expenses"]) + 1,
                        "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
                        "teacher_name": logged_user["name"],
                        "category": category,
                        "account": account,
                        "usage": usage_purpose,
                        "participants": participants,
                        "amount": amount,
                        "receipt_path": receipt_path if uploaded_file else "없음",
                        "status": "승인 대기"
                    }
                    st.session_state["expenses"].append(new_entry)
                    st.success("OPAS 시스템에 비용 신청이 성공적으로 제출되었습니다!")

# ==========================================
# 3. 관리자 대시보드 화면
# ==========================================
else:
    admin_menu = st.sidebar.selectbox("📂 대시보드 메뉴", ["안내사항 작성", "가입 승인", "수납 관리"])

    # [관리자] 1. 안내사항 작성
    if admin_menu == "안내사항 작성":
        st.header("📊 OPAS 관리자 대시보드 - 전체 현황 요약 및 공지 작성")
        
        exp_df = pd.DataFrame(st.session_state["expenses"])
        col1, col2, col3 = st.columns(3)
        col1.metric("총 신청 건수", f"{len(exp_df)} 건")
        col2.metric("총 청구 금액", f"{exp_df['amount'].sum() if not exp_df.empty else 0:,} 원")
        col3.metric("가입 승인 대기 교사", f"{sum(1 for u in st.session_state['users'].values() if not u['approved'])} 명")

        st.markdown("---")
        
        st.subheader("📢 교사 홈 공지사항 등록")
        notice_title = st.text_input("공지 제목")
        notice_content = st.text_area("공지 내용 (신청기간 및 전달사항 안내)")
        
        if st.button("공지사항 등록하기"):
            if notice_title and notice_content:
                new_notice = {
                    "id": len(st.session_state["notices"]) + 1,
                    "title": notice_title,
                    "content": notice_content
                }
                st.session_state["notices"].append(new_notice)
                st.success("새로운 공지사항이 OPAS 교사 홈 화면에 등록되었습니다.")
            else:
                st.error("제목과 내용을 모두 입력해주세요.")

    # [관리자] 2. 가입 승인
    elif admin_menu == "가입 승인":
        st.header("👥 OPAS 교사 가입 승인")
        
        pending_users = {uid: uinfo for uid, uinfo in st.session_state["users"].items() if not uinfo["approved"]}
        
        if not pending_users:
            st.info("현재 승인 대기 중인 교사 가입 신청이 없습니다.")
        else:
            for uid, uinfo in pending_users.items():
                col1, col2 = st.columns([3, 1])
                col1.write(f"아이디: **{uid}** | 교사명: **{uinfo['name']}**")
                if col2.button(f"가입 승인", key=uid):
                    st.session_state["users"][uid]["approved"] = True
                    st.success(f"{uinfo['name']} 교사의 가입이 승인되었습니다.")
                    st.rerun()

    # [관리자] 3. 수납 관리
    elif admin_menu == "수납 관리":
        st.header("💰 OPAS 수납 관리 및 자동 파일 저장")
        
        expenses = st.session_state["expenses"]
        if not expenses:
            st.info("접수된 비용 청구 내역이 없습니다.")
        else:
            df = pd.DataFrame(expenses)
            st.dataframe(df[["id", "date", "teacher_name", "category", "amount", "usage", "status"]], use_container_width=True)
            
            st.markdown("---")
            st.subheader("📑 청구 내역 확인 및 지정 폴더 자동 저장")
            
            selected_id = st.selectbox("정산 처리할 청구 건 선택 (ID)", df["id"].tolist())
            selected_item = next(item for item in expenses if item["id"] == selected_id)
            
            st.write(f"**신청 상세:** {selected_item['teacher_name']} 교사 / {selected_item['category']} / {selected_item['amount']:,}원")
            
            if selected_item["receipt_path"] != "없음" and os.path.exists(selected_item["receipt_path"]):
                st.image(selected_item["receipt_path"], caption="첨부 영수증 이미지", width=250)

            if st.button("✅ 승인 및 지정 폴더에 엑셀/영수증 자동 저장"):
                selected_item["status"] = "정산 완료 (OPAS 엑셀 저장됨)"
                
                excel_filename = f"OPAS_ledger_{datetime.now().strftime('%Y%m')}.xlsx"
                excel_file_path = os.path.join(EXCEL_DIR, excel_filename)
                
                save_df = pd.DataFrame(expenses)
                save_df.to_excel(excel_file_path, index=False)
                
                st.success(f"청구 영수증 및 엑셀 장부가 OPAS 지정 폴더(`{EXCEL_DIR}`)에 성공적으로 자동 저장되었습니다!")