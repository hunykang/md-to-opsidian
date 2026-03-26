import streamlit as st
import os
import datetime
import time
import re
from markitdown import MarkItDown

st.set_page_config(page_title="옵시디언 PARA 지식관계도 (고급 분류형)", page_icon="🕸️")

st.title("🕸️ 옵시디언 지식관계도 추출기 (초고급 확장 버전)")
st.write("요청해주신 **구형 파일(ppt, xls) 포용** 및 **SAP 모듈별(FI, CO 등) / 영업자료(제안서 등) 상세 분류 기능**을 완벽하게 탑재한 3.0 궁극의 버전입니다! 🚀")

# --- 폴더 선택 세션 변수 ---
if "vault_dir" not in st.session_state:
    st.session_state.vault_dir = r"C:\Users\강헌규it1406\OneDrive - GS ITM 365\문서\Obsidian Vault\ZLAB"
if "target_dir" not in st.session_state:
    st.session_state.target_dir = ""

def open_folder_dialog(session_key):
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk()
    root.withdraw()
    root.wm_attributes('-topmost', 1) 
    folder = filedialog.askdirectory(master=root, title="폴더를 선택해주세요")
    root.destroy()
    if folder:
        st.session_state[session_key] = folder.replace('/', '\\')
        st.rerun()

# 1. 중앙 보관소 설정
st.markdown("### 🏛️ 1단계: '중앙 보관소(Vault)' 위치 설정 (고정)")
col1, col2 = st.columns([5, 1])
with col1:
    vault_dir = st.text_input("중앙 보관소 주소", value=st.session_state.vault_dir, label_visibility="collapsed")
    st.session_state.vault_dir = vault_dir
with col2:
    if st.button("📁 폴더 선택", key="btn1"):
        open_folder_dialog("vault_dir")

# 2. 추가할 폴더 설정
st.markdown("### 📂 2단계: 새로 스캔할 '새 타겟 폴더' 위치")
col3, col4 = st.columns([5, 1])
with col3:
    target_dir = st.text_input("추가로 분석할 문서들이 모여있는 폴더 주소", value=st.session_state.target_dir, label_visibility="collapsed")
    st.session_state.target_dir = target_dir
with col4:
    if st.button("📁 폴더 선택", key="btn2"):
        open_folder_dialog("target_dir")


def assign_para_and_category(file_name, extracted_text):
    search_pool_lower = (file_name + " " + extracted_text).lower()
    # 대문자 구분이 중요한 모듈명(FI, CO 등) 검색을 위한 대문자 풀 (앞뒤에 띄어쓰기를 넣어 단어 경계 인식 향상)
    search_pool_upper = (" " + file_name + " " + extracted_text + " ").upper()
    
    # 0. 문서 종류 1순위 분류 (영업 / 제안 / 세미나 자료 등)
    if any(kw in search_pool_lower for kw in ['제안서', '제언서', '영업자료', '솔루션 소개서', '솔루션소개서', '세미나', 'seminar']):
        return ("03_Resources", "Resource_영업_및_제안자료")
        
    # 1. SAP 모듈 상세 분류 (FI, CO, SD, MM, PP, TR)
    # SAP 단어가 있거나, 명확하게 대문자로 모듈명이 잡힐 경우
    sap_modules = ['FI', 'CO', 'SD', 'MM', 'PP', 'TR']
    
    # 정규식으로 특수문자나 공백 단위로 쪼개진 영단어가 존재하는지 검사 (예: "SAP FI모듈" -> "FI" 검출)
    found_sap_module = "기타"
    is_sap_related = 'sap' in search_pool_lower
    
    for mod in sap_modules:
        # 단어의 경계([^A-Z])를 활용해 거짓 탐지(예: O'FFI'CE 와 같은 단어에서 FI가 잡히는 것) 방지
        if re.search(r'[^A-Z]' + mod + r'[^A-Z]', search_pool_upper):
            found_sap_module = mod
            is_sap_related = True
            break
            
    if is_sap_related:
        return ("02_Areas", f"Area_SAP_{found_sap_module}모듈")
        
    # 2. BTP 분야
    elif 'btp' in search_pool_lower:
        return ("02_Areas", "Area_BTP_특화기술")
        
    # 3. Projects (활성화된 프로젝트)
    elif any(kw in search_pool_lower for kw in ['프로젝트', 'project', 'devcon', 'task', '일정', 'wbs']):
        return ("01_Projects", "Project_현재진행형")
        
    # 4. 일반 기술 자료
    elif any(kw in search_pool_lower for kw in ['기획', '설계', '가이드', '매뉴얼', '참고', '아키텍처', '구조도', 'guide']):
        return ("03_Resources", "Resource_일반기술자료")
        
    # 5. Archives (보관소)
    elif any(kw in search_pool_lower for kw in ['완료', '종료', '백업', 'old', 'archive', '과거']):
        return ("04_Archives", "Archive_완료된문서")
        
    # 6. Inbox (분류 불가)
    else:
        return ("99_Inbox", "Inbox_기타미분류")


if st.button("🚀 초고급 관계도 자동 생성하기 (진행률 표시)"):
    if not target_dir or not os.path.isdir(target_dir):
        st.error("입력하신 주소에 해당하는 폴더를 찾을 수 없습니다. 경로를 다시 확인해주세요!")
    else:
        st.info("🔎 1단계: 변환 대상 모든 파일을 세어보는 중입니다...")
        
        if not os.path.exists(vault_dir):
            os.makedirs(vault_dir)
            
        # 구형 포맷도 모두 허용하여 파일명만이라도 추출 지도로 연결! (txt만 제외)
        allowed_exts = ['.pptx', '.ppt', '.xlsx', '.xls', '.pdf', '.docx', '.doc']
        # 본문 내용 추출이 가능한 '신형 포맷' 리스트
        modern_exts = ['.pptx', '.xlsx', '.pdf', '.docx']
        
        all_target_files = []
        for root, dirs, files in os.walk(target_dir):
            if vault_dir in root:
                continue
            for file in files:
                ext = os.path.splitext(file)[1].lower()
                if ext in allowed_exts:
                    all_target_files.append((root, file, ext, os.path.join(root, file)))
                    
        total_files = len(all_target_files)
        
        if total_files == 0:
            st.warning("선택한 폴더에 변환할 문서가 단 하나도 없습니다!")
        else:
            st.success(f"🎯 총 **{total_files}개**의 변환 대상 문서를 찾아내었습니다. 추출을 시작합니다!")
            
            progress_bar = st.progress(0)
            status_text = st.empty()
            eta_text = st.empty()
            
            md_converter = MarkItDown()
            
            categorized_files = {
                "01_Projects": {}, "02_Areas": {}, "03_Resources": {}, "04_Archives": {}, "99_Inbox": {}
            }
            
            total_created = 0
            start_time = time.time()
            
            for idx, (root, file, ext, full_path) in enumerate(all_target_files):
                base_name = os.path.splitext(file)[0]
                ext_tag = ext.replace('.', '').upper()
                
                status_text.text(f"진행 중 [{idx + 1}/{total_files}]: 📄 {file} (가볍게 스캔 중...)")
                
                extracted_text = ""
                # 신형 포맷인 경우에만 MarkItDown 로 내용 추출 시도 (구형 포맷으로 인한 Crash 완전 차단)
                if ext in modern_exts:
                    try:
                        md_result = md_converter.convert(full_path)
                        raw_text = md_result.text_content
                        if raw_text is None:
                            extracted_text = "텍스트를 포함하고 있지 않은 형태이거나 빈 문서입니다."
                        else:
                            if len(raw_text) > 1500:
                                extracted_text = raw_text[:1500] + "\n\n... (가볍고 빠른 검색을 위해 이후 텍스트는 추출 생략됨)"
                            else:
                                extracted_text = raw_text
                    except BaseException as e:
                        # 에러 발생 시 프로그램 스킵(continue)이 아니라, 추출만 실패 처리하고 에러 노드로 일단 그래프에는 올려둠!
                        extracted_text = f"🚨 예기치 못한 추출 실패 (파일명으로만 분류 평가됨. 에러: {str(e)})"
                else:
                    extracted_text = "💡 구형 문서 호환 모드: 본문 텍스트 추출이 구조적으로 불가능한 포맷이므로 파일 이름(명)의 키워드만 사용하여 거미줄망에 연결됩니다."
                    
                # 앞쪽 텍스트 내용 + 파일명을 섞어서 고도의 PARA 분류 진행
                para, category = assign_para_and_category(file_name=file, extracted_text=extracted_text)
                
                if category not in categorized_files[para]:
                    categorized_files[para][category] = []
                    
                categorized_files[para][category].append({
                    "name": file,
                    "base_name": base_name,
                    "path": full_path,
                    "ext_tag": ext_tag,
                    "content": extracted_text 
                })
                total_created += 1

                progress_ratio = (idx + 1) / total_files
                progress_bar.progress(progress_ratio)
                
                elapsed_time = time.time() - start_time
                avg_time_per_file = elapsed_time / (idx + 1)
                remaining_files = total_files - (idx + 1)
                eta_seconds = remaining_files * avg_time_per_file
                eta_mins = int(eta_seconds // 60)
                eta_secs = int(eta_seconds % 60)
                
                eta_text.markdown(f"**⏰ 예상 남은 시간:** 약 {eta_mins}분 {eta_secs}초 (전체 예상 속도 조절 중)")
                
            status_text.text(f"✅ 스캔 100% 완료! 이제 새롭게 도입된 상세 지식 관계도를 예쁘게 엮고 있습니다...")
            eta_text.empty()
            
            # --- 마크다운 파일 물리적 저장 영역 ---
            now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            folder_basename = os.path.basename(target_dir)
            
            for para, categories in categorized_files.items():
                if not categories: continue
                para_moc_text = f"\n\n## 🔄 최신 스캔 일시: {now_str} (출처: `{folder_basename}`)\n"
                
                for category, items in categories.items():
                    category_moc_text = f"\n\n## 🔄 최신 스캔 일시: {now_str} (출처: `{folder_basename}`)\n"
                    for item in items:
                        para_folder_path = os.path.join(vault_dir, para, category)
                        if not os.path.exists(para_folder_path):
                            os.makedirs(para_folder_path)
                            
                        md_filename = f"[{item['ext_tag']}] {item['base_name']}.md"
                        md_path = os.path.join(para_folder_path, md_filename)
                        
                        md_text = f"---\npara: {para}\ncategory: {category}\ntype: 옵시디언_경량노드\nextension: {item['ext_tag']}\n---\n\n"
                        md_text += f"# {item['base_name']}\n\n"
                        md_text += f"**📂 상위 분류:** [[{para}_MOC]], [[{category}_MOC]]\n"
                        md_text += f"**📍 원본 위치:** `{item['path']}`\n\n"
                        md_text += "---\n\n"
                        md_text += "### 💡 문서 주요 핵심 텍스트 프리뷰 (경량 추출)\n"
                        md_text += f"{item['content']}\n"
                        
                        with open(md_path, 'w', encoding='utf-8') as f:
                            f.write(md_text)
                            
                        category_moc_text += f"- [[{os.path.splitext(md_filename)[0]}]]\n"
                        
                    cat_moc_path = os.path.join(vault_dir, f"{category}_MOC.md")
                    if not os.path.exists(cat_moc_path):
                        with open(cat_moc_path, 'w', encoding='utf-8') as f:
                            f.write(f"# 🗃️ {category} 맵(MOC)\n이 문서는 주요 핵심 키워드({category})를 포함한 문서들의 정거장입니다.\n**상위 연결:** [[{para}_MOC]]\n---\n")
                    with open(cat_moc_path, 'a', encoding='utf-8') as f:
                        f.write(category_moc_text)
                        
                    para_moc_text += f"- [[{category}_MOC]]\n"

                para_moc_path = os.path.join(vault_dir, f"{para}_MOC.md")
                if not os.path.exists(para_moc_path):
                    with open(para_moc_path, 'w', encoding='utf-8') as f:
                        f.write(f"# 📦 {para} 대분류 맵(MOC)\n**상위 연결:** [[00_중앙관계도_INDEX]]\n---\n")
                with open(para_moc_path, 'a', encoding='utf-8') as f:
                    with open(para_moc_path, 'r', encoding='utf-8') as check_f:
                        existing = check_f.read()
                    lines = para_moc_text.strip().split('\n')
                    header = "\n\n" + lines[0] + "\n"
                    links = []
                    for line in lines[1:]:
                        if line.startswith("- [[") and line not in existing:
                            links.append(line)
                    if links:
                        f.write(header + "\n".join(links) + "\n")
            
            index_path = os.path.join(vault_dir, "00_중앙관계도_INDEX.md")
            index_content = "# 🌌 옵시디언 통합 PARA 분류 그래프 (최종 진화형)\n\n"
            index_content += "여러분은 이 세상의 중심에 서 있습니다. 모든 정보는 아래의 **4대 줄기(PARA)**와 **임시보관함(Inbox)**으로 흘러 들어갑니다.\n\n---\n\n"
            index_content += "### 🏢 01. Projects (현재 몰입하는 프로젝트, WBS 단어 발견시)\n- [[01_Projects_MOC]]\n\n"
            index_content += "### 🪐 02. Areas (장기적 핵심 분야 - SAP 모듈별 완벽 분리, BTP 특화)\n- [[02_Areas_MOC]]\n\n"
            index_content += "### 📚 03. Resources (나만의 관심사, 매뉴얼, 영업 제안서, 세미나 자료 등)\n- [[03_Resources_MOC]]\n\n"
            index_content += "### 🧊 04. Archives (보관소, 과거, 백업 문서)\n- [[04_Archives_MOC]]\n\n"
            index_content += "--- \n### 📥 99. Inbox (아직 명확한 카테고리를 찾지 못한 문서들)\n- [[99_Inbox_MOC]]\n\n"
            
            with open(index_path, 'w', encoding='utf-8') as f:
                f.write(index_content)
                
            st.success(f"🎉 SAP 모듈과 제안서 분리까지 완벽하게 스캔 종료! 총 **{total_created}개** 문서가 번개처럼 옵시디언 안으로 들어갔습니다!")
            
            st.balloons()
