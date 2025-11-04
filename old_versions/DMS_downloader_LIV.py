import win32com.client
import time
import os
import pandas as pd

def wait_until_element_exists(session, element_id, timeout=10):
    """SAP 화면 요소 로딩 대기"""
    for _ in range(timeout * 2):
        try:
            session.findById(element_id)
            return True
        except:
            time.sleep(0.5)
    return False

def load_belnr_from_excel(file_path, sheet_name="첫번째시트", belnr_column="B"):
    """
    엑셀 파일에서 매입 전표번호(BELNR)를 추출합니다.
    Args:
        file_path (str): 엑셀 파일 경로
        sheet_name (str): 시트명 (기본값: "첫번째시트")
        belnr_column (str): 전표번호 열 (기본값: "B")
    Returns:
        list: 전표번호 리스트
    """
    try:
        print(f"📄 엑셀 파일 읽는 중: {file_path}")
        if sheet_name == "첫번째시트":
            excel_file = pd.ExcelFile(file_path)
            first_sheet = excel_file.sheet_names[0]
            print(f"📋 첫 번째 시트 사용: {first_sheet}")
            df = pd.read_excel(file_path, sheet_name=first_sheet)
        else:
            df = pd.read_excel(file_path, sheet_name=sheet_name)
        def column_to_index(column_str):
            column_str = column_str.upper()
            result = 0
            for char in column_str:
                result = result * 26 + (ord(char) - ord('A') + 1)
            return result - 1
        belnr_col = column_to_index(belnr_column)
        belnr_list = []
        for idx, row in df.iterrows():
            belnr = str(row.iloc[belnr_col]).strip()
            if belnr == 'nan' or belnr == '':
                continue
            belnr_list.append(belnr)
        print(f"✅ 전표번호 추출 완료: {len(belnr_list)}개")
        return belnr_list
    except Exception as e:
        print(f"❌ 엑셀 파일 읽기 실패: {e}")
        return []

def load_belnr_from_excel_liv(file_path, sheet_name, belnr_column, desc_column, exclude_list, enable_exclude_filter=True):
    """
    LIV 엑셀에서 전표번호 추출 및 제외로직 적용
    :param file_path: 엑셀 파일 경로
    :param sheet_name: 시트명
    :param belnr_column: 전표번호 열 (예: 'G')
    :param desc_column: 제외로직 적용 열 (예: 'R')
    :param exclude_list: 제외할 TC_DESC 리스트
    :param enable_exclude_filter: 제외로직 적용 여부
    :return: 필터링된 전표번호 리스트
    """
    try:
        print(f"📄 LIV 엑셀 파일 읽는 중: {file_path}")
        
        # 첫 번째 시트 자동 선택
        if sheet_name == "첫번째시트":
            # 엑셀 파일의 모든 시트명 가져오기
            excel_file = pd.ExcelFile(file_path)
            first_sheet = excel_file.sheet_names[0]
            print(f"📋 첫 번째 시트 사용: {first_sheet}")
            df = pd.read_excel(file_path, sheet_name=first_sheet)
        else:
            df = pd.read_excel(file_path, sheet_name=sheet_name)
            
        def column_to_index(column_str):
            column_str = column_str.upper()
            result = 0
            for char in column_str:
                result = result * 26 + (ord(char) - ord('A') + 1)
            return result - 1
        belnr_col = column_to_index(belnr_column)
        desc_col = column_to_index(desc_column)
        filtered_belnr = []
        excluded_count = 0
        for idx, row in df.iterrows():
            belnr = str(row.iloc[belnr_col]).strip()
            desc = str(row.iloc[desc_col]).strip()
            # 전표번호가 비어있으면 제외
            if belnr == 'nan' or belnr == '':
                continue
            # 제외로직: R열이 공란이거나, 제외대상에 포함되면 제외
            if enable_exclude_filter:
                if desc == '' or any(ex in desc for ex in exclude_list):
                    excluded_count += 1
                    continue
            filtered_belnr.append(belnr)
        print(f"✅ LIV 전표번호 추출 완료: 총 {len(df)}개 중 {len(filtered_belnr)}개 선택, {excluded_count}개 제외")
        return filtered_belnr
    except Exception as e:
        print(f"❌ LIV 엑셀 파일 읽기 실패: {e}")
        return []

def download_sap_attachments_batch_liv(belnr_list, save_dir, log_path, progress_callback=None, stop_flag=None):
    """
    SAP에서 매입 전표별 첨부파일을 다운로드합니다.
    VBS 스크립트를 참고하여 실제 SAP 화면 구조에 맞게 구현
    Args:
        belnr_list (list): 매입 전표번호 리스트
        save_dir (str): 저장 경로
        log_path (str): 로그 파일 경로
        progress_callback (callable): 진행률 콜백 (completed, total, current_belnr)
        stop_flag (object): 정지 플래그 (stop_flag.value로 체크)
    """
    SapGuiAuto = win32com.client.GetObject("SAPGUI")
    application = SapGuiAuto.GetScriptingEngine
    connection = application.Children(0)

    log_lines = []
    result_summary = []
    total_count = len(belnr_list)
    completed_count = 0

    for belnr in belnr_list:
        # 정지 요청 체크
        if stop_flag and hasattr(stop_flag, 'value') and stop_flag.value:
            log_lines.append(f"[{belnr}] ⏹ 다운로드 중단 요청됨")
            break
        try:
            base_session = connection.Children(0)
            base_session.CreateSession()
            time.sleep(1)
            session = connection.Children(connection.Children.Count - 1)

            session.findById("wnd[0]").maximize()
            session.findById("wnd[0]/tbar[0]/okcd").text = "zmmr0820"
            session.findById("wnd[0]").sendVKey(0)

            if not wait_until_element_exists(session, "wnd[0]/usr/txtS_BELNR-LOW"):
                log_lines.append(f"[{belnr}] ❌ zmmr0820 로딩 실패")
                result_summary.append(f"{belnr}\tX")
                session.findById("wnd[0]").Close()
                continue

            # VBS 참고: 전표번호 입력 및 실행
            session.findById("wnd[0]/usr/txtS_BELNR-LOW").text = belnr
            session.findById("wnd[0]/usr/ctxtS_BUDAT-LOW").text = ""
            session.findById("wnd[0]/usr/txtS_BELNR-LOW").setFocus()
            session.findById("wnd[0]/usr/txtS_BELNR-LOW").caretPosition = len(belnr)
            session.findById("wnd[0]/tbar[1]/btn[8]").press()

            # VBS 참고: 현재 셀 클릭
            try:
                session.findById("wnd[0]/shellcont/shell").clickCurrentCell()
                time.sleep(1)
            except:
                log_lines.append(f"[{belnr}] ⚠ 전표 결과 없음")
                result_summary.append(f"{belnr}\tX")
                session.findById("wnd[0]").Close()
                continue

            # VBS 참고: 첨부파일 트리에서 모든 노드 처리
            try:
                tree_path = "wnd[0]/usr/tabsTAB_MAIN/tabpTSMAIN/ssubSCR_MAIN:SAPLCV110:0102/cntlCTL_FILES1/shellcont/shell/shellcont[1]/shell"
                tree = session.findById(tree_path)
                
                # 모든 노드 키 가져오기 (DMS_downloader 구조 참고)
                node_keys = list(tree.GetAllNodeKeys())
                log_lines.append(f"[{belnr}] 📎 첨부파일 개수: {len(node_keys)}")
                
                if not node_keys:
                    log_lines.append(f"[{belnr}] ⚠ 첨부파일 없음")
                    result_summary.append(f"{belnr}\tX")
                    session.findById("wnd[0]").Close()
                    continue
                
                # 각 첨부파일을 개별적으로 다운로드 (DMS_downloader 구조 참고)
                for i, node_id in enumerate(node_keys):
                    try:
                        # 노드 선택
                        tree.selectNode(node_id)
                        time.sleep(0.5)
                        
                        # VBS 참고: F7 키 (sendVKey 19) - 첨부파일 다운로드 메뉴
                        session.findById("wnd[0]").sendVKey(19)
                        time.sleep(1)
                        
                        # VBS 참고: 파일 경로 입력
                        file_path_control = session.findById("wnd[1]/usr/ctxtDRAW-FILEP")
                        
                        # 원래 파일명 추출 (DMS_downloader 구조 참고)
                        full_sap_path = file_path_control.text.strip()
                        original_file_name = os.path.basename(full_sap_path)
                        
                        # 파일명 생성 (전표번호_기존파일명 형태)
                        new_file_name = f"{belnr}_{original_file_name}"
                        full_save_path = os.path.join(save_dir, new_file_name)
                        
                        # 기존 파일 삭제
                        if os.path.exists(full_save_path):
                            try:
                                os.remove(full_save_path)
                                print(f"[기존 파일 삭제] {full_save_path}")
                            except Exception as e:
                                print(f"[경고] 기존 파일 삭제 실패: {e}")
                        
                        # VBS 참고: 파일 경로 입력 및 저장
                        file_path_control.text = full_save_path
                        file_path_control.setFocus()
                        file_path_control.caretPosition = len(full_save_path)
                        session.findById("wnd[1]/tbar[0]/btn[0]").press()
                        
                        log_lines.append(f"[{belnr}] ✅ 저장 완료: {new_file_name}")
                        
                    except Exception as e:
                        log_lines.append(f"[{belnr}] ❌ 첨부파일 다운로드 실패 (node {i+1}): {e}")
                
                # 전표 처리 완료 후 성공 표시
                result_summary.append(f"{belnr}\t○")
                
            except Exception as e:
                log_lines.append(f"[{belnr}] ❌ 첨부파일 다운로드 실패: {e}")
                result_summary.append(f"{belnr}\tX")
            
            # DMS_downloader와 동일하게 창 닫기
            try:
                session.findById("wnd[0]").Close()
            except:
                pass
                
        except Exception as e:
            log_lines.append(f"[{belnr}] ❌ 전표 처리 실패: {e}")
            result_summary.append(f"{belnr}\tX")
            
        completed_count += 1
        if progress_callback:
            try:
                progress_callback(completed_count, total_count, belnr)
            except Exception as e:
                print(f"⚠️ 진행률 업데이트 실패: {e}")
        continue
        
    # 로그 파일 저장
    with open(log_path, "w", encoding="utf-8") as f:
        f.write("\n".join(log_lines))
    print(f"\n📄 로그 저장 완료: {log_path}")
    
    # 결과 요약 저장
    summary_log_path = log_path.replace(".txt", "_summary.txt")
    with open(summary_log_path, "w", encoding="utf-8") as f:
        f.write("전표번호\t증빙다운로드여부\n")
        f.write("=" * 30 + "\n")
        for result in result_summary:
            f.write(result + "\n")
    print(f"📊 결과 요약 저장 완료: {summary_log_path}")

if __name__ == "__main__":
    # 예시 실행 (테스트용)
    excel_path = "매입전표목록.xlsx"
    save_path = "C:/temp/liv_attachments"
    log_file = os.path.join(save_path, "dms_liv_download_log.txt")
    belnr_list = load_belnr_from_excel(excel_path)
    if belnr_list:
        download_sap_attachments_batch_liv(belnr_list, save_path, log_file)
    else:
        print("❌ 다운로드할 전표번호가 없습니다.") 