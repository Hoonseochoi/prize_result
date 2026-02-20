import os
import glob
import time
import win32com.client as win32

def main():
    # 1. 파일 및 폴더 경로 설정 (A안: output 폴더 하위에 대리점명 폴더로 생성)
    base_dir = r"C:\Users\chlgn\OneDrive\Desktop\pritze result"
    branch_list_path = os.path.join(base_dir, "0_center.xlsx")
    data_dir = os.path.join(base_dir, "data")
    output_dir = os.path.join(base_dir, "output")
    
    # 결과물 최상위 폴더가 없으면 생성
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    print(f"작업을 시작합니다...")
    print(f"리스트 파일: {branch_list_path}")
    print(f"데이터 폴더: {data_dir}")
    print(f"결과물 폴더: {output_dir}")

    # Excel 애플리케이션 실행
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False        # 백그라운드에서 실행
    excel.DisplayAlerts = False  # 경고 메시지 무시
    excel.ScreenUpdating = False # 화면 보호 무시 (속도 향상)

    try:
        # 2. 대리점 리스트 딕셔너리에 로드
        print(f"\n[1/3] 대리점 목록을 불러옵니다...")
        wb_list = excel.Workbooks.Open(branch_list_path)
        ws_list = wb_list.Sheets(1)
        
        dict_branches = {}
        row = 2
        while True:
            branch_code = ws_list.Cells(row, 1).Value
            if not branch_code:  # 빈 셀이면 종료
                break
            
            # 숫자형(Float)으로 읽히는 경우를 대비해 문자열로 변환하고 소수점 제거
            if isinstance(branch_code, float):
                branch_code = str(int(branch_code))
            else:
                branch_code = str(branch_code).strip()
                
            branch_name = ws_list.Cells(row, 2).Value
            dict_branches[branch_code] = str(branch_name).strip() if branch_name else ""
            row += 1
            
        wb_list.Close(False)
        print(f"총 {len(dict_branches)}개의 대리점을 찾았습니다.")

        # 3. 작업 대상 파일 순회
        # .xlsx 와 .xlsb 확장자를 모두 찾기
        target_files = []
        target_files.extend(glob.glob(os.path.join(data_dir, "*.xlsx")))
        target_files.extend(glob.glob(os.path.join(data_dir, "*.xlsb")))
        
        print(f"\n[2/3] 총 {len(target_files)}개의 데이터 파일을 처리합니다.")

        # 원본 파일 순회
        for file_idx, target_path in enumerate(target_files, 1):
            original_filename = os.path.basename(target_path)
            # 확장자를 제외한 순수 파일명 추출
            name_only, _ = os.path.splitext(original_filename)
            print(f"[{file_idx}/{len(target_files)}] '{original_filename}' 처리 중...")

            target_path_abs = os.path.abspath(target_path)
            target_wb = excel.Workbooks.Open(target_path_abs)

            # 대리점별로 데이터 분할
            for branch_idx, (branch_code, branch_name) in enumerate(dict_branches.items(), 1):
                # 대리점 고유 폴더 생성
                branch_folder = os.path.join(output_dir, branch_name)
                if not os.path.exists(branch_folder):
                    os.makedirs(branch_folder)

                # 새로운 파일명은 xlsx로 통일
                new_filename = f"{name_only}@{branch_name}.xlsx"
                new_filepath = os.path.join(branch_folder, new_filename)

                # 새 워크북 생성
                new_wb = excel.Workbooks.Add()
                
                # 빈 워크북에는 기본적으로 'Sheet1'이 하나 존재하므로 이를 참조
                default_sheet = new_wb.Sheets(1)

                data_found_in_any_sheet = False

                for ws_idx in range(1, target_wb.Sheets.Count + 1):
                    ws = target_wb.Sheets(ws_idx)
                    
                    # A열의 마지막 데이터가 있는 행 찾기
                    last_row = ws.Cells(ws.Rows.Count, "A").End(-4162).Row  # -4162는 xlUp에 해당

                    # 데이터가 10행 이하라면 필터링 할 데이터가 없으므로 헤더만 존재한다고 판단
                    if last_row <= 10:
                         continue
                         
                    # 1~10행 헤더를 복사하기 위해 새 시트 추가 (기본 시트는 맨 마지막에 삭제)
                    new_ws = new_wb.Sheets.Add(After=new_wb.Sheets(new_wb.Sheets.Count))
                    new_ws.Name = ws.Name
                    
                    # 1. 1~10행 복사 (서식 포함)
                    ws.Rows("1:10").Copy(new_ws.Rows("1:10"))

                    # 열 너비 맞추기 (선택 사항 - VBA에는 없었지만 유용함)
                    for col in range(1, ws.UsedRange.Columns.Count + 1):
                        new_ws.Columns(col).ColumnWidth = ws.Columns(col).ColumnWidth
                    
                    # 2. 10행을 기준으로 AutoFilter 설정
                    # A열이 필터 기준이며, branch_code와 일치하는 것만 필터링
                    # Field 1은 범위 내 첫 번째 열(A열)을 의미
                    try:
                         # 기존 필터 해제
                         if ws.AutoFilterMode:
                             ws.AutoFilterMode = False
                             
                         # A10부터 마지막 데이터가 있는 열까지 필터 범위 설정 (10행이 헤더 역할)
                         last_col = ws.UsedRange.Columns.Count
                         filter_range = ws.Range(ws.Cells(10, 1), ws.Cells(last_row, last_col))
                         
                         # 필터 적용 (파이썬에서 win32com으로 문자열 기준 필터링)
                         # Criteria1 = 텍스트 일치
                         filter_range.AutoFilter(Field=1, Criteria1=f"={branch_code}")
                         
                         # 3. 필터링된 보이는 셀(Visible Cells)만 복사 (11행 이후부터 복사)
                         # SpecialCells(12)는 xlCellTypeVisible을 의미
                         # 데이터 행(11행부터)만 필터 범위로 잡아서 보이는 것만 복사
                         data_range = ws.Range(ws.Cells(11, 1), ws.Cells(last_row, last_col))
                         
                         # 빈 데이터(헤더만 남은 경우) 에러 방지를 위해 에러 캡처
                         visible_data = data_range.SpecialCells(12)
                         if visible_data:
                             # 새 시트의 11행 A열부터 붙여넣기
                             visible_data.Copy(new_ws.Cells(11, 1))
                             data_found_in_any_sheet = True
                             
                    except Exception as e:
                         # 보이는 셀이 없거나 필터 에러가 발생하면 무시 (해당 대리점 데이터가 없는 시트)
                         pass
                    
                    finally:
                         # 다음 시트 또는 다른 대리점 검색을 위해 필터 해제
                         if ws.AutoFilterMode:
                             ws.AutoFilterMode = False

                # 기본 시트('Sheet1' 등)와 아무 데이터도 복사되지 않은 시트 처리 정리
                # 모든 시트에 데이터가 없더라도 일단 폼은 놔둘지(기존 로직: 폼복사는 했음), 아니면 닫을지.
                # 사용자 요구사항은 모든 시트 필터링. 데이터가 한 줄이라도 복사된 새 시트들이 있다면 default sheet는 불필요하므로 삭제.
                if new_wb.Sheets.Count > 1:
                    # 경고 창이 안 뜨도록 되어있으므로 바로 삭제
                    default_sheet.Delete()
                
                # 새 워크북 저장 (xlsx 형식: FileFormat 51은 xlOpenXMLWorkbook 형식)
                new_wb.SaveAs(new_filepath, FileFormat=51)
                new_wb.Close(False)
                del new_wb
                
            # 타겟 워크북 닫기
            target_wb.Close(False)
            del target_wb

    except Exception as e:
        import traceback
        print(f"\n[오류 발생] 작업을 중단합니다. error.txt를 확인하세요: {e}")
        with open("error.txt", "w", encoding="utf-8") as f:
            f.write(f"Exception: {e}\n")
            f.write(traceback.format_exc())
        
    finally:
        # Excel 종료
        if excel:
            excel.ScreenUpdating = True
            excel.DisplayAlerts = True
            excel.Quit()
        print(f"\n[3/3] 모든 작업이 완료되었습니다.")
        
if __name__ == "__main__":
    start_time = time.time()
    main()
    print(f"소요 시간: {time.time() - start_time:.2f}초")
