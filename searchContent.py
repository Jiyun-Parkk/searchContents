import fitz  # PyMuPDF
import re
import pandas as pd
import os
from tkinter import filedialog, messagebox, Tk

def process_single_pdf(df, pdf_path, layout_type, search_start_depth, pdf_start_index):
    """단일 PDF와 데이터프레임을 매핑하는 핵심 로직"""
    page_col = df.columns[-1]
    df[page_col] = df[page_col].fillna("").astype(object) 
    
    targets = []
    for idx, row in df.iterrows():
        depth = -1
        title = ""
        for c_idx, col_name in enumerate(df.columns[:-1]):
            val = str(row[col_name]).strip()
            if val and val.lower() != 'nan':
                depth = c_idx + 1
                title = val
                break
        
        if depth != -1:
            page_val = str(row[page_col]).strip()
            if page_val.replace('.', '', 1).isdigit():
                page_val = str(int(float(page_val)))
                
            targets.append({
                'index': idx, 'depth': depth, 'title': title,
                'norm': re.sub(r'\s+', '', title), 'page_val': page_val,
                'actual_page': None, 'label': page_val
            })

    doc = fitz.open(pdf_path)
    pdf_sections = []

    for page_num in range(pdf_start_index, len(doc)):
        page = doc[page_num]
        w, h = page.rect.width, page.rect.height
        regions = []
        if layout_type == "spread":
            regions.append({"header": fitz.Rect(0, 0, w/2, h*0.3), "footer": fitz.Rect(0, h*0.7, w/2, h)})
            regions.append({"header": fitz.Rect(w/2, 0, w, h*0.3), "footer": fitz.Rect(w/2, h*0.7, w, h)})
        else:
            regions.append({"header": fitz.Rect(0, 0, w, h*0.3), "footer": fitz.Rect(0, h*0.7, w, h)})

        for r in regions:
            norm_header = re.sub(r'\s+', '', page.get_text("text", clip=r["header"]))
            footer_text = page.get_text("text", clip=r["footer"])
            label_match = re.search(r'[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩIIVX]+\s*-\s*\d+', footer_text)
            page_label = re.sub(r'\s+', '', label_match.group()) if label_match else ""

            pdf_sections.append({
                "actual_page": page_num, "label": page_label, "norm_header": norm_header
            })

    # 매핑 로직
    for target in targets:
        if target['page_val'].isdigit():
            target['actual_page'] = int(target['page_val']) - 1
            target['label'] = target['page_val']
            df.at[target['index'], page_col] = target['label']
            continue
            
        if target['page_val'] == "간지":
            continue
            
        if target['depth'] >= search_start_depth:
            for section in pdf_sections:
                if target['norm'] in section['norm_header']:
                    target['actual_page'] = section['actual_page']
                    target['label'] = section['label'] if section['label'] else f"p.{section['actual_page']+1}"
                    df.at[target['index'], page_col] = target['label']
                    break
            if target['actual_page'] is None:
                df.at[target['index'], page_col] = "미발견"

    # 간지 역추적 로직
    for i, target in enumerate(targets):
        if target['page_val'] == "간지":
            next_actual_page = None
            for next_target in targets[i+1:]:
                if next_target['actual_page'] is not None:
                    next_actual_page = next_target['actual_page']
                    break
            if next_actual_page is not None:
                target['actual_page'] = next_actual_page - 1
                df.at[target['index'], page_col] = "간지(매핑됨)"
            else:
                df.at[target['index'], page_col] = "간지(미발견)"

    # 책갈피 데이터 생성
    toc_for_pdf = []
    prev_depth = 0
    for target in targets:
        if target['actual_page'] is not None:
            depth = target['depth']
            if len(toc_for_pdf) == 0: depth = 1
            elif depth > prev_depth + 1: depth = prev_depth + 1 
            toc_for_pdf.append([depth, target['title'], target['actual_page'] + 1])
            prev_depth = depth

    return df, doc, toc_for_pdf

def run_program():
    root = Tk()
    root.withdraw()

    # --- 작업 모드 선택 ---
    print("="*50)
    print(" 1. 단일 파일 작업 (엑셀 1개 + PDF 1개)")
    print(" 2. 다중 파일 작업 (엑셀 내 다중 시트 + 다수의 PDF 파일 직접 선택)")
    print("="*50)
    
    mode_input = input("원하시는 작업 모드의 번호를 입력하세요 (1 또는 2): ").strip()
    is_multi_mode = (mode_input == '2')

    # 1. 엑셀 파일 선택 (공통)
    excel_title = "1. 기준 [엑셀] 파일을 선택하세요 (다중 모드 시 여러 시트 포함)"
    excel_path = filedialog.askopenfilename(title=excel_title, filetypes=[("Excel files", "*.xlsx *.xls")])
    if not excel_path: return

    # 2. PDF 파일 선택 (모드에 따라 다름)
    pdf_paths = []
    if is_multi_mode:
        selected_pdfs = filedialog.askopenfilenames(title="2. 맵핑할 [PDF] 파일들을 모두 선택하세요 (Ctrl/Shift 키로 다중 선택)", filetypes=[("PDF files", "*.pdf")])
        if not selected_pdfs: return
        pdf_paths = list(selected_pdfs)
    else:
        pdf_path = filedialog.askopenfilename(title="2. 맵핑할 [PDF] 제안서 파일을 선택하세요", filetypes=[("PDF files", "*.pdf")])
        if not pdf_path: return
        pdf_paths = [pdf_path]

    # --- 완료 폴더 생성 (엑셀 파일이 있는 경로 기준) ---
    origin_dir = os.path.dirname(excel_path)
    save_folder = os.path.join(origin_dir, "목차 작업 완료")
    os.makedirs(save_folder, exist_ok=True) # 폴더가 없으면 생성

    # --- 사용자 설정 입력 ---
    print("\n[작업 설정]")
    layout_input = input(" - 레이아웃 선택 (1: 단일페이지, 2: 펼침면/A3) [기본값 1]: ")
    layout_type = "spread" if layout_input.strip() == "2" else "single"

    # [수정됨] 다중 모드일 경우 깊이와 페이지 질문 생략 (기본값 강제 적용)
    if not is_multi_mode:
        search_input = input(" - 검색 시작 뎁스(열 번호) (예: D열이면 4) [기본값 4]: ")
        search_start_depth = int(search_input.strip()) if search_input.strip().isdigit() else 4

        pdf_start_input = input(" - PDF 본문 검색 시작 페이지 (예: 5페이지부터면 5) [기본값 1]: ")
        pdf_start_index = max(0, int(pdf_start_input.strip()) - 1) if pdf_start_input.strip().isdigit() else 0
    else:
        print(" - 다중 파일 모드 적용: 검색 시작 뎁스(1), 시작 페이지(1)로 자동 설정되었습니다.")
        search_start_depth = 1
        pdf_start_index = 0

    print(f"\n작업을 시작합니다. 잠시만 기다려주세요...\n" + "-"*40)

    # --- 모드별 처리 로직 ---
    if not is_multi_mode:
        # [단일 파일 모드]
        try:
            df = pd.read_excel(excel_path)
            mapped_df, doc, toc = process_single_pdf(df, pdf_paths[0], layout_type, search_start_depth, pdf_start_index)
            
            origin_name = os.path.splitext(os.path.basename(pdf_paths[0]))[0]
            out_excel = os.path.join(save_folder, f"{origin_name}_매핑결과.xlsx")
            out_pdf = os.path.join(save_folder, f"{origin_name}_북마크완료.pdf")

            mapped_df.to_excel(out_excel, index=False)
            doc.set_toc(toc)
            doc.save(out_pdf)
            doc.close()
            
            print("\n[성공] 단일 파일 작업이 완료되었습니다!")
            messagebox.showinfo("완료", f"단일 파일 작업 완료!\n\n저장 폴더:\n{save_folder}")
            
        except Exception as e:
            messagebox.showerror("오류", f"처리 중 오류 발생:\n{e}")

    else:
        # [다중 파일 모드]
        try:
            excel_file = pd.ExcelFile(excel_path)
            sheet_names = excel_file.sheet_names
        except Exception as e:
            messagebox.showerror("오류", f"엑셀 파일을 읽을 수 없습니다.\n{e}")
            return
            
        # 선택된 PDF 파일들을 딕셔너리로 정리 (키: 파일명, 값: 파일경로)
        pdf_dict = {os.path.splitext(os.path.basename(p))[0]: p for p in pdf_paths}
        
        origin_excel_name = os.path.splitext(os.path.basename(excel_path))[0]
        out_excel_path = os.path.join(save_folder, f"{origin_excel_name}_전체매핑결과.xlsx")
        
        success_count = 0
        missing_pdfs = []

        with pd.ExcelWriter(out_excel_path, engine='openpyxl') as writer:
            for sheet_name in sheet_names:
                # 엑셀 시트명과 일치하는 PDF를 사용자가 선택했는지 확인
                if sheet_name not in pdf_dict:
                    missing_pdfs.append(sheet_name)
                    df_original = pd.read_excel(excel_path, sheet_name=sheet_name)
                    df_original.to_excel(writer, sheet_name=sheet_name, index=False)
                    continue
                    
                print(f"[{sheet_name}] 맵핑 중입니다...")
                pdf_path = pdf_dict[sheet_name]
                df = pd.read_excel(excel_path, sheet_name=sheet_name)
                
                try:
                    mapped_df, doc, toc = process_single_pdf(df, pdf_path, layout_type, search_start_depth, pdf_start_index)
                    
                    mapped_df.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    out_pdf_path = os.path.join(save_folder, f"{sheet_name}_북마크완료.pdf")
                    doc.set_toc(toc)
                    doc.save(out_pdf_path)
                    doc.close()
                    success_count += 1
                    
                except Exception as e:
                    print(f"[{sheet_name}] 처리 중 오류 발생: {e}")

        # 다중 모드 결과 보고
        result_msg = f"총 {len(sheet_names)}개의 시트 중 {success_count}개 맵핑 완료!\n\n"
        if missing_pdfs:
            result_msg += f"※ 선택된 PDF 파일 중 매칭되는 시트가 없는 항목:\n" + ", ".join(missing_pdfs)
        
        print("-" * 40 + "\n[완료] " + result_msg.replace('\n', ' '))
        messagebox.showinfo("일괄 작업 완료", f"{result_msg}\n\n저장 폴더:\n{save_folder}")

if __name__ == "__main__":
    run_program()