import pandas as pd
import os
import sys
def excel_to_custom_txt():
    """
    将Excel批量转换为自定义分隔符的TXT文件
    兼容Windows GBK编码环境
    """
    INPUT_FOLDER = "./sources_excel"      
    OUTPUT_FOLDER = "./txt_output"      
    DELIMITER = '\x1F'                  
    # DELIMITER = '\x1E'                
    # DELIMITER = '\t'                  
    # DELIMITER = '|'                   
    ENCODING = 'utf-8-sig'          
    KEEP_ORIGINAL_STRUCTURE = True      
    CONVERT_ALL_SHEETS = True          
    if sys.platform.startswith('win'):
        import io
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='ignore')
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    converted_files = 0
    print("开始转换 Excel -> TXT")
    print(f"输入文件夹: {INPUT_FOLDER}")
    print(f"输出文件夹: {OUTPUT_FOLDER}")
    print(f"分隔符: {repr(DELIMITER)} (ASCII: {ord(DELIMITER)})")
    print("-" * 50)
    for root, dirs, files in os.walk(INPUT_FOLDER):
        for file in files:
            if file.lower().endswith(('.xlsx', '.xls', '.xlsm')):
                try:
                    excel_path = os.path.join(root, file)
                    if KEEP_ORIGINAL_STRUCTURE:
                        rel_path = os.path.relpath(root, INPUT_FOLDER)
                        if rel_path == '.':
                            rel_path = ''
                        output_dir = os.path.join(OUTPUT_FOLDER, rel_path)
                    else:
                        output_dir = OUTPUT_FOLDER
                    os.makedirs(output_dir, exist_ok=True)
                    base_name = os.path.splitext(file)[0]
                    excel_data = pd.read_excel(excel_path, sheet_name=None, dtype=str, keep_default_na=False)
                    for sheet_name, df in excel_data.items():
                        if not CONVERT_ALL_SHEETS and sheet_name != 0:
                            continue
                        if len(excel_data) > 1:
                            txt_name = f"{base_name}_{sheet_name}.txt"
                        else:
                            txt_name = f"{base_name}.txt"
                        output_path = os.path.join(output_dir, txt_name)
                        with open(output_path, 'w', encoding=ENCODING) as f:
                            for _, row in df.iterrows():
                                row_str = DELIMITER.join(
                                    str(cell) if not pd.isna(cell) else ""
                                    for cell in row
                                )
                                f.write(row_str + '\n')
                        converted_files += 1
                        print(f"[OK] {file} [{sheet_name}] -> {txt_name}")
                except Exception as e:
                    print(f"[ERROR] 转换失败 {file}: {str(e)}")
    print("\n" + "="*50)
    print("转换完成！")
    print(f"成功转换: {converted_files} 个文件/工作表")
    print(f"分隔符: {repr(DELIMITER)}")
    print(f"分隔符ASCII码: {ord(DELIMITER)}")
    print(f"分隔符十六进制: 0x{ord(DELIMITER):02X}")
    print(f"输出目录: {os.path.abspath(OUTPUT_FOLDER)}")
    print("="*50)
if __name__ == "__main__":
    excel_to_custom_txt()