#TOEFL_rails/python/gen_pdf.py
import requests
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Mm
from urllib.parse import urljoin
import re
from pathlib import Path
import subprocess
import os
from itertools import zip_longest 
import deepl
import sys

def find_libreoffice_command():
    """
    利用可能なLibreOfficeコマンドを探す関数
    
    Returns:
        str or None: 見つかったコマンド名、見つからない場合はNone
    """
    possible_commands = [
        'libreoffice',
        'soffice',
        '/Applications/LibreOffice.app/Contents/MacOS/soffice',
        '/usr/local/bin/soffice',
        'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
        'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
    ]
    
    for cmd in possible_commands:
        try:
            result = subprocess.run([cmd, '--version'], capture_output=True, text=True, timeout=10)
            if result.returncode == 0:
                return cmd
        except (subprocess.TimeoutExpired, FileNotFoundError, OSError):
            continue
    
    return None

def convert_to_pdf_with_libreoffice(input_file, output_dir):
    """
    LibreOfficeを使用してWordファイルをPDFに変換する関数
    
    Args:
        input_file (Path): 変換元のWordファイルのパス
        output_dir (Path): 出力先のディレクトリ
    
    Returns:
        bool: 変換が成功した場合True、失敗した場合False
    """
    libreoffice_cmd = find_libreoffice_command()
    
    if not libreoffice_cmd:
        print("LibreOfficeが見つかりません", file=sys.stderr)
        return False
    
    try:
        cmd = [
            libreoffice_cmd,
            '--headless',
            '--convert-to',
            'pdf',
            '--outdir',
            str(output_dir),
            str(input_file)
        ]
        
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        
        if result.returncode == 0:
            return True
        else:
            print(f"PDF変換エラー: {result.stderr}", file=sys.stderr)
            return False
            
    except subprocess.TimeoutExpired:
        print("LibreOffice変換がタイムアウトしました", file=sys.stderr)
        return False
    except Exception as e:
        print(f"予期しないエラー: {e}", file=sys.stderr)
        return False

def generate_pdf(url_ori):
    """
    指定されたURLからPDFを生成し、標準出力にバイナリデータを出力する
    """
    print(f"処理開始: {url_ori}", file=sys.stderr)
    
    #auth_key = "944c07c4-94f5-4954-81b6-8e38a0c3111b:fx" ,t = deepl.Translator(auth_key) #テスト中はコメントアウトで課金防止

    script_dir = Path(__file__).parent
    temp_word_path = script_dir / "temp_toefl.docx"
    temp_pdf_path = script_dir / "temp_toefl.pdf"

    url_base = "https://toefl.kmf.com"

    try:
        print("URLにアクセス中...", file=sys.stderr)
        res_ori = requests.get(url_ori)
        res_ori.raise_for_status()
        soup = BeautifulSoup(res_ori.text, 'lxml')

        # Word文書の作成
        doc = Document()
        section = doc.sections[0]
        section.page_width  = Mm(210)
        section.page_height = Mm(297)
        section.left_margin   = Mm(10)
        section.right_margin  = Mm(10)
        section.top_margin    = Mm(10)
        section.bottom_margin = Mm(10)

        print("本文を取得中...", file=sys.stderr)
        big_problem = soup.find_all("a", class_="part-link")
        
        for m, big_problem_n in enumerate(big_problem, 1):
            print(f"タスク {m} を処理中...", file=sys.stderr)
            
            big_problem_link = requests.get(urljoin(url_base, big_problem_n.get("href")))
            soup = BeautifulSoup(big_problem_link.text, 'lxml')
            paras = soup.find_all("p", class_="source-text")
            
            identify = big_problem_n.text
            passage = ""
            
            if "Passage" in identify:
                passage = "".join(f"{m+1}: {p.get_text(strip=True)}\n" for m, p in enumerate(paras))
                title = "Task " + str(m) + ": " + soup.find("h5", class_="read-main-title-con").get_text(strip=True) + "."
                Ebody = title + "\n" + passage
            elif "Set" in identify:
                passage = "".join(f"{p.get_text(strip=True)}\n" for m, p in enumerate(paras))
                passage = re.sub(r"<[^>]*>", "", passage)
                title = "Task " + str(m) + ": "
                Ebody = title + passage
                
            print(f"タスク {m} を翻訳中...", file=sys.stderr)
            #Jbody = t.translate_text(Ebody, target_lang="JA").text  #課金されないようにテスト段階ではコメントアウト
            
            e_lines = Ebody.splitlines()
            j_lines = []
                
            # 問題と設問
            URLS = soup.find_all("li", class_="question-number")
            print(f"タスク {m} の問題 {len(URLS)} 問を処理中...", file=sys.stderr)

            for j, urls in enumerate(URLS, start=0):
                print(f"問題 {j+1}/{len(URLS)} を処理中...", file=sys.stderr)
                
                Ebox = ""
                Jbox = ""
                num = urls.find("a", class_="question-links")
                res = requests.get(urljoin(url_base, num.get("href")))
                soup = BeautifulSoup(res.text, 'lxml') 
                proE_div = soup.find("div", class_="question-stems")
                
                proE = proE_div.get_text(strip=True)
                
                count = 0
                count_box = ""   
                targets = {"A","B","C","D","E","F","G"}  
                ansE_p = soup.find("span", class_="answer-separator").get_text()
                for ch in ansE_p:
                    if ch in targets:
                        count += 1   
                if count != 1:
                    count_box = "(" + str( count )  + ")"
                my_ans = "[" + soup.find("span", class_="answer-separator").find("em", class_="result-msg").get_text() + "]"
                Ebox += str(j+1) + ": " + proE + count_box + my_ans + "\n"
                
                choE_p = soup.find_all("p", class_="answer-question-list") 
                total = len(choE_p) 
                if choE_p:
                    for k, choE_p in enumerate(choE_p, start=0):
                        choE = choE_p.get_text(strip=True)
                        Ebox += choE + "\n"
                elif not choE_p:
                    choE_span = soup.find("span", class_="subtopic-msg")
                    if choE_span:
                        choE_9 = choE_span.get_text(strip=True)
                        Ebox += choE_9 + "\n"

                #Jbox = t.translate_text(Ebox, target_lang="JA").text #課金されないようにテスト段階ではコメントアウト
                Jbox = "test"

                e_lines.append(Ebox)
                j_lines.append(Jbox)

            # セクションごとのタイトル見出し
            doc.add_paragraph(title).runs[0].bold = True

            table = doc.add_table(rows=0, cols=2)
            table.style = "Table Grid"  

            for e, j in zip_longest(e_lines, j_lines, fillvalue=""):
                cells = table.add_row().cells
                cells[0].text = e
                cells[1].text = j

            doc.add_page_break()

        print("Wordファイルを保存中...", file=sys.stderr)
        doc.save(temp_word_path)

        print("PDFに変換中...", file=sys.stderr)
        if convert_to_pdf_with_libreoffice(temp_word_path, script_dir):
            print("PDF変換完了", file=sys.stderr)
            
            # PDFファイルが存在するか確認
            if temp_pdf_path.exists():
                # PDFバイナリデータを標準出力に出力
                with open(temp_pdf_path, 'rb') as f:
                    pdf_data = f.read()
                    sys.stdout.buffer.write(pdf_data)
                
                # 一時ファイルを削除
                try:
                    os.remove(temp_word_path)
                    os.remove(temp_pdf_path)
                except:
                    pass
                
                print("処理完了", file=sys.stderr)
            else:
                print("PDFファイルが生成されませんでした", file=sys.stderr)
                sys.exit(1)
        else:
            print("PDF変換に失敗しました", file=sys.stderr)
            sys.exit(1)
            
    except Exception as e:
        print(f"エラーが発生しました: {e}", file=sys.stderr)
        sys.exit(1)

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("使用方法: python gen_pdf.py <URL>", file=sys.stderr)
        sys.exit(1)
    
    url = sys.argv[1]
    generate_pdf(url)