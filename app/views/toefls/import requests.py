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

auth_key = "944c07c4-94f5-4954-81b6-8e38a0c3111b:fx"
t = deepl.Translator(auth_key)

script_dir = Path(__file__).parent
output_path = script_dir / "toefl_en_ja.docx"

url_base = "https://toefl.kmf.com"
url_ori = "https://toefl.kmf.com/exam/read/175133378536396948/5163lj"

res_ori = requests.get(url_ori)
res_ori.raise_for_status()
soup = BeautifulSoup(res_ori.text, 'lxml')

# Word文書の作成
# --- Word ドキュメント準備 ---
doc = Document()
section = doc.sections[0]
# A4縦
section.page_width  = Mm(210)
section.page_height = Mm(297)
# マージン（必要に応じて調整）
section.left_margin   = Mm(10)
section.right_margin  = Mm(10)
section.top_margin    = Mm(10)
section.bottom_margin = Mm(10)

#本文
big_problem = soup.find_all("a", class_="part-link")
for m, big_problem_n in enumerate(big_problem, 1):
    
    big_problem_link = requests.get(urljoin(url_base, big_problem_n.get("href")))
    soup = BeautifulSoup(big_problem_link.text, 'lxml')
    paras = soup.find_all("p", class_="source-text")#本文取得
    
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
    Jbody = t.translate_text(Ebody, target_lang="JA").text
    
    e_lines = Ebody.splitlines()
    j_lines = []
        
    # 問題と設問
    URLS = soup.find_all("li", class_="question-number")

    for j, urls in enumerate(URLS, start=0):
        Ebox = ""
        Jbox = ""
        #問題文取得
        num = urls.find("a", class_="question-links")
        res = requests.get(urljoin(url_base, num.get("href")))
        soup = BeautifulSoup(res.text, 'lxml') 
        proE_div = soup.find("div", class_="question-stems") #問題番号取得
        
        proE = proE_div.get_text(strip=True) #問題文取得
        
        #解答数取得
        count = 0
        count_box = ""   
        targets = {"A","B","C","D","E","F","G"}  
        ansE_p = soup.find("span", class_="answer-separator").get_text()
        for ch in ansE_p: #一文字ずつ通過
            if ch in targets:
                count += 1   
        if count != 1:
            count_box = "(" + str( count )  + ")"#自分の解答まで含むので割2
        my_ans = "[" + soup.find("span", class_="answer-separator").find("em", class_="result-msg").get_text() + "]"
        Ebox += str(j+1) + ": " + proE + count_box + my_ans + "\n"
        
        #設問取得
        choE_p = soup.find_all("p", class_="answer-question-list") 
        total = len(choE_p) 
        if choE_p:
            for k, choE_p in enumerate(choE_p, start=0): #選択肢A~D,Gまで周回
                choE = choE_p.get_text(strip=True)
                Ebox += choE + "\n"
        elif not choE_p: #Rの問題番号9
            choE_span = soup.find("span", class_="subtopic-msg")
            choE_9 = choE_span.get_text(strip=True)
            Ebox += choE_9 + "\n"

        #Jbox = t.translate_text(Ebox, target_lang="JA").text
        Jbox = "test"

        e_lines.append(Ebox)
        j_lines.append(Jbox)

    # セクションごとのタイトル見出し（任意）
    doc.add_paragraph(title).runs[0].bold = True

    table = doc.add_table(rows=0, cols=2)
    table.style = "Table Grid"  

    for e, j in zip_longest(e_lines, j_lines, fillvalue=""):
        cells = table.add_row().cells
        cells[0].text = e
        cells[1].text = j

    doc.add_page_break()

# --- 保存 ---
word_path = Path(__file__).parent / "toefl_en_ja.docx"
pdf_path = script_dir / "toefl_en_ja.pdf"

# Wordを保存
doc.save(word_path)

def find_libreoffice_command():
    """
    利用可能なLibreOfficeコマンドを探す関数
    
    Returns:
        str or None: 見つかったコマンド名、見つからない場合はNone
    """
    # 可能なコマンド名のリスト（OS別）
    possible_commands = [
        'libreoffice',  # Linux
        'soffice',      # Linux/macOS (alternative)
        '/Applications/LibreOffice.app/Contents/MacOS/soffice',  # macOS (標準インストール)
        '/usr/local/bin/soffice',  # macOS (Homebrew)
        'C:\\Program Files\\LibreOffice\\program\\soffice.exe',  # Windows
        'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',  # Windows 32bit
    ]
    
    for cmd in possible_commands:
        try:
            # --version フラグでコマンドの存在確認
            result = subprocess.run([cmd, '--version'], capture_output=True, text=True, timeout=10)
            if result.returncode == 0:
                print(f"LibreOffice found: {cmd}")
                print(f"Version: {result.stdout.strip()}")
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
    # LibreOfficeコマンドを探す
    libreoffice_cmd = find_libreoffice_command()
    
    if not libreoffice_cmd:
        print("LibreOfficeが見つかりません。以下を確認してください：")
        print("macOS: brew install --cask libreoffice")
        return False
    
    try:
        # LibreOfficeのコマンドを構築
        cmd = [
            libreoffice_cmd,
            '--headless',
            '--convert-to',
            'pdf',
            '--outdir',
            str(output_dir),
            str(input_file)
        ]
        
        print(f"実行コマンド: {' '.join(cmd)}")
        
        # コマンドを実行
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        
        if result.returncode == 0:
            print(f"PDF変換成功!")
            if result.stdout.strip():
                print(f"出力: {result.stdout}")
            return True
        else:
            print(f"PDF変換エラー (終了コード: {result.returncode})")
            if result.stderr.strip():
                print(f"エラー詳細: {result.stderr}")
            if result.stdout.strip():
                print(f"標準出力: {result.stdout}")
            return False
            
    except subprocess.TimeoutExpired:
        print("LibreOffice変換がタイムアウトしました（60秒）")
        return False
    except Exception as e:
        print(f"予期しないエラー: {e}")
        return False

# LibreOfficeでPDF変換を実行
print("LibreOfficeでPDF変換を開始...")
if convert_to_pdf_with_libreoffice(word_path, script_dir):
    print(f"PDFファイルを保存しました: {pdf_path.resolve()}")
    
    # 変換成功時のみWordファイルを削除
    try:
        os.remove(word_path)
        print(f"一時的なWordファイルを削除しました: {word_path.resolve()}")
    except Exception as e:
        print(f"Wordファイルの削除に失敗しました: {e}")
else:
    print("PDF変換に失敗しました。Wordファイルは保持されます。")
    print(f"Wordファイル: {word_path.resolve()}")

print(f"処理完了")