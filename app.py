import os
import uuid
import time
import logging
import threading
from flask import Flask, request, jsonify, render_template, send_from_directory
from agile_downloader import load_config, save_config
from bom_processor import generate_excel_report

# 設定 logging
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

app = Flask(__name__, template_folder="templates", static_folder="static")

# 存放非同步任務狀態
# {task_id: {"status": "running"|"success"|"failed", "progress": int, "message": str, "result": str, "error": str}}
tasks = {}

# 儲存與下載路徑
DOWNLOAD_DIR = os.path.join(os.getcwd(), "downloads")
REPORT_DIR = os.path.join(os.getcwd(), "reports")

os.makedirs(DOWNLOAD_DIR, exist_ok=True)
os.makedirs(REPORT_DIR, exist_ok=True)

def run_analysis_task(task_id, username, password, remember, agile_url, boms):
    tasks[task_id] = {
        "status": "running",
        "progress": 0,
        "message": "正在準備下載目錄...",
        "result": None,
        "error": None
    }
    
    try:
        # 0. 若使用儲存的密碼，從本地解密載入
        cfg = load_config(os.getcwd())
        if password == "__USE_SAVED_PASSWORD__":
            password = cfg.get("password", "")
            if not password:
                raise ValueError("無法載入已儲存的密碼，請重新輸入。")
                
        # 若未從前端傳入網址，則使用本地設定檔的網址
        if not agile_url or agile_url == "__USE_SAVED_URL__":
            agile_url = cfg.get("agile_url", "")
            if not agile_url:
                raise ValueError("無法載入已儲存的 Agile 網址，請重新輸入。")

        # 1. 記住帳密與網址
        if remember and password != "__USE_SAVED_PASSWORD__":
            save_config(os.getcwd(), username, password, agile_url)
            
        # 2. 判斷是否為測試模式
        is_test_mode = (username.strip().lower() == "test")
        
        bom_inputs = []
        total_boms = len(boms)
        
        tasks[task_id]["progress"] = 10
        
        if is_test_mode:
            logger.info(f"[{task_id}] 啟動測試模式，使用模擬 BOM 檔案")
            tasks[task_id]["message"] = "測試模式已啟動，正使用模擬 BOM 進行分析..."
            time.sleep(1.0)
            
            # 使用我們之前產出的 mock 檔案路徑
            # 如果在 artifacts/scratch 下，我們在 windows 上去找這個路徑
            # 通常是在 App Data 目錄或 workspace 目錄下
            workspace_dir = os.getcwd()
            # 我們的 test_parser 也生成了 mock 檔案，如果在 app.py 同層或 scratch 下，做個 fallback
            scratch_paths = [
                os.path.join(workspace_dir, "scratch"),
                os.path.join(workspace_dir, ".gemini/antigravity-ide/brain/a3710f0a-810d-44f4-ba76-179ce26aa874/scratch"),
                # 或者是絕對路徑
                "C:/Users/RICHARD/.gemini/antigravity-ide/brain/a3710f0a-810d-44f4-ba76-179ce26aa874/scratch"
            ]
            
            mock1_path = None
            mock2_path = None
            for p in scratch_paths:
                m1 = os.path.join(p, "agile_mock_bom1.xlsx")
                m2 = os.path.join(p, "agile_mock_bom2.xlsx")
                if os.path.exists(m1) and os.path.exists(m2):
                    mock1_path = m1
                    mock2_path = m2
                    break
            
            if not mock1_path or not mock2_path:
                raise FileNotFoundError("找不到模擬的 BOM 檔案，請確認已先執行模擬資料產生程式。")
                
            for idx, bom in enumerate(boms):
                bom_pn = bom["bom_pn"]
                qty = bom["qty"]
                
                tasks[task_id]["message"] = f"正在模擬下載 BOM: {bom_pn}..."
                tasks[task_id]["progress"] = 10 + int((idx) / total_boms * 70)
                time.sleep(1.2) # 模擬下載耗時
                
                # 複製模擬檔
                src_path = mock1_path if idx % 2 == 0 else mock2_path
                dest_file = f"agile_{bom_pn}_{uuid.uuid4().hex[:8]}.xlsx"
                dest_path = os.path.join(DOWNLOAD_DIR, dest_file)
                
                import shutil
                shutil.copy(src_path, dest_path)
                bom_inputs.append({"bom_pn": bom_pn, "qty": qty, "file_path": dest_path})
                
        else:
            logger.info(f"[{task_id}] 啟動 Agile PLM 下載模式，網址: {agile_url}")
            tasks[task_id]["message"] = "正在初始化 Chrome 瀏覽器..."
            tasks[task_id]["progress"] = 15
            
            from agile_downloader import AgileDownloader
            downloader = AgileDownloader(username, password, DOWNLOAD_DIR, agile_url=agile_url, headless=True)
            
            for idx, bom in enumerate(boms):
                bom_pn = bom["bom_pn"]
                qty = bom["qty"]
                
                tasks[task_id]["message"] = f"正在下載 BOM {bom_pn} ({idx+1}/{total_boms})..."
                tasks[task_id]["progress"] = 15 + int(idx / total_boms * 65)
                
                # 下載檔案
                filepath = downloader.download_bom(bom_pn)
                bom_inputs.append({"bom_pn": bom_pn, "qty": qty, "file_path": filepath})
                
            downloader.close()
            
        # 合併與產出
        tasks[task_id]["message"] = "正在合併電容數據，並套用加總公式產出 Excel..."
        tasks[task_id]["progress"] = 90
        time.sleep(1.0)
        
        output_filename = f"Capacitor_Report_{time.strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:4]}.xlsx"
        output_filepath = os.path.join(REPORT_DIR, output_filename)
        
        generate_excel_report(bom_inputs, output_filepath)
        
        tasks[task_id]["status"] = "success"
        tasks[task_id]["progress"] = 100
        tasks[task_id]["message"] = "分析完成！報表已成功產生。"
        tasks[task_id]["result"] = output_filename
        logger.info(f"[{task_id}] 任務成功完成。產生報表：{output_filename}")
        
    except Exception as e:
        logger.error(f"[{task_id}] 任務執行失敗: {e}", exc_info=True)
        tasks[task_id]["status"] = "failed"
        tasks[task_id]["error"] = str(e)
        tasks[task_id]["message"] = f"執行失敗：{str(e)}"

@app.route("/")
def index():
    # 渲染首頁
    return render_template("index.html")

@app.route("/api/config", methods=["GET"])
def get_agile_config():
    # 載入儲存的帳號與網址
    cfg = load_config(os.getcwd())
    if cfg:
        return jsonify({
            "username": cfg.get("username", ""),
            "has_saved_password": bool(cfg.get("password", "")),
            "agile_url": cfg.get("agile_url", "")
        })
    return jsonify({"username": "", "has_saved_password": False, "agile_url": ""})

@app.route("/api/analyze", methods=["POST"])
def start_analysis():
    data = request.get_json()
    if not data:
        return jsonify({"error": "無效的請求資料"}), 400
        
    username = data.get("username", "")
    password = data.get("password", "")
    remember = data.get("remember", False)
    agile_url = data.get("agile_url", "").strip()
    boms = data.get("boms", [])
    
    if not username or not password:
        return jsonify({"error": "請填寫 Agile 帳號與密碼"}), 400
        
    if (not agile_url or agile_url == "__USE_SAVED_URL__") and (username.strip().lower() != "test"):
        # 非測試模式時必須要有網址
        # 如果是預設 flag，會在後台 thread 載入，這裡先不阻擋
        pass
        
    if not boms:
        return jsonify({"error": "請至少新增一筆 BOM PN"}), 400
        
    # 驗證 BOM 輸入格式
    for bom in boms:
        if not bom.get("bom_pn"):
            return jsonify({"error": "BOM PN 不可為空"}), 400
        try:
            bom["qty"] = float(bom.get("qty", 0))
            if bom["qty"] <= 0:
                raise ValueError()
        except ValueError:
            return jsonify({"error": f"BOM {bom.get('bom_pn')} 的需求數量必須為大於 0 的數字"}), 400
            
    # 建立任務 ID
    task_id = str(uuid.uuid4())
    
    # 啟動背景執行緒
    thread = threading.Thread(
        target=run_analysis_task,
        args=(task_id, username, password, remember, agile_url, boms)
    )
    thread.daemon = True
    thread.start()
    
    return jsonify({"task_id": task_id})

@app.route("/api/progress/<task_id>", methods=["GET"])
def get_progress(task_id):
    task = tasks.get(task_id)
    if not task:
        return jsonify({"error": "找不到此任務"}), 404
    return jsonify(task)

@app.route("/api/download/<filename>", methods=["GET"])
def download_report(filename):
    # 防止目錄穿越攻擊
    filename = os.path.basename(filename)
    filepath = os.path.join(REPORT_DIR, filename)
    logger.info(f"收到下載請求，要求檔案: {filename} (完整路徑: {filepath})")
    
    if not os.path.exists(filepath):
        logger.error(f"下載失敗：檔案不存在 {filepath}")
        return jsonify({"error": f"找不到該報表檔案 {filename}，請重新執行分析。"}), 404
        
    return send_from_directory(REPORT_DIR, filename, as_attachment=True)

if __name__ == "__main__":
    # 本地開發伺服器
    app.run(host="127.0.0.1", port=5000, debug=True)
