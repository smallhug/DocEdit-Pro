import webview
import os
import sys
import concurrent.futures
import json
from src.core.doc_processor import DocProcessor, SettingsManager

# 全局窗口变量，用于隔离 Api 实例与原生 GUI 对象，防止递归序列化报错
_window = None

class Api:
    def __init__(self):
        self.processor = DocProcessor()
        self.settings = SettingsManager.load()

    def get_settings(self):
        keys_to_keep = ["alignment", "scale_ratio", "rename_prefix", "rename_suffix"]
        return {k: self.settings[k] for k in keys_to_keep if k in self.settings}

    def select_file(self):
        if not _window: return None
        result = _window.create_file_dialog(
            webview.FileDialog.OPEN,
            allow_multiple=False,
            file_types=('Word 文档 (*.docx)', '所有文件 (*.*)')
        )
        return result[0] if result else None

    def select_files(self):
        if not _window: return None
        result = _window.create_file_dialog(
            webview.FileDialog.OPEN,
            allow_multiple=True,
            file_types=('Word 文档 (*.docx)', '所有文件 (*.*)')
        )
        return result if result else None

    def select_folder(self):
        if not _window: return None
        result = _window.create_file_dialog(webview.FileDialog.FOLDER)
        return result[0] if result else None

    def scan_matches(self, doc_path, img_dir):
        if not doc_path or not img_dir:
            return {"error": "路径不能为空"}
        try:
            matches = self.processor.scan_matches(doc_path, img_dir)
            return {"success": True, "matches": matches}
        except Exception as e:
            return {"error": str(e)}

    def run_process(self, doc_path, img_dir, matching_map, options):
        try:
            options["scale_ratio"] = float(options.get("scale_ratio", 1.0))

            def progress_callback(text):
                if _window:
                    safe_text = json.dumps(text)
                    _window.evaluate_js(f"updateStatus({safe_text}, 'processing')")

            self.processor.set_logger(progress_callback)
            res_path = self.processor.process(doc_path, img_dir, matching_map, options)

            if res_path:
                return {"success": True, "path": res_path}
            else:
                return {"error": "处理失败，请检查文件是否被占用"}
        except Exception as e:
            return {"error": str(e)}

    def _process_single_doc(self, doc_info, options):
        """处理单个文档的辅助方法"""
        doc_path = doc_info["doc_path"]
        img_dir = doc_info["img_dir"]
        matching_map = doc_info["matching_map"]
        doc_name = doc_info["doc_name"]

        try:
            options["scale_ratio"] = float(options.get("scale_ratio", 1.0))

            def progress_callback(text):
                if _window:
                    safe_text = json.dumps(text)
                    _window.evaluate_js(f"updateStatus({safe_text}, 'processing')")

            processor = DocProcessor()
            processor.set_logger(progress_callback)
            res_path = processor.process(doc_path, img_dir, matching_map, options)

            if res_path:
                return {"success": True, "path": res_path, "name": doc_name}
            else:
                return {"error": f"{doc_name}: 处理失败", "name": doc_name}
        except Exception as e:
            return {"error": f"{doc_name}: {str(e)}", "name": doc_name}

    def run_process_batch(self, documents, options):
        """
        并行处理多个文档
        documents: [{"doc_path": str, "img_dir": str, "matching_map": dict, "doc_name": str}, ...]
        """
        try:
            if not documents:
                return {"success": False, "error": "没有要处理的文档"}

            num_workers = min(len(documents), 8)

            with concurrent.futures.ThreadPoolExecutor(max_workers=num_workers) as executor:
                futures = {
                    executor.submit(self._process_single_doc, doc, options): doc["doc_name"]
                    for doc in documents
                }

                results = []
                for future in concurrent.futures.as_completed(futures):
                    result = future.result()
                    results.append(result)

            success_count = sum(1 for r in results if r.get("success"))
            paths = [r["path"] for r in results if r.get("success")]

            return {
                "success": True,
                "total": len(documents),
                "success_count": success_count,
                "failed_count": len(documents) - success_count,
                "paths": paths,
                "results": results
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    def open_file(self, path):
        if os.path.exists(path):
            if sys.platform == "win32":
                os.startfile(path)
            else:
                import subprocess
                opener = "open" if sys.platform == "darwin" else "xdg-open"
                subprocess.call([opener, path])
            return True
        return False

    def save_settings(self, settings):
        self.settings.update(settings)
        SettingsManager.save(self.settings)
        return True

def main():
    global _window
    api = Api()
    
    # 路径处理
    ui_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'ui', 'index.html')
    
    _window = webview.create_window(
        'DocEdit Pro - 智能文档插图工具',
        url=ui_path,
        js_api=api,
        width=1100,
        height=850,
        min_size=(1000, 750),
        background_color='#F2F2F7'
    )
    
    # 显式指定 winforms 以匹配 Windows 环境
    webview.start(debug=False, gui='winforms')

if __name__ == '__main__':
    main()
