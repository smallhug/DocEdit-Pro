from docx import Document
from docx.shared import Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image
import os
import re
import sys
import tempfile
import json
import concurrent.futures
import logging
import pathlib
from typing import Dict, List, Optional, Callable, Any

logger = logging.getLogger(__name__)

def get_app_data_dir() -> str:
    """获取应用程序数据目录（跨平台）"""
    if sys.platform == "win32":
        base = os.environ.get('APPDATA', tempfile.gettempdir())
    elif sys.platform == "darwin":
        base = os.path.join(os.path.expanduser('~'), 'Library', 'Application Support')
    else:
        base = os.environ.get('XDG_CONFIG_HOME', os.path.join(os.path.expanduser('~'), '.config'))
    return os.path.join(base, 'DocEditPro')

class SettingsManager:
    @staticmethod
    def get_settings_path() -> str:
        if getattr(sys, 'frozen', False):
            app_dir = get_app_data_dir()
            os.makedirs(app_dir, exist_ok=True)
            return os.path.join(app_dir, "settings.json")
        return os.path.join(os.path.dirname(os.path.abspath(__file__)), "settings.json")

    @staticmethod
    def load() -> Dict[str, Any]:
        path = SettingsManager.get_settings_path()
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except json.JSONDecodeError as e:
                logger.warning(f"配置文件格式错误，将使用默认配置: {e}")
            except PermissionError as e:
                logger.error(f"无权限读取配置文件: {e}")
            except Exception as e:
                logger.error(f"读取配置文件时发生未知错误: {e}")
        return {}

    @staticmethod
    def save(settings: Dict[str, Any]) -> bool:
        path = SettingsManager.get_settings_path()
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(settings, f, ensure_ascii=False, indent=4)
            return True
        except PermissionError as e:
            logger.error(f"无权限写入配置文件: {e}")
            return False
        except Exception as e:
            logger.error(f"保存配置文件时发生未知错误: {e}")
            return False

class DocProcessor:
    ALLOWED_IMAGE_EXTENSIONS = {'.png', '.jpg', '.jpeg', '.bmp'}
    ALLOWED_DOC_EXTENSION = '.docx'
    
    def __init__(self, scale_ratio: float = 0.9, preprocess_config: Optional[Dict] = None) -> None:
        self.scale_ratio = scale_ratio
        self.preprocess_config = preprocess_config or {
            "enabled": True,
            "quality": 85,
            "max_width": 1920
        }
        self.logger: Optional[Callable[[str], None]] = None
        self._is_running = False
        self.temp_files: List[str] = []

    def set_logger(self, logger_func: Callable[[str], None]) -> None:
        self.logger = logger_func

    def log(self, message: str) -> None:
        if self.logger:
            self.logger(message)
        logger.info(message)

    def stop(self) -> None:
        self._is_running = False

    def is_running(self) -> bool:
        return self._is_running

    def validate_doc_path(self, path: str) -> bool:
        """验证文档路径的安全性和有效性"""
        try:
            p = pathlib.Path(path).resolve()
            if p.suffix.lower() != self.ALLOWED_DOC_EXTENSION:
                self.log(f"错误：文件扩展名无效，仅支持 {self.ALLOWED_DOC_EXTENSION} 文件")
                return False
            if not p.exists():
                self.log(f"错误：文件不存在: {path}")
                return False
            if not p.is_file():
                self.log(f"错误：路径不是文件: {path}")
                return False
            return True
        except (OSError, ValueError) as e:
            self.log(f"错误：路径验证失败: {str(e)}")
            return False

    def validate_img_dir(self, path: str) -> bool:
        """验证图片目录的安全性和有效性"""
        try:
            p = pathlib.Path(path).resolve()
            if not p.exists():
                self.log(f"错误：目录不存在: {path}")
                return False
            if not p.is_dir():
                self.log(f"错误：路径不是目录: {path}")
                return False
            return True
        except (OSError, ValueError) as e:
            self.log(f"错误：目录验证失败: {str(e)}")
            return False

    def validate_img_file(self, path: str) -> bool:
        """验证图片文件的安全性和有效性"""
        try:
            p = pathlib.Path(path).resolve()
            if p.suffix.lower() not in self.ALLOWED_IMAGE_EXTENSIONS:
                return False
            if not p.exists() or not p.is_file():
                return False
            return True
        except (OSError, ValueError):
            return False

    def cleanup(self) -> None:
        """清理临时生成的图片文件"""
        for path in self.temp_files:
            try:
                if os.path.exists(path):
                    os.remove(path)
            except PermissionError as e:
                self.log(f"清理临时文件失败（权限不足） {os.path.basename(path)}: {str(e)}")
            except Exception as e:
                self.log(f"清理临时文件失败 {os.path.basename(path)}: {str(e)}")
        self.temp_files.clear()

    def clean_string(self, text: str) -> str:
        """清洗字符串：剔除各种序号前缀（1. / 1.1 / 一、 / (1) / ①）并去除空格，中英文括号统一"""
        text = text.strip()
        text = re.sub(r'^(\d+(\.\d+)*|[一二三四五六七八九十]+|[（(][\d一二三四五六七八九十]+[）)]|[①②③④⑤⑥⑦⑧⑨⑩])[\.\s、]*', '', text)
        text = re.sub(r'[<>:"/\\|?*]', '', text)
        text = re.sub(r'[（）()【】\[\]「」『』]', '', text)
        text = re.sub(r'\s+', '', text)
        return text.lower()

    def advanced_fuzzy_match(self, heading: str, img_files: List[str]) -> Optional[str]:
        """严格匹配：标题在剥离序号后，必须与图片名完全一致"""
        clean_h = self.clean_string(heading)
        if not clean_h:
            return None

        for img_file in img_files:
            name, _ = os.path.splitext(img_file)
            clean_i = self.clean_string(name)
            
            if clean_h == clean_i:
                return img_file

        return None

    def calculate_similarity(self, str1: str, str2: str) -> float:
        """计算两个字符串的相似度（保留供未来使用）"""
        if not str1 or not str2:
            return 0.0
        
        m, n = len(str1), len(str2)
        dp = [[0] * (n + 1) for _ in range(m + 1)]
        max_len = 0
        
        for i in range(1, m + 1):
            for j in range(1, n + 1):
                if str1[i-1] == str2[j-1]:
                    dp[i][j] = dp[i-1][j-1] + 1
                    max_len = max(max_len, dp[i][j])
                else:
                    dp[i][j] = 0
        
        similarity = max_len / max(m, n)
        return similarity

    def scan_matches(self, doc_path: str, img_dir: str) -> List[Dict[str, Any]]:
        """扫描文档并返回匹配结果表"""
        if not self.validate_doc_path(doc_path) or not self.validate_img_dir(img_dir):
            return []

        try:
            doc = Document(doc_path)
        except Exception as e:
            self.log(f"无法打开文档: {str(e)}")
            return []
        
        try:
            all_files = os.listdir(img_dir)
            img_files = [f for f in all_files if self.validate_img_file(os.path.join(img_dir, f))]
        except PermissionError as e:
            self.log(f"无权限访问图片目录: {str(e)}")
            return []
        except Exception as e:
            self.log(f"读取图片目录失败: {str(e)}")
            return []
        
        matches = []
        for para in doc.paragraphs:
            if para.style.name.startswith("Heading"):
                title = para.text
                best_img = self.advanced_fuzzy_match(title, img_files)
                matches.append({
                    "heading": title,
                    "matched_img": best_img,
                    "options": ["无"] + img_files
                })
        return matches

    def preprocess_image_task(self, img_path: str) -> str:
        """单张图片处理任务"""
        if not self.preprocess_config["enabled"]:
            return img_path

        if not self.validate_img_file(img_path):
            self.log(f"跳过无效图片文件: {os.path.basename(img_path)}")
            return img_path

        try:
            with Image.open(img_path) as img:
                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")

                w, h = img.size
                if w > self.preprocess_config["max_width"]:
                    new_h = int(h * (self.preprocess_config["max_width"] / w))
                    img = img.resize((self.preprocess_config["max_width"], new_h), Image.Resampling.LANCZOS)

                temp_dir = tempfile.gettempdir()
                temp_path = os.path.join(temp_dir, f"proc_{os.path.basename(img_path)}")
                img.save(temp_path, "JPEG", quality=self.preprocess_config["quality"])
                self.temp_files.append(temp_path)
                return temp_path
        except PermissionError as e:
            self.log(f"预处理图片失败（权限不足） {os.path.basename(img_path)}: {str(e)}")
            return img_path
        except Exception as e:
            self.log(f"预处理图片失败 {os.path.basename(img_path)}: {str(e)}")
            return img_path

    def threaded_preprocess(self, img_paths: set) -> Dict[str, str]:
        """多线程预处理图片"""
        results: Dict[str, str] = {}
        valid_paths = [path for path in img_paths if path and self.validate_img_file(path)]
        
        if not valid_paths:
            return results
            
        with concurrent.futures.ThreadPoolExecutor(max_workers=8) as executor:
            future_to_path = {executor.submit(self.preprocess_image_task, path): path for path in valid_paths}
            for future in concurrent.futures.as_completed(future_to_path):
                original_path = future_to_path[future]
                try:
                    results[original_path] = future.result()
                except Exception as e:
                    self.log(f"多线程处理图片失败 {os.path.basename(original_path)}: {str(e)}")
                    results[original_path] = original_path
        return results

    def _check_file_access(self, file_path: str) -> bool:
        """检查文件是否可访问（未被其他程序锁定）"""
        try:
            with open(file_path, 'rb') as f:
                f.read(1)
            return True
        except PermissionError:
            self.log(f"文件被锁定或无访问权限: {file_path}")
            return False
        except FileNotFoundError:
            self.log(f"文件不存在: {file_path}")
            return False
        except Exception as e:
            self.log(f"检查文件访问失败: {str(e)}")
            return False

    def process(self, doc_path: str, img_dir: str, matching_map: Dict[str, str], options: Dict[str, Any]) -> Optional[str]:
        """
        核心处理逻辑
        matching_map: {heading_text: image_filename}
        options: {alignment, position, page_protection, scale_ratio}
        """
        self._is_running = True
        try:
            if not self.validate_doc_path(doc_path):
                return None
                
            if not self._check_file_access(doc_path):
                self.log(f"错误：文件 {doc_path} 可能被其他程序打开或无访问权限")
                return None
            
            try:
                doc = Document(doc_path)
            except Exception as e:
                self.log(f"无法打开文档: {str(e)}")
                return None
            
            align_map = {
                "居中": WD_ALIGN_PARAGRAPH.CENTER,
                "左对齐": WD_ALIGN_PARAGRAPH.LEFT,
                "右对齐": WD_ALIGN_PARAGRAPH.RIGHT
            }
            target_align = align_map.get(options.get("alignment"), WD_ALIGN_PARAGRAPH.CENTER)
            
            page_protect = options.get("page_protection", False)
            
            try:
                section = doc.sections[0]
                available_width = section.page_width - section.left_margin - section.right_margin
                target_emu = int(available_width * options.get("scale_ratio", 0.9))
            except Exception as e:
                self.log(f"获取页面设置失败: {str(e)}")
                return None

            unique_imgs = {os.path.join(img_dir, f) for f in matching_map.values() if f and f != "无"}
            processed_paths_map = self.threaded_preprocess(unique_imgs)

            for para in doc.paragraphs:
                if not self._is_running: 
                    break
                
                if para.style.name.startswith("Heading"):
                    title = para.text
                    img_name = matching_map.get(title)
                    
                    if img_name and img_name != "无":
                        img_path = os.path.join(img_dir, img_name)
                        final_path = processed_paths_map.get(img_path, img_path)
                        
                        if options.get("position") == "标题下方":
                            from docx.oxml.shared import OxmlElement
                            from docx.text.paragraph import Paragraph
                            from docx.oxml.ns import qn
                            
                            new_p = OxmlElement("w:p")
                            para._element.addnext(new_p)
                            new_para = Paragraph(new_p, para._parent)
                            
                            pPr = new_para._element.get_or_add_pPr()
                            ind = pPr.get_or_add_ind()
                            for attr in ['w:firstLine', 'w:left', 'w:right', 'w:firstLineChars', 'w:leftChars', 'w:rightChars']:
                                ind.set(qn(attr), '0')
                            
                            fmt = new_para.paragraph_format
                            fmt.alignment = target_align
                            fmt.space_before = 0
                            fmt.space_after = 0
                            
                            run = new_para.add_run()
                            run.add_picture(final_path, width=Emu(target_emu))
                        else:
                            from docx.oxml.ns import qn
                            fmt = para.paragraph_format
                            fmt.alignment = target_align
                            
                            pPr = para._element.get_or_add_pPr()
                            ind = pPr.get_or_add_ind()
                            for attr in ['w:firstLine', 'w:left', 'w:right', 'w:firstLineChars', 'w:leftChars', 'w:rightChars']:
                                ind.set(qn(attr), '0')
                            
                            run = para.add_run()
                            run.add_text(" ")
                            run.add_picture(final_path, width=Emu(target_emu))
                        
                        if page_protect:
                            para.paragraph_format.keep_with_next = True

            filename, ext = os.path.splitext(doc_path)
            basename = os.path.basename(filename)

            prefix = options.get("rename_prefix", "")
            suffix = options.get("rename_suffix", "_output")
            output_dir = options.get("output_dir")

            if prefix:
                new_basename = f"{prefix}{basename}{suffix}{ext}"
            else:
                new_basename = f"{basename}{suffix}{ext}"

            if output_dir:
                output_path = os.path.join(output_dir, new_basename)
            else:
                output_path = os.path.join(os.path.dirname(filename), new_basename)
            
            try:
                doc.save(output_path)
                return output_path
            except PermissionError as e:
                self.log(f"保存文件失败（权限不足）: {str(e)}")
                return None
            except Exception as e:
                self.log(f"保存文件时出错: {str(e)}")
                return None

        except Exception as e:
            self.log(f"处理文档时出错: {str(e)}")
            logger.exception("处理文档时发生异常")
            return None
        finally:
            self.cleanup()
            self._is_running = False
