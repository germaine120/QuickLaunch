#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
快捷启动工具 - Python 3.9版
作者: MiniMax Agent
版本: 1.0.10
"""
import os
import sys

# 手动设置Tcl/Tk库路径
# tcl_path = "D:/Python3.9/tcl/tcl8.6"
# tk_path = "D:/Python3.9/tcl/tk8.6"

# if os.path.exists(tcl_path) and os.path.exists(tk_path):
#    os.environ['TCL_LIBRARY'] = tcl_path
#    os.environ['TK_LIBRARY'] = tk_path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import json
import subprocess
import threading
import time
import ctypes
from pathlib import Path
from typing import List, Dict, Optional

DEBUG = True  # 发布版本设为False
def debug_print(message):
    """条件调试打印函数"""
    if DEBUG:
        print(message)


def resource_path(relative_path: str) -> str:
    """获取资源文件的绝对路径，兼容 PyInstaller 单文件打包（-F 模式）。
    打包后临时目录将不同，必须经过此函数获取真实路径。
    """
    try:
        # PyInstaller 将展开的临时目录存入 sys._MEIPASS
        base_path = sys._MEIPASS  # type: ignore[attr-defined]
    except AttributeError:
        # 馨动调试时，使用脚本所在目录
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)


# 懒加载模块（仅在需要时导入）
# 定义全局标记，避免重复导入
has_imported_psutil = False
has_imported_pil = False
psutil = None
Image = None
ImageTk = None

# 尝试导入pywin32以获得更好的Windows支持
HAS_WIN32 = False
try:
    import win32gui
    import win32con
    import pythoncom
    import win32clipboard

    # 预导入win32com相关模块
    try:
        import win32com.client
    except ImportError:
        pass

    HAS_WIN32 = True
except ImportError:
    debug_print("未找到pywin32模块，将使用标准功能")

# Python 3.9兼容性检查
if sys.version_info < (3, 9):
    debug_print("错误: 此程序需要Python 3.9或更高版本")
    sys.exit(1)

# 为Windows任务栏设置应用程序ID（尽早设置）
if HAS_WIN32 and sys.platform == 'win32':
    try:
        import ctypes
        # 使用固定的应用程序ID
        myappid = 'com.quicklaunch.rocket.tool.vpnlauncher.1.0.10'
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
        debug_print("成功设置应用程序ID")
    except Exception as e:
        debug_print(f"设置应用程序ID时出错: {e}")


class VPNConfig:
    """VPN配置数据类"""

    def __init__(self, name: str, path: str, icon: str = "🌐",
                 args: str = "", working_dir: str = "", vpn_type: str = "其它工具"):
        self.id = self._generate_id(name)
        self.name = name
        self.path = path
        self.icon = icon
        self.args = args
        self.working_dir = working_dir
        self.vpn_type = vpn_type
        self.running = False

    def _generate_id(self, name: str) -> str:
        """生成唯一ID"""
        import re
        clean_name = re.sub(r'[^\w]', '', name.lower().replace(' ', ''))
        return clean_name or f"vpn_{id(self)}"

    def to_dict(self) -> Dict:
        """转换为字典格式"""
        return {
            'id': self.id,
            'name': self.name,
            'path': self.path,
            'icon': self.icon,
            'args': self.args,
            'working_dir': self.working_dir,
            'vpn_type': self.vpn_type,
            'running': self.running
        }

    @classmethod
    def from_dict(cls, data: Dict) -> 'VPNConfig':
        """从字典创建实例"""
        try:
            # 确保name字段存在
            name = data.get('name', 'Unknown_VPN')
            path = data.get('path', '')

            config = cls(name, path, data.get('icon', '🌐'),
                         data.get('args', ''), data.get('working_dir', ''),
                         data.get('vpn_type', '其它工具'))

            # 如果JSON中有id字段，直接使用，否则使用生成的id
            if 'id' in data:
                config.id = data['id']

            config.running = data.get('running', False)
            return config
        except Exception as e:
            # 捕获任何异常，返回一个默认配置
            debug_print(f"解析配置项时出错: {e}, 数据: {data}")
            # 创建一个默认配置以避免程序崩溃
            default_config = cls('Error_Config', '', '❌')
            return default_config


class ConfigManager:
    """配置管理器 - 迁移至 AppData 隐藏目录"""

    def __init__(self, config_file: str = "configs.json"):
        # ── 终极优化：配置文件迁移至 AppData ──
        appdata_path = os.getenv('APPDATA')
        if not appdata_path:
            # 备选方案：如果是 Linux 或环境异常，使用当前目录
            self.db_dir = os.path.dirname(os.path.abspath(__file__))
        else:
            self.db_dir = os.path.join(appdata_path, "QuickLaunchTool")
        
        # 确保存储目录存在
        if not os.path.exists(self.db_dir):
            try:
                os.makedirs(self.db_dir, exist_ok=True)
                debug_print(f"[调试] 创建存储目录: {self.db_dir}")
            except Exception as e:
                debug_print(f"[错误] 创建目录失败: {e}")
                self.db_dir = os.path.dirname(os.path.abspath(__file__))

        self.config_file = os.path.join(self.db_dir, config_file)
        self.configs: List[VPNConfig] = []

    def load_configs(self) -> List[VPNConfig]:
        """优化的配置加载方法"""
        try:
            if not os.path.exists(self.config_file):
                return []  # 文件不存在时直接返回空列表

            # 使用with语句确保文件正确关闭
            with open(self.config_file, 'r', encoding='utf-8') as f:
                # 快速检查文件大小，如果过大则可能有问题
                if os.path.getsize(self.config_file) > 512 * 1024:  # 512KB限制
                    return []

                data = json.load(f)

                # 快速类型检查
                if not isinstance(data, list):
                    return []

                # 批量处理配置
                self.configs = []
                for item in data:
                    if isinstance(item, dict):
                        try:
                            config = VPNConfig.from_dict(item)
                            self.configs.append(config)
                        except:
                            pass  # 跳过无效配置，继续处理下一个

                return self.configs
        except:
            # 静默失败，返回空列表，避免启动时弹窗
            return []

    @staticmethod
    def clean_string(s):
        """清理字符串，移除无效的UTF-8代理字符"""
        if not s:
            return s
        try:
            # 编码为UTF-8，忽略无效字符
            return s.encode('utf-8', 'surrogatepass').decode('utf-8')
        except:
            # 备用方案：移除所有代理字符
            import re
            return re.sub(r'[\ud800-\udfff]', '', s)

    def save_configs(self, configs: List[VPNConfig]) -> bool:
        """保存配置"""
        try:
            # 准备数据并清理每个字段中的无效字符
            data = []
            for config in configs:
                config_dict = config.to_dict()
                # 清理每个字段中的无效字符
                for key, value in config_dict.items():
                    if isinstance(value, str):
                        # 使用self调用静态方法
                        config_dict[key] = self.clean_string(value)
                data.append(config_dict)

            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            messagebox.showerror("错误", f"保存配置失败: {e}")
            return False

    def add_config(self, config: VPNConfig) -> bool:
        """添加配置"""
        # 检查是否已存在同名配置
        for existing in self.configs:
            if existing.name == config.name:
                if not messagebox.askyesno("确认", f"已存在同名配置 '{config.name}'，是否替换？"):
                    return False
                existing.config = config
                return self.save_configs(self.configs)

        self.configs.append(config)
        return self.save_configs(self.configs)

    def delete_config(self, config_id: str) -> bool:
        """删除配置"""
        self.configs = [c for c in self.configs if c.id != config_id]
        return self.save_configs(self.configs)

    def get_config(self, config_id: str) -> Optional[VPNConfig]:
        """获取配置"""
        for config in self.configs:
            if config.id == config_id:
                return config
        return None


class FileDropTarget:
    """Windows文件拖放目标类"""

    def __init__(self, gui):
        self.gui = gui

    def DragEnter(self, hwnd, obj, keys, x, y):
        # 接受任何拖放的文件
        return pythoncom.S_OK

    def DragOver(self, hwnd, obj, keys, x, y):
        # 继续接受拖放
        return pythoncom.S_OK

    def Drop(self, hwnd, obj, keys, x, y):
        try:
            # 获取拖放的文件列表
            file_list = []
            # 正确使用DragQueryFile
            for i in range(obj.GetDragDropInfo().GetNumFiles()):
                file_path = obj.GetDragDropInfo().GetFile(i)
                file_list.append(file_path)

            # 处理第一个文件
            if file_list:
                self.gui._handle_dropped_file(file_list[0])
            return pythoncom.S_OK
        except Exception as e:
            debug_print(f"拖放处理错误: {e}")
            return pythoncom.E_FAIL


class VPNLauncherGUI:
    """VPN启动器主界面"""

    def __init__(self):
        # 创建主窗口
        self.root = tk.Tk()
        self.config_manager = ConfigManager()
        self.running_processes = {}
        self.selected_config = None
        self.current_filter_type = "全部"
        self.drop_area = None
        self.icon_photo = None

        # 添加锁初始化
        self.config_lock = threading.Lock()

        # 初始化进程检查相关的标志属性
        self._checking_processes = False
        self._force_check = False

        # 关键优化：先设置UI，再加载数据
        self.setup_ui()

        # 延迟加载配置和启动后台检查
        self.root.after(100, self._delayed_init)

    def _delayed_init(self):
        """延迟初始化耗时操作"""
        # 快速加载配置（不检查进程）
        self.config_manager.load_configs()

        # 快速显示UI
        self.refresh_vpn_list_ui_only()

        # 更新类型筛选选项
        self.update_type_filter_options()

        # 启动后台进程检查
        self.start_background_process_check()

        # 设置拖放功能
        self.setup_drag_and_drop()

    def _setup_windows_taskbar(self):
        """设置Windows任务栏属性"""
        if not HAS_WIN32 or sys.platform != 'win32':
            return

        try:
            # 一次性设置应用程序ID
            myappid = 'com.quicklaunch.rocket.tool.vpnlauncher.1.0.10'
            try:
                import ctypes
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
            except:
                pass

            # 简化窗口句柄获取逻辑
            hwnd = None
            try:
                hwnd = win32gui.FindWindow(None, self.root.title())
            except:
                pass

            if hwnd:
                # 设置窗口标题
                win32gui.SetWindowText(hwnd, "快捷启动工具")

                # 只在需要时加载图标（已在_setup_icon中设置）
                pass

        except Exception as e:
            debug_print(f"设置Windows任务栏属性出错: {e}")

    # 4. 添加只刷新UI的方法
    def refresh_vpn_list_ui_only(self):
        """只刷新UI，不执行进程检查"""
        # 清空现有项目
        for item in self.vpn_tree.get_children():
            self.vpn_tree.delete(item)

        # 快速添加配置项
        for config in self.config_manager.configs:
            status_text = "🟢 运行中" if config.running else "⚪ 未运行"
            icon = getattr(config, 'icon', '🌐')
            vpn_type = getattr(config, 'type', getattr(config, 'vpn_type', '其它工具'))

            self.vpn_tree.insert("", tk.END, values=(
                icon, config.name, vpn_type, status_text
            ), tags=(config.id,))

        # 更新状态栏
        self.update_status(f"已加载 {len(self.config_manager.configs)} 个配置")

    def start_background_process_check(self):
        # 初始化必要的标志
        self._checking_processes = False
        self._force_check = False

        # 执行一次初始检查以获取当前状态
        if not self._checking_processes:
            self._checking_processes = True
            thread = threading.Thread(target=self._do_check_processes)
            thread.daemon = True
            thread.start()

    def _do_check_processes(self):
        """优化的进程检查方法（合并并简化）"""
        debug_print("[调试] 开始在后台检查程序进程状态...")
        global has_imported_psutil, psutil

        running_processes = set()

        try:
            # 仅在需要时导入psutil
            if not has_imported_psutil:
                try:
                    import psutil
                    has_imported_psutil = True
                except ImportError:
                    pass

            if has_imported_psutil:
                # 使用psutil获取进程列表（更高效）
                for proc in psutil.process_iter(['name']):  # 只获取name，更快
                    try:
                        process_name = proc.info['name'].lower()
                        running_processes.add(process_name)
                    except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
                        pass
            else:
                # 备用方案：使用tasklist，但减少处理
                result = subprocess.run('tasklist /FO CSV /NH', shell=True,
                                        capture_output=True, text=True, timeout=3)  # 减少超时

                for line in result.stdout.strip().split('\n'):
                    if line.strip():
                        parts = line.split(',')
                        if parts:
                            process_name = parts[0].strip('"').lower()
                            running_processes.add(process_name)
        except Exception as e:
            debug_print(f"[错误] 获取进程列表时出错: {str(e)}")
            running_processes = set()  # 出错时使用空集合，避免崩溃

        # 更新配置状态（简化版）
        for config in self.config_manager.configs:
            try:
                exe_path = config.path.strip('"') if hasattr(config, 'path') else ''
                exe_name = os.path.basename(exe_path).lower() if exe_path else ''
                config.running = (exe_name in running_processes) or \
                                 (hasattr(config, 'process_name') and \
                                  config.process_name.lower() in running_processes)
            except Exception:
                config.running = False

        # 重置标志并刷新UI
        self._checking_processes = False

        # 使用简单的UI刷新
        def safe_refresh():
            try:
                if not self._force_check:
                    self._refresh_ui_only()
                else:
                    self._force_check = False
                    self._refresh_ui_with_filters()
            except Exception as e:
                debug_print(f"[错误] 刷新UI时出错: {str(e)}")

        #self.root.after(0, safe_refresh)

        # 直接调度下一次检查，避免通过中间方法
        #self.root.after(5000, self._start_next_check)

    def _start_next_check(self):
        """启动下一次进程检查"""
        if not self._checking_processes:
            self._checking_processes = True
            thread = threading.Thread(target=self._do_check_processes)
            thread.daemon = True
            thread.start()

    def _refresh_ui_only(self):
        # 保存当前选中的配置ID
        selected_items = self.vpn_tree.selection()
        selected_config_id = None
        if selected_items:
            selected_config_id = self.vpn_tree.item(selected_items[0], "tags")[0]

        # 清空Treeview
        for item in self.vpn_tree.get_children():
            self.vpn_tree.delete(item)

        # 获取当前的筛选条件
        filter_type = self.filter_type_var.get()
        status_filter = self.filter_status_var.get()

        filtered_configs = []

        # 添加所有符合条件的配置到Treeview
        for config in self.config_manager.configs:
            if self.current_filter_type == "全部" or \
                    (hasattr(config, 'vpn_type') and config.vpn_type == self.current_filter_type):
                filtered_configs.append(config)

        # 显示筛选后的配置
        for config in filtered_configs:
            status = "🟢 运行中" if config.running else "⚪ 未运行"
            icon = config.icon if hasattr(config, 'icon') else "🌐"
            self.vpn_tree.insert('', 'end', values=(icon, config.name, config.vpn_type, status))

        # 更新状态信息
        running_count = sum(1 for config in self.config_manager.configs if config.running)
        total_count = len(self.config_manager.configs)
        self.update_status(f"Running: {running_count}/{total_count}")

    def setup_drag_and_drop(self):
        """设置文件拖放支持（右键菜单仅限快速添加区域）"""
        try:
            # 创建右键菜单（在 create_drop_area 之前初始化，避免绑定时引用未定义）
            self.right_click_menu = tk.Menu(self.root, tearoff=0)
            self.right_click_menu.add_command(label="粘贴路径", command=self._paste_from_clipboard)

            # 创建拖放区域（内部已绑定右键事件，见 create_drop_area）
            self.drop_area = self.create_drop_area()
            # ── 关键修复：移除 sticky=(N,S)，防止 drop_area 被垂直拉伸占据大量高度 ──
            self.drop_area.grid(row=3, column=0, columnspan=2,
                                sticky=(tk.W, tk.E), pady=(5, 5))

            # 为拖放区域添加左键点击提示
            self.drop_area.bind("<Button-1>", self._show_copy_paste_hint)

            # ── 全局拦截：禁用其他所有区域的右键事件 ──
            # 对 root 绑定一个空处理器，并通过 return "break" 阻断冒泡
            def _block_context_menu(event):
                return "break"  # 阻止事件继续传播

            self.root.bind("<Button-3>", _block_context_menu)
            # 对 Treeview 也单独拦截（Treeview 事件不总是冒泡到 root）
            self.vpn_tree.bind("<Button-3>", _block_context_menu)

            # 为拖放区域添加粘贴快捷键支持
            self.drop_area.bind_all("<Control-v>", lambda e: self._paste_from_clipboard())
            self.drop_area.bind_all("<Control-V>", lambda e: self._paste_from_clipboard())

            self.update_status("提示: 请复制文件路径后右键点击粘贴，或使用 Ctrl+V")
        except Exception as e:
            debug_print(f"设置拖放功能时出错: {e}")

    def create_drop_area(self):
        """创建一个精简的快速添加区域（高度已压缩至 ~15% 窗口高度）"""
        drop_frame = ttk.LabelFrame(
            self.root,
            text="📂 快速添加配置",
            padding=(10, 5)  # 水平10、垂直5，大幅压缩内边距
        )

        # 提示文本居中显示
        hint_text = "右键点击此区域 → 粘贴路径\n支持 .exe  .bat  .cmd  .lnk"
        hint_label = ttk.Label(
            drop_frame,
            text=hint_text,
            font=("Microsoft YaHei", 10),
            foreground="#666666",
            anchor="center",
            justify="center"
        )
        hint_label.pack(expand=True, fill=tk.BOTH)

        # 为子组件也绑定右键和左键点击提示
        hint_label.bind("<Button-3>", self._show_context_menu)
        hint_label.bind("<Button-1>", self._show_copy_paste_hint)
        
        # 绑定粘贴事件到此区域
        drop_frame.bind("<Control-v>", lambda e: self._paste_from_clipboard())
        drop_frame.bind("<Control-V>", lambda e: self._paste_from_clipboard())
        hint_label.bind("<Control-v>", lambda e: self._paste_from_clipboard())
        hint_label.bind("<Control-V>", lambda e: self._paste_from_clipboard())

        return drop_frame


    def _show_context_menu(self, event):
            """显示右键菜单"""
            try:
                self.right_click_menu.post(event.x_root, event.y_root)
            except Exception as e:
                debug_print(f"显示右键菜单时出错: {e}")

    def show_right_click_menu(self, event):
        """显示右键菜单 - v7.0：已废弃全局右键，该函数仅受 drop_area 调用（如果有的话）或移除"""
        return "break"

    def _show_copy_paste_hint(self, event):
        """显示复制粘贴提示"""
        self._flash_drop_area()
        messagebox.showinfo("提示", "请复制文件路径后，在此区域右键点击选择'粘贴路径'\n或者直接使用 Ctrl+V 快捷键")

    def _flash_drop_area(self, color="#4CAF50"):
        """拖放区域闪烁反馈"""
        if not self.drop_area:
            return
            
        original_style = self.drop_area.cget("style")
        
        # 创建一个临时样式用于闪烁
        style = ttk.Style()
        style.configure("Flash.TLabelFrame", bordercolor=color, borderwidth=3)
        
        def set_style(s):
            try:
                self.drop_area.configure(style=s)
            except:
                pass
                
        set_style("Flash.TLabelFrame")
        # 200ms 后恢复
        self.root.after(200, lambda: set_style(original_style))

    def _paste_from_clipboard(self):
        """从剪贴板粘贴文件路径"""
        try:
            file_path = self._get_path_from_clipboard()

            if file_path and os.path.exists(file_path):
                self._flash_drop_area()
                self._handle_dropped_file(file_path)
            else:
                self.update_status("剪贴板中没有有效的文件路径")
                messagebox.showinfo("提示", "剪贴板中没有有效的文件路径\n请先复制一个文件的路径")
        except Exception as e:
            debug_print(f"粘贴路径时出错: {e}")
            self.update_status("粘贴路径时出错")
            messagebox.showerror("错误", f"粘贴路径时出错: {e}")

    def _get_path_from_clipboard(self):
        """从剪贴板获取文件路径"""
        try:
            # 尝试使用pywin32获取剪贴板内容
            if HAS_WIN32:
                try:
                    win32clipboard.OpenClipboard()
                    data = win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT)
                    win32clipboard.CloseClipboard()
                    return self._clean_path(data)
                except:
                    # 如果pywin32方法失败，尝试使用tkinter
                    pass

            # 使用tkinter获取剪贴板内容
            data = self.root.clipboard_get()
            return self._clean_path(data)
        except Exception:
            # 如果剪贴板为空或无法访问，返回None
            return None

    def _clean_path(self, path):
        """清理路径字符串"""
        # 移除路径前后的引号和空格
        path = path.strip()
        # 移除可能的引号
        if (path.startswith('"') and path.endswith('"')) or \
                (path.startswith("'") and path.endswith("'")):
            path = path[1:-1].strip()
        return path


    def _handle_dropped_file(self, file_path):
        """处理粘贴的文件路径，支持快捷方式(.lnk)"""
        try:
            # 检查是否为快捷方式文件
            is_shortcut = file_path.lower().endswith('.lnk')

            # 如果是快捷方式，尝试解析获取真实路径
            if is_shortcut:
                real_path = self._resolve_shortcut(file_path)
                if real_path:
                    file_path = real_path
                else:
                    messagebox.showwarning("警告", "无法解析快捷方式文件")
                    return

            # 验证文件类型（包括快捷方式和可执行文件）
            valid_extensions = (".exe", ".bat", ".cmd")
            if not file_path.lower().endswith(valid_extensions):
                messagebox.showwarning("警告", "只支持可执行文件(.exe, .bat, .cmd)")
                return

            # 从文件路径提取信息
            file_name = os.path.basename(file_path)
            display_name = os.path.splitext(file_name)[0]  # 不带扩展名的文件名

            # 创建VPNConfig对象
            new_config = VPNConfig(
                name=display_name,
                path=file_path,
                vpn_type=""
            )

            # 创建新的配置对话框，并传递VPNConfig对象
            dialog = ConfigDialog(self.root, "添加VPN配置", new_config)

            # 显示对话框
            if dialog.result:
                # 关键修复：添加配置到配置管理器
                if self.config_manager.add_config(dialog.result):
                    # 配置已添加，刷新列表
                    self.load_configs()
                    self.refresh_vpn_list()
                    self.update_status(f"已添加新配置: {dialog.result.name}")
                else:
                    self.update_status("添加配置失败")
                    messagebox.showwarning("警告", "添加配置失败")
        except Exception as e:
            debug_print(f"处理文件时出错: {e}")
            messagebox.showerror("错误", f"处理文件时出错: {e}")

    def _resolve_shortcut(self, lnk_path):
        """解析Windows快捷方式(.lnk)文件，获取真实目标路径"""
        try:
            # 检查是否有pywin32库
            if HAS_WIN32:
                try:
                    # 使用win32com.client解析快捷方式
                    import win32com.client
                    shell = win32com.client.Dispatch("WScript.Shell")
                    shortcut = shell.CreateShortCut(lnk_path)
                    target_path = shortcut.Targetpath

                    # 验证目标文件是否存在
                    if os.path.exists(target_path):
                        return target_path
                    else:
                        debug_print(f"快捷方式指向的目标文件不存在: {target_path}")
                        return None
                except Exception as e:
                    debug_print(f"使用pywin32解析快捷方式失败: {e}")
                    # 尝试使用备用方法

            # 备用方法：读取.lnk文件的二进制内容尝试提取路径
            try:
                with open(lnk_path, 'rb') as f:
                    content = f.read()

                # 查找路径的偏移量（简化方法，可能不总是有效）
                # 在.lnk文件中，路径通常在特定位置开始
                path_start = 0x14  # 通常的起始位置
                if len(content) > path_start:
                    # 尝试提取Unicode字符串
                    path_bytes = content[path_start:]
                    # 找到第一个null字符对
                    null_pos = path_bytes.find(b'\x00\x00')
                    if null_pos > 0:
                        # 提取Unicode路径并解码
                        path = path_bytes[:null_pos].decode('utf-16le', errors='ignore')
                        # 清理路径
                        path = path.strip()
                        if os.path.exists(path):
                            return path
            except Exception as e:
                debug_print(f"备用方法解析快捷方式失败: {e}")

            # 如果所有方法都失败，尝试从剪贴板内容中提取
            clipboard_content = self._get_path_from_clipboard()
            if clipboard_content and os.path.exists(clipboard_content):
                return clipboard_content

            return None
        except Exception as e:
            debug_print(f"解析快捷方式时出错: {e}")
            return None

    # 修改setup_ui方法，移除拖放区域创建
    def setup_ui(self):
        """设置界面"""
        self.root.title("快捷启动工具")
        # v10.0：移除硬编码几何尺寸，允许 Tkinter 根据内容（特别是 Treeview height=10）自动计算精准对齐高度
        # self.root.geometry("620x620") 
        self.root.resizable(True, True)
        # 设置最小宽度确保美观
        self.root.minsize(580, 500)

        # ── 布局重构 v9.1：根级拉伸权重强制分配 ──
        self.root.grid_rowconfigure(0, weight=1)
        self.root.grid_columnconfigure(0, weight=1)

        # 简化图标设置，专注于使用icon.ico
        self._setup_icon()

        # 设置Windows任务栏图标（只在Windows系统上执行）
        if sys.platform == 'win32':
            self._setup_windows_taskbar()

        # 创建自定义样式
        style = ttk.Style()
        # 为高亮拖放区域创建样式
        style.configure("Highlight.TLabelFrame", bordercolor="#4CAF50", borderwidth=2)

        # 主容器
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 配置列权重
        main_frame.columnconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        # ── 布局重构 v8.0：终极垂直拉伸策略 ──
        # 配置行权重：强制所有剩余高度 100% 分配给 row 1 (配置列表区)
        main_frame.rowconfigure(0, weight=0)   # 标题区：固定高度
        main_frame.rowconfigure(1, weight=100) # 列表区：核心拉伸组件 (Expanding)
        main_frame.rowconfigure(2, weight=0)   # 操作控制：固定高度
        main_frame.rowconfigure(3, weight=0)   # 快速添加/提示：固定高度


        # 标题区域
        self.create_header(main_frame)

        # VPN列表区域
        self.create_vpn_list_area(main_frame)

        # 控制按钮区域
        self.create_control_area(main_frame)

        # 状态栏
        self.create_status_bar()

        # 窗口关闭事件
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def _setup_icon(self):
        """设置窗口图标"""
        try:
            # 简化图标查找逻辑
            icon_path = None
            # 获取当前脚本所在目录
            base_dir = os.path.dirname(os.path.abspath(__file__))
            # 按优先级查找
            possible_paths = [
                # 1. 脚本目录下的 images/icon.ico
                os.path.join(base_dir, "images", "icon.ico"), 
                # 2. 当前工作目录下的 images/icon.ico
                os.path.join(os.getcwd(), "images", "icon.ico"),
                # 3. 兜底：如果不在 images 里，看下根目录有没有
                os.path.join(base_dir, "icon.ico")
            ]

            # 检查是否在PyInstaller环境中
            if hasattr(sys, '_MEIPASS'):
                possible_paths.insert(0, os.path.join(sys._MEIPASS, "images", "icon.ico"))
                possible_paths.insert(1, os.path.join(sys._MEIPASS, "icon.ico"))

            # 只尝试存在的图标文件
            for path in possible_paths:
                if os.path.exists(path):
                    icon_path = path
                    break

            # 如果找到图标，尝试设置
            if icon_path:
                try:
                    # 先使用简单的iconbitmap方法设置图标
                    self.root.iconbitmap(icon_path)

                    # 异步加载PIL图标，避免阻塞主线程
                    def load_pil_icon():
                        global has_imported_pil
                        try:
                            if not has_imported_pil:
                                from PIL import Image, ImageTk
                                has_imported_pil = True

                                # 只创建32x32尺寸的图标
                                img = Image.open(icon_path)
                                resized_img = img.resize((32, 32), Image.LANCZOS)
                                photo = ImageTk.PhotoImage(resized_img)
                                self.root.iconphoto(True, photo)
                                self.icon_photo = photo
                        except ImportError:
                            pass  # PIL不可用，使用默认图标
                        except Exception as e:
                            debug_print(f"[错误] 使用PIL设置图标失败: {str(e)}")

                    # 延迟执行PIL图标的加载
                    self.root.after(100, load_pil_icon)

                except Exception as e:
                    # 记录错误但不影响程序运行
                    debug_print(f"[错误] 设置图标失败: {str(e)}")
        except Exception as e:
            debug_print(f"[错误] 执行图标设置时出错: {str(e)}")

    def create_header(self, parent):
        """创建标题区域（极简紧凑版）"""
        header_frame = ttk.Frame(parent)
        # pady 大幅压缩：上0下4，减少标题区占用
        header_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 2))
        header_frame.columnconfigure(1, weight=1)

        # ── 图标修复：使用白色羽毛图标 ──
        icon_label = ttk.Label(header_frame, text="🚀")
        if hasattr(self, 'icon_photo') and self.icon_photo:
             icon_label.configure(image=self.icon_photo)

        # 标题（字号缩为16）
        title_label = ttk.Label(header_frame, text=" 快捷启动工具",
                                font=("Microsoft YaHei", 16, "bold"))
        
        # 布局：水平堆叠
        icon_label.grid(row=0, column=0, sticky=tk.W)
        title_label.grid(row=0, column=1, sticky=tk.W)

        # 版本号内嵌到右侧
        version_label = ttk.Label(header_frame, text="v1.0.11",
                                  font=("Microsoft YaHei", 9),
                                  foreground="#888888")
        version_label.grid(row=0, column=2, sticky=tk.E)

    def create_vpn_list_area(self, parent):
        """创建VPN列表区域（彻底消除留白版）"""
        # 精确规格：10行 × 25px
        ROW_HEIGHT = 25
        VISIBLE_ROWS = 10

        style = ttk.Style()
        style.configure("Treeview", rowheight=ROW_HEIGHT)

        list_container = ttk.Frame(parent)
        # v10.0：统一垂直间距为 5px，开启 NSEW 保证垂直拉伸有效映射到本区域
        # 补偿修正：pady=(5, 2) 释放底部空间，确保第 10 行不被遮挡
        list_container.grid(row=1, column=0, columnspan=2,
                            sticky=(tk.W, tk.E, tk.N, tk.S), pady=(5, 2))
        list_container.columnconfigure(0, weight=1)
        list_container.rowconfigure(0, weight=1) # 关键：配置内部权重

        # ── 标题行 ──
        title_frame = ttk.Frame(list_container)
        title_frame.pack(fill=tk.X, pady=(0, 2))

        # 图标修复：使用白色羽毛
        list_icon = ttk.Label(title_frame, text="📋")
        if hasattr(self, 'icon_photo') and self.icon_photo:
             list_icon.configure(image=self.icon_photo)
        list_icon.pack(side=tk.LEFT)

        list_title = ttk.Label(title_frame, text=" 配置列表",
                               font=("Microsoft YaHei", 12, "bold"))
        list_title.pack(side=tk.LEFT)

        self.refresh_btn = ttk.Button(title_frame, text="🔄刷新",
                                      command=self.refresh_vpn_list,
                                      width=6)
        self.refresh_btn.pack(side=tk.LEFT, padx=(12, 0))

        # ── 筛选行（间距压缩）──
        filter_frame = ttk.Frame(list_container)
        filter_frame.pack(fill=tk.X, pady=(0, 2))
        filter_frame.columnconfigure(1, weight=1)
        
        ttk.Label(filter_frame, text="按类型筛选: ").grid(row=0, column=1, sticky=tk.E, padx=(0, 5))
        self.filter_type_var = tk.StringVar(value="全部")
        self.type_filter_combo = ttk.Combobox(filter_frame, textvariable=self.filter_type_var,
                                              state="readonly", width=15)
        self.type_filter_combo.grid(row=0, column=2, sticky=tk.E, padx=(0, 10))
        self.type_filter_combo.bind("<<ComboboxSelected>>", self.on_filter_change)

        ttk.Label(filter_frame, text="按状态筛选: ").grid(row=0, column=3, sticky=tk.E, padx=(0, 5))
        self.filter_status_var = tk.StringVar(value="全部")
        self.status_filter_combo = ttk.Combobox(filter_frame, textvariable=self.filter_status_var,
                                                state="readonly", width=15)
        self.status_filter_combo['values'] = ["全部", "运行中", "未运行"]
        self.filter_status_var.set("全部")
        self.status_filter_combo.grid(row=0, column=4, sticky=tk.E)
        self.status_filter_combo.bind("<<ComboboxSelected>>", self.on_filter_change)

        # ── VPN列表框架 ──
        # v10.0：极致压缩 LabelFrame 内边距，配合 Treeview height=10 实现精准对齐
        list_frame = ttk.LabelFrame(list_container, text="已保存的配置", padding=(2, 2, 2, 2))
        list_frame.pack(fill=tk.BOTH, expand=True) # 允许在容器内填充
        # 关键：必须配置列权重，否则 Treeview grid sticky=(W,E) 无法生效
        list_frame.columnconfigure(0, weight=1)  # column=0 (Treeview) 可弹性拉伸
        list_frame.rowconfigure(0, weight=1)     # column=0 增加垂直权重控制，使列表框上下填充
        list_frame.columnconfigure(1, weight=0)  # column=1 (滚动条) 固定

        # Treeview：v8.1 恢复 height=10 作为初始展示参考，同时保持 v8.0 的垂直拉伸权重
        columns = ("图标", "名称", "类型", "状态")
        self.vpn_tree = ttk.Treeview(list_frame, columns=columns,
                                     show="headings", height=VISIBLE_ROWS)
        self.vpn_tree.configure(takefocus=True)

        # 设置列标题和宽度：名称列 stretch=True 瀮充剩余宽度
        col_configs = [
            ("图标",   80,  False),   # 图标列固定宽
            ("名称",  150,  True),    # 名称列自动占满剩余宽度
            ("类型",  120,  False),   # 类型列固定宽
            ("状态",  100,  False),   # 状态列固定宽
        ]
        for col, width, stretch in col_configs:
            self.vpn_tree.heading(col, text=col)
            self.vpn_tree.column(col, width=width, stretch=stretch, anchor="center")

        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.vpn_tree.yview)
        self.vpn_tree.configure(yscrollcommand=scrollbar.set)
        # ── 事件绑定（关键！缺少此行导致选中后按钮无法激活） ──
        self.vpn_tree.bind("<Up>", self.on_key_up)
        self.vpn_tree.bind("<Down>", self.on_key_down)
        self.vpn_tree.bind("<<TreeviewSelect>>", self.on_vpn_select)

        self.vpn_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

        # 启用拖拽排序
        self._setup_drag_and_drop()



    # 3. 在类中添加键盘事件处理函数
    def on_key_up(self, event):
        """处理向上箭头键事件"""
        selection = self.vpn_tree.selection()
        if not selection:
            return "break"

        current_item = selection[0]
        items = self.vpn_tree.get_children()
        current_index = items.index(current_item)

        if current_index > 0:
            # 选择上一个项目
            previous_item = items[current_index - 1]
            self.vpn_tree.selection_set(previous_item)
            self.vpn_tree.focus(previous_item)
            self.vpn_tree.see(previous_item)

            # 触发选择事件，更新状态
            self.on_vpn_select(None)

        return "break"

    def on_key_down(self, event):
        """处理向下箭头键事件"""
        selection = self.vpn_tree.selection()
        if not selection:
            return "break"

        current_item = selection[0]
        items = self.vpn_tree.get_children()
        current_index = items.index(current_item)

        if current_index < len(items) - 1:
            # 选择下一个项目
            next_item = items[current_index + 1]
            self.vpn_tree.selection_set(next_item)
            self.vpn_tree.focus(next_item)
            self.vpn_tree.see(next_item)

            # 触发选择事件，更新状态
            self.on_vpn_select(None)

        return "break"

    def _setup_drag_and_drop(self):
        """设置Treeview的拖拽排序功能"""
        self.dragged_item = None

        # 绑定鼠标左键按下事件 - 开始拖拽
        self.vpn_tree.bind("<ButtonPress-1>", self._on_drag_start)
        # 绑定鼠标移动事件 - 拖拽过程
        self.vpn_tree.bind("<B1-Motion>", self._on_drag_motion)
        # 绑定鼠标左键释放事件 - 完成拖拽
        self.vpn_tree.bind("<ButtonRelease-1>", self._on_drag_end)

        # 可选：为拖拽添加视觉提示
        style = ttk.Style()
        style.configure("Treeview", rowheight=25)
        style.configure("Treeview.Item", padding=(5, 2))

    def _on_drag_start(self, event):
        """拖拽开始时触发"""
        # 获取鼠标点击的项目
        item = self.vpn_tree.identify_row(event.y)
        if event.state & 0x4:  # 检查是否按下了Ctrl键
            return  # 如果按下了Ctrl键，不启动拖拽
        if item:
            # 选中被点击的项目
            self.vpn_tree.selection_set(item)
            # 记录被拖拽的项目
            self.dragged_item = item
            # 获取项目的标签（配置ID）
            tags = self.vpn_tree.item(item, "tags")
            if tags:
                self.dragged_config_id = tags[0]
            else:
                self.dragged_config_id = None

    def _on_drag_motion(self, event):
        """拖拽过程中触发"""
        # 如果没有正在拖拽的项目，直接返回
        if not self.dragged_item:
            return

        # 添加节流机制，减少UI更新频率
        current_time = time.time()
        if hasattr(self, '_last_move_time') and (current_time - self._last_move_time) < 0.05:
            return
        self._last_move_time = current_time

        # 获取鼠标当前位置下的项目
        target_item = self.vpn_tree.identify_row(event.y)
        if target_item and target_item != self.dragged_item:
            # 获取目标项目的位置信息
            target_y = self.vpn_tree.bbox(target_item)[1]
            # 如果鼠标在目标项目的上半部分，将拖拽项目移到目标项目前面
            if event.y < target_y + 12:  # 假设行高的一半是12
                self.vpn_tree.move(self.dragged_item, '', self.vpn_tree.index(target_item))
            else:  # 否则移到后面
                self.vpn_tree.move(self.dragged_item, '', self.vpn_tree.index(target_item) + 1)

    def _on_drag_end(self, event):
        """拖拽结束时触发"""
        # 如果没有正在拖拽的项目，直接返回
        if not self.dragged_item:
            return

        # 获取拖拽后的新顺序
        new_order = []
        for item in self.vpn_tree.get_children():
            tags = self.vpn_tree.item(item, "tags")
            if tags:
                new_order.append(tags[0])  # 添加配置ID

        # 如果有新的顺序，更新配置管理器中的配置顺序
        if new_order and len(new_order) == len(self.config_manager.configs):
            # 创建配置ID到配置对象的映射
            config_map = {config.id: config for config in self.config_manager.configs}
            # 按照新的顺序重建配置列表
            reordered_configs = [config_map[config_id] for config_id in new_order if config_id in config_map]
            # 更新配置管理器中的配置列表
            self.config_manager.configs = reordered_configs

            # 修复：使用root.after在主线程执行保存操作，确保线程安全
            def safe_save():
                try:
                    self.config_manager.save_configs(self.config_manager.configs)
                    debug_print(f"[调试] 配置顺序已更新并保存")
                except Exception as e:
                    debug_print(f"[错误] 保存配置时出错: {str(e)}")

            self.root.after(0, safe_save)

        # 重置拖拽状态
        self.dragged_item = None
        self.dragged_config_id = None

    # 添加筛选变更处理方法
    def on_filter_change(self, event):
        """处理筛选条件变更"""
        # 确保正确获取和设置筛选值
        new_type_filter = self.filter_type_var.get()
        current_status = self.filter_status_var.get()

        self.current_filter_type = new_type_filter
        current_status = self.filter_status_var.get()
        debug_print(f"[调试] 筛选条件变更 - 类型: '{self.current_filter_type}', 状态: '{current_status}'")

        # 立即刷新列表
        self.refresh_vpn_list()

    def create_control_area(self, parent):
        """创建控制按钮区域（紧凑内聚版）"""
        # v8.0 统一间距 5px
        control_frame = ttk.LabelFrame(parent, text="操作控制", padding=(5, 5, 5, 5))
        control_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)


        # 第一行按钮（行间距5px）
        button_row1 = ttk.Frame(control_frame)
        button_row1.pack(fill=tk.X, pady=(0, 5))

        # 添加配置按钮（突出显示）
        add_btn = ttk.Button(button_row1, text="➕ 添加配置",
                             command=self.add_config_dialog,
                             style="Accent.TButton")
        add_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 编辑配置按钮
        edit_btn = ttk.Button(button_row1, text="✏️ 编辑配置",
                              command=self.edit_config_dialog)
        edit_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 删除配置按钮
        delete_btn = ttk.Button(button_row1, text="❌️ 删除配置",
                                command=self.delete_config)
        delete_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 添加VPN资源按钮
        resources_btn = ttk.Button(button_row1, text="🔗 VPN资源",
                                   command=self.show_vpn_resources)
        resources_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 导入配置按钮
        import_btn = ttk.Button(button_row1, text="📂 导入配置",
                                command=self.import_configs)
        import_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 导出配置按钮
        export_btn = ttk.Button(button_row1, text="💾 导出配置",
                                command=self.export_configs)
        export_btn.pack(side=tk.LEFT)

        # 第二行按钮
        button_row2 = ttk.Frame(control_frame)
        button_row2.pack(fill=tk.X)

        # 启动选中的VPN按钮
        self.launch_btn = ttk.Button(button_row2, text="🚀 启动程序",
                                     command=self.launch_selected_vpn,
                                     state=tk.DISABLED)
        self.launch_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 停止选中的VPN按钮
        self.stop_btn = ttk.Button(button_row2, text="⏹️ 停止程序",
                                   command=self.stop_selected_vpn,
                                   state=tk.DISABLED)
        self.stop_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 全部停止按钮
        self.stop_all_btn = ttk.Button(button_row2, text="🛑 全部停止",
                                       command=self.stop_all_vpns)
        self.stop_all_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 筛选列表一键开启按钮
        self.launch_filtered_btn = ttk.Button(button_row2, text="▶️ 筛选列表一键开启",
                                              command=self.launch_filtered_vpns)
        self.launch_filtered_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 筛选列表一键停止按钮
        self.stop_filtered_btn = ttk.Button(button_row2, text="⏹️ 筛选列表一键停止",
                                            command=self.stop_filtered_vpns)
        self.stop_filtered_btn.pack(side=tk.LEFT)



    def create_status_bar(self):
        """创建状态栏"""
        self.status_var = tk.StringVar()
        self.status_var.set("就绪 - 点击添加配置开始使用")

        status_bar = ttk.Label(self.root, textvariable=self.status_var,
                               relief=tk.SUNKEN, anchor=tk.W)
        status_bar.grid(row=1, column=0, sticky=(tk.W, tk.E),
                        padx=20, pady=(0, 10))

    def load_configs(self):
        """加载配置并检查VPN运行状态"""
        self.config_manager.load_configs()

        # 在加载配置后检查实际的进程运行状态
        self._do_check_processes()

        # 更新类型筛选选项
        self.update_type_filter_options()

        self.update_status(f"已加载 {len(self.config_manager.configs)} 个配置")

    # 添加更新筛选选项的方法
    def update_type_filter_options(self):
        """更新类型筛选下拉框的选项"""
        # 获取所有唯一的类型（不包含"全部"）
        types = set()
        for config in self.config_manager.configs:
            # 优先检查vpn_type属性（这是ConfigDialog中存储类型的地方）
            if hasattr(config, 'vpn_type') and config.vpn_type:
                types.add(config.vpn_type)
            # 兼容检查type属性
            elif hasattr(config, 'type') and config.type:
                types.add(config.type)

        # 将类型转换为列表并排序
        type_list = sorted(list(types))

        # 在列表前面添加'全部'选项
        type_list.insert(0, "全部")

        # 更新下拉框选项
        self.type_filter_combo['values'] = type_list
        # 如果当前选中的类型仍然在列表中，则保持不变，否则重置为'全部'
        current_type = self.filter_type_var.get()
        if current_type not in type_list:
            self.filter_type_var.set("全部")

    def refresh_vpn_list(self):
        """刷新VPN列表（手动触发时执行）"""
        # 保存当前选中的配置ID
        selected_config_id = None
        selection = self.vpn_tree.selection()
        if selection:
            config_id = self.vpn_tree.item(selection[0], "tags")
            if config_id and config_id[0]:
                selected_config_id = config_id[0]

        # 更新筛选选项
        self.update_type_filter_options()

        # 更新按钮状态
        self.update_launch_buttons()

        # 如果是手动触发，先执行进程检查，然后再刷新UI
        if not self._checking_processes:
            # 设置强制检查标志
            self._force_check = True
            # 立即执行进程检查
            self._checking_processes = True
            thread = threading.Thread(target=self._do_check_processes)
            thread.daemon = True
            thread.start()
        else:
            # 如果已经在检查进程中，直接执行UI刷新
            self._refresh_ui_with_filters()

        # 将实际的列表刷新移到后台线程
        def do_refresh():
            with self.config_lock:
                filtered_configs = self._refresh_ui_with_filters(return_only=True)

            # 在主线程更新UI
            def update_ui():
                # 清空并重新添加项目
                self.vpn_tree.delete(*self.vpn_tree.get_children())

                reselected_item = None
                for config in filtered_configs:
                    status_text = "🟢 运行中" if config.running else "⚪ 未运行"
                    icon = getattr(config, 'icon', '🌐')
                    vpn_type = getattr(config, 'type', getattr(config, 'vpn_type', '其它工具'))

                    item = self.vpn_tree.insert("", tk.END, values=(
                        icon, config.name, vpn_type, status_text
                    ), tags=(config.id,))

                    if selected_config_id and config.id == selected_config_id:
                        reselected_item = item

                # 恢复选中状态
                if reselected_item:
                    self.vpn_tree.selection_set(reselected_item)
                    self.vpn_tree.see(reselected_item)

            self.root.after(0, update_ui)

        thread = threading.Thread(target=do_refresh)
        thread.daemon = True
        thread.start()

    def _refresh_ui_with_filters(self, return_only=False):
        """应用筛选条件并刷新UI，如果return_only为True则只返回筛选后的列表而不刷新UI"""
        # 获取当前筛选条件
        type_filter = self.filter_type_var.get()
        status_filter = self.filter_status_var.get()

        # 快速筛选逻辑
        filtered_configs = []
        for config in self.config_manager.configs:
            # 类型筛选
            type_match = (type_filter == "全部") or \
                         (getattr(config, 'type', getattr(config, 'vpn_type', None)) == type_filter)

            # 状态筛选
            status_match = (status_filter == "全部") or \
                           (status_filter == "运行中" and config.running) or \
                           (status_filter == "未运行" and not config.running)

            if type_match and status_match:
                filtered_configs.append(config)

        if return_only:
            return filtered_configs

        # 保存选中状态
        selected_config_id = None
        selection = self.vpn_tree.selection()
        if selection:
            config_id = self.vpn_tree.item(selection[0], "tags")
            if config_id and config_id[0]:
                selected_config_id = config_id[0]

        # 清空并重新添加项目
        self.vpn_tree.delete(*self.vpn_tree.get_children())  # 使用*展开列表更高效

        reselected_item = None
        for config in filtered_configs:
            status_text = "🟢 运行中" if config.running else "⚪ 未运行"
            icon = getattr(config, 'icon', '🌐')
            vpn_type = getattr(config, 'type', getattr(config, 'vpn_type', '其它工具'))

            item = self.vpn_tree.insert("", tk.END, values=(
                icon, config.name, vpn_type, status_text
            ), tags=(config.id,))

            if selected_config_id and config.id == selected_config_id:
                reselected_item = item

        # 恢复选中状态
        if reselected_item:
            self.vpn_tree.selection_set(reselected_item)
            self.vpn_tree.see(reselected_item)

        # 更新状态文本
        total = len(self.config_manager.configs)
        filtered = len(filtered_configs)
        filter_desc = []
        if type_filter != "全部":
            filter_desc.append(f"类型: {type_filter}")
        if status_filter != "全部":
            filter_desc.append(f"状态: {status_filter}")

        if filter_desc:
            self.update_status(f"共 {total} 个程序配置，筛选结果: {filtered} 个 ({', '.join(filter_desc)})")
        else:
            self.update_status(f"共 {total} 个程序配置")

        return filtered_configs

    def on_vpn_select(self, event):
        """VPN选择事件"""
        selection = self.vpn_tree.selection()

        if selection:
            item = selection[0]
            # 首先尝试通过tags获取配置ID
            config_id = self.vpn_tree.item(item, "tags")

            # 重置selected_config
            self.selected_config = None

            # 通过ID查找配置
            if config_id and config_id[0]:
                for config in self.config_manager.configs:
                    if hasattr(config, 'id') and config.id == config_id[0]:
                        self.selected_config = config
                        break

            # 如果通过ID没找到，尝试通过名称查找
            if not self.selected_config:
                values = self.vpn_tree.item(item, "values")
                if values and len(values) >= 2:
                    config_name = values[1]
                    for config in self.config_manager.configs:
                        if hasattr(config, 'name') and config.name == config_name:
                            self.selected_config = config
                            break
        else:
            self.selected_config = None

        # 更新按钮状态
        self.update_launch_buttons()

    def update_launch_buttons(self):
        """更新启动/停止按钮状态"""
        if self.selected_config:
            if self.selected_config.running:
                # 程序运行中：启动禁用，停止启用
                self.launch_btn.config(state=tk.DISABLED, text="🚀 程序已运行")
                self.stop_btn.config(state=tk.NORMAL)
                # 视觉视觉反馈：禁用状态置为半透明态（如果样式支持）或变灰
            else:
                # 程序未运行：启动启用，停止禁用
                self.launch_btn.config(state=tk.NORMAL, text="🚀 启动程序")
                self.stop_btn.config(state=tk.DISABLED)
        else:
            # 未选中：全部禁用
            self.launch_btn.config(state=tk.DISABLED)
            self.stop_btn.config(state=tk.DISABLED)

    def add_config_dialog(self):
        """添加配置对话框"""
        dialog = ConfigDialog(self.root, "添加程序配置")
        if dialog.result:
            config = dialog.result
            if self.config_manager.add_config(config):
                self.refresh_vpn_list()
                self.update_status(f"已添加配置: {config.name}")
            self.refresh_vpn_list()

    def edit_config_dialog(self):
         """编辑配置对话框"""
         # 首先尝试从Treeview直接获取选中项（不依赖self.selected_config）
         selection = self.vpn_tree.selection()
         config_to_edit = None

         if selection:
            item = selection[0]
            # 尝试通过tags获取配置ID
            config_id = self.vpn_tree.item(item, "tags")
            debug_print(f"[调试] 编辑时获取的配置ID: {config_id}")

            if config_id and config_id[0]:
                # 通过ID查找配置
                for config in self.config_manager.configs:
                    if config.id == config_id[0]:
                        config_to_edit = config
                        break

            # 如果通过ID没找到，尝试通过名称查找
            if not config_to_edit:
                values = self.vpn_tree.item(item, "values")
                debug_print(f"[调试] 编辑时获取的值: {values}")
                if values and len(values) >= 2:
                    config_name = values[1]
                    for config in self.config_manager.configs:
                        if config.name == config_name:
                            config_to_edit = config
                            break

         # 如果还是没有找到配置，显示错误
         if not config_to_edit:
            messagebox.showwarning("警告", "请先选择一个要编辑的配置")
            debug_print("[调试] 无法找到要编辑的配置")
            return

         # 保存到selected_config以便其他地方使用
         self.selected_config = config_to_edit

         # 显示编辑对话框
         dialog = ConfigDialog(self.root, "编辑程序配置", config_to_edit)
         if dialog.result:
            # 更新配置
            index = None
            for i, config in enumerate(self.config_manager.configs):
                if config.id == config_to_edit.id:
                    index = i
                    break

            if index is not None:
                self.config_manager.configs[index] = dialog.result
                self.config_manager.save_configs(self.config_manager.configs)
                self.refresh_vpn_list()
                self.update_status(f"已更新配置: {dialog.result.name}")

    def delete_config(self):
        """删除配置"""
        if not self.selected_config:
            messagebox.showwarning("警告", "请先选择一个要删除的配置")
            return

        config_name = self.selected_config.name
        if messagebox.askyesno("确认删除", f"确定要删除配置 '{config_name}' 吗？"):
            self.config_manager.delete_config(self.selected_config.id)
            self.selected_config = None  # 重置选中配置
            self.refresh_vpn_list()  # 确保删除后刷新列表
            self.update_status(f"已删除配置: {config_name}")

    def launch_selected_vpn(self):
        """启动选中的VPN"""
        if not self.selected_config:
            return

        def launch_thread():
            try:
                # 立即禁用启动按钮，提供点击反馈
                self.root.after(0, lambda: self.launch_btn.config(state=tk.DISABLED))
                
                # 更新状态
                self.update_status(f"正在启动 {self.selected_config.name}...")
                debug_print(f"[调试] 开始启动程序: {self.selected_config.name}")

                # 检查文件是否存在
                if not os.path.exists(self.selected_config.path):
                    messagebox.showerror("错误", f"程序文件不存在: {self.selected_config.path}")
                    self.update_status("启动失败：文件不存在")
                    debug_print(f"程序文件不存在: {self.selected_config.path}")
                    return

                # 构建命令
                cmd = f'"{self.selected_config.path}"'
                if self.selected_config.args:
                    cmd += f" {self.selected_config.args}"

                debug_print(f"[调试] 构建命令: {cmd}")

                # 启动进程
                if self.selected_config.working_dir and os.path.exists(self.selected_config.working_dir):
                    process = subprocess.Popen(cmd, cwd=self.selected_config.working_dir)
                else:
                    process = subprocess.Popen(cmd)

                debug_print(f"[调试] process {process}")
                self.running_processes[self.selected_config.id] = process
                self.selected_config.running = True

                # 更新界面
                self.root.after(0, self.refresh_vpn_list)
                self.update_status(f"{self.selected_config.name} 启动成功")

            except Exception as e:
                error_msg = f"启动失败: {str(e)}"
                messagebox.showerror("启动错误", error_msg)
                debug_print(f"启动失败: {str(e)}")
                # 失败时恢复按钮状态
                self.root.after(0, self.update_launch_buttons)
                self.update_status(error_msg)

        # 在后台线程中启动
        thread = threading.Thread(target=launch_thread, daemon=True)
        thread.start()

    def stop_selected_vpn(self):
        """停止选中的VPN"""
        if not self.selected_config:
            debug_print(f"[调试] 没有选中的配置")
            return

        # 立即锁定按钮，防止重复点击
        self.stop_btn.config(state=tk.DISABLED)
        self.update_status(f"正在停止 {self.selected_config.name}...")

        debug_print(f"[调试] 尝试停止程序: {self.selected_config.name}, ID: {self.selected_config.id}")
        debug_print(f"[调试] 当前running_processes: {list(self.running_processes.keys())}")

        process = None
        try:
            process = self.running_processes.get(self.selected_config.id)
            process_name = None
            # 修复：从配置的path属性中正确提取可执行文件名（适用于外部启动的程序）
            if hasattr(self.selected_config, 'path') and self.selected_config.path:
                # 移除可能的引号并获取可执行文件名
                exe_path = self.selected_config.path.strip('"')
                process_name = os.path.basename(exe_path)
                debug_print(f"[调试] 从path提取进程名: {process_name}")

            # 如果通过path无法获取有效进程名，再尝试其他方法
            if not process_name:
                if hasattr(self.selected_config, 'name'):
                    # 如果没有找到命令，尝试使用配置名称
                    process_name = f"{self.selected_config.name}.exe"
                    debug_print(f"[调试] 尝试使用配置名称作为进程名: {process_name}")

            # 1. 首先尝试通过名称终止（适用于外部启动的程序）
            if process_name:
                try:
                    debug_print(f"[调试] 尝试通过名称终止进程: {process_name}")
                    # 使用/F强制终止，使用/T终止所有相关进程树
                    subprocess.run(f'taskkill /F /T /IM {process_name}', shell=True, timeout=3)
                    debug_print(f"[调试] 成功通过名称终止进程: {process_name}")
                    # 即使是外部启动的程序，终止后也要更新状态
                    self.selected_config.running = False
                    self.refresh_vpn_list()
                    self.update_status(f"{self.selected_config.name} 停止成功")
                    return  # 成功通过名称终止后直接返回
                except Exception as e:
                    debug_print(f"[调试] 通过名称终止进程失败: {str(e)}")

            # 2. 然后尝试通过PID终止（标准方法，适用于工具启动的程序）
            if process:
                # 尝试温和终止
                debug_print(f"[调试] 开始停止进程 {process.pid}")
                self.update_status(f"正在停止 {self.selected_config.name}...")

                # 首先尝试通过Windows任务管理器终止（更可靠）
                try:
                    subprocess.run(f'taskkill /F /PID {process.pid}', shell=True, timeout=2)
                    debug_print(f"[调试] 使用taskkill终止进程 {process.pid}")
                    self.update_status(f"{self.selected_config.name} 停止成功")
                except Exception as e:
                    debug_print(f"[调试] taskkill失败: {str(e)}")

                    # 然后尝试Python的终止方法
                    try:
                        process.terminate()
                        debug_print(f"[调试] 调用terminate()")

                        # 等待进程终止，最多等待3秒
                        process.wait(timeout=3)
                        debug_print(f"[调试] 进程正常终止")
                        self.update_status(f"{self.selected_config.name} 已正常停止")
                    except subprocess.TimeoutExpired:
                        # 如果超时，尝试强制终止
                        debug_print(f"[调试] 终止超时，尝试kill()")
                        self.update_status(f"{self.selected_config.name} 停止超时，尝试强制终止...")
                        try:
                            process.kill()
                            debug_print(f"[调试] 调用kill()")
                        except Exception as e:
                            debug_print(f"[调试] kill失败: {str(e)}")
                    except Exception as e:
                        debug_print(f"[调试] 终止过程异常: {str(e)}")

                # 移除进程记录
                if self.selected_config.id in self.running_processes:
                    del self.running_processes[self.selected_config.id]
                    debug_print(f"[调试] 从running_processes中移除进程")

            # 确保更新状态，无论进程是否成功终止
            self.selected_config.running = False
            debug_print(f"[调试] 设置selected_config.running = False")
            self.refresh_vpn_list()
            debug_print(f"[调试] 刷新程序列表")

        except Exception as e:
            error_msg = f"停止程序失败: {str(e)}"
            debug_print(f"[错误] {error_msg}")
            messagebox.showerror("停止错误", error_msg)
            # 失败时恢复按钮状态
            self.update_launch_buttons()
            # 即使出现异常，也要尝试刷新列表确认最新状态
            self.refresh_vpn_list()

    def refresh_ui(self):
        """刷新UI界面，包括分类列表和配置列表"""
        self.refresh_vpn_list()

    def stop_all_vpns(self):
        """停止所有正在运行的VPN程序"""
        # 检查是否有运行中的程序
        running_configs = [config for config in self.config_manager.configs if config.running]

        if not running_configs:
            messagebox.showinfo("提示", "没有正在运行的程序")
            return

        # 询问用户确认
        if not messagebox.askyesno("确认", f"确定要停止所有{len(running_configs)}个运行中的程序吗？"):
            return

        # 记录成功停止的程序数量
        success_count = 0
        error_count = 0
        error_programs = []

        # 更新状态
        self.update_status(f"正在停止所有{len(running_configs)}个程序...")

        # 遍历所有正在运行的配置并尝试停止它们
        for config in running_configs:
            try:
                debug_print(f"[调试] 尝试停止程序: {config.name}, ID: {config.id}")

                process = None
                if config.id in self.running_processes:
                    process = self.running_processes[config.id]

                process_name = None
                # 从配置的path属性中提取可执行文件名
                if hasattr(config, 'path') and config.path:
                    exe_path = config.path.strip('"')
                    process_name = os.path.basename(exe_path)
                    debug_print(f"[调试] 从path提取进程名: {process_name}")

                # 如果通过path无法获取有效进程名，尝试使用配置名称
                if not process_name and hasattr(config, 'name'):
                    process_name = f"{config.name}.exe"
                    debug_print(f"[调试] 尝试使用配置名称作为进程名: {process_name}")

                # 1. 首先尝试通过名称终止
                name_success = False
                if process_name:
                    try:
                        debug_print(f"[调试] 尝试通过名称终止进程: {process_name}")
                        subprocess.run(f'taskkill /F /T /IM {process_name}', shell=True, timeout=3)
                        debug_print(f"[调试] 成功通过名称终止进程: {process_name}")
                        name_success = True
                    except Exception as e:
                        debug_print(f"[调试] 通过名称终止进程失败: {str(e)}")

                # 2. 如果通过名称终止失败，尝试通过PID终止
                if not name_success and process:
                    try:
                        debug_print(f"[调试] 开始停止进程 {process.pid}")

                        # 尝试通过Windows任务管理器终止
                        try:
                            subprocess.run(f'taskkill /F /PID {process.pid}', shell=True, timeout=2)
                            debug_print(f"[调试] 使用taskkill终止进程 {process.pid}")
                        except Exception as e:
                            debug_print(f"[调试] taskkill失败: {str(e)}")

                            # 尝试Python的终止方法
                            try:
                                process.terminate()
                                debug_print(f"[调试] 调用terminate()")

                                # 等待进程终止，最多等待2秒
                                process.wait(timeout=2)
                                debug_print(f"[调试] 进程正常终止")
                            except subprocess.TimeoutExpired:
                                # 如果超时，尝试强制终止
                                debug_print(f"[调试] 终止超时，尝试kill()")
                                try:
                                    process.kill()
                                    debug_print(f"[调试] 调用kill()")
                                except Exception as e:
                                    debug_print(f"[调试] kill失败: {str(e)}")
                    except Exception as e:
                        debug_print(f"[调试] 终止过程异常: {str(e)}")

                # 移除进程记录
                if config.id in self.running_processes:
                    del self.running_processes[config.id]
                    debug_print(f"[调试] 从running_processes中移除进程: {config.id}")

                # 更新配置状态
                config.running = False
                success_count += 1

            except Exception as e:
                error_msg = f"停止{config.name}失败: {str(e)}"
                debug_print(f"[错误] {error_msg}")
                error_count += 1
                error_programs.append(config.name)

        # 刷新界面
        self.refresh_vpn_list()

        # 显示结果
        result_msg = f"成功停止{success_count}个程序"
        if error_count > 0:
            result_msg += f"，{error_count}个程序停止失败: {', '.join(error_programs)}"

        self.update_status(result_msg)

        if error_count > 0:
            messagebox.showwarning("操作结果", result_msg)
        else:
            messagebox.showinfo("操作结果", result_msg)

    def launch_filtered_vpns(self):
        """启动筛选列表中的所有程序"""
        # 应用当前筛选条件获取筛选后的列表
        filtered_configs = self._refresh_ui_with_filters(return_only=True)

        if not filtered_configs:
            messagebox.showinfo("提示", "筛选列表为空")
            return

        # 筛选出未运行的程序
        stopped_configs = [config for config in filtered_configs if not (config.running or config.id in self.running_processes)]

        if not stopped_configs:
            messagebox.showinfo("提示", "筛选列表中没有未运行状态的程序")
            return

        # 询问用户确认
        if not messagebox.askyesno("确认", f"确定要启动筛选列表中的{len(stopped_configs)}个未运行状态的程序吗？"):
            return

        # 记录成功启动的程序数量
        success_count = 0
        error_count = 0
        error_programs = []

        # 更新状态
        self.update_status(f"正在启动筛选列表中的所有{len(stopped_configs)}个程序...")

        # 遍历筛选后未运行的配置并尝试启动它们
        for config in stopped_configs:
            try:
                debug_print(f"[调试] 尝试启动程序: {config.name}, ID: {config.id}")

                # 检查文件是否存在
                if not os.path.exists(config.path.strip('"')):
                    error_msg = f"文件不存在: {config.path}"
                    debug_print(f"[错误] {error_msg}")
                    error_count += 1
                    error_programs.append(config.name)
                    continue

                # 构建命令行
                cmd = config.path
                if config.args:
                    cmd += f" {config.args}"

                # 设置工作目录
                cwd = os.path.dirname(config.path.strip('"')) if hasattr(config, 'path') and config.path else None

                # 使用线程启动进程
                process = subprocess.Popen(cmd, shell=True, cwd=cwd)

                # 记录进程
                self.running_processes[config.id] = process
                config.running = True

                debug_print(f"[调试] 成功启动程序: {config.name}, PID: {process.pid}")
                success_count += 1

            except Exception as e:
                error_msg = f"启动{config.name}失败: {str(e)}"
                debug_print(f"[错误] {error_msg}")
                error_count += 1
                error_programs.append(config.name)

        # 刷新界面
        self.refresh_vpn_list()

        # 显示结果
        result_msg = f"成功启动{success_count}个程序"
        if error_count > 0:
            result_msg += f"，{error_count}个程序启动失败: {', '.join(error_programs)}"

        self.update_status(result_msg)

        if error_count > 0:
            messagebox.showwarning("操作结果", result_msg)
        else:
            messagebox.showinfo("操作结果", result_msg)

    def stop_filtered_vpns(self):
        """停止筛选列表中的所有程序"""
        # 应用当前筛选条件获取筛选后的列表
        filtered_configs = self._refresh_ui_with_filters(return_only=True)

        if not filtered_configs:
            messagebox.showinfo("提示", "筛选列表为空")
            return

        # 筛选出正在运行的程序
        running_configs = [config for config in filtered_configs if config.running]

        if not running_configs:
            messagebox.showinfo("提示", "筛选列表中没有正在运行的程序")
            return

        # 询问用户确认
        if not messagebox.askyesno("确认", f"确定要停止筛选列表中的所有{len(running_configs)}个运行中的程序吗？"):
            return

        # 记录成功停止的程序数量
        success_count = 0
        error_count = 0
        error_programs = []

        # 更新状态
        self.update_status(f"正在停止筛选列表中的所有{len(running_configs)}个程序...")

        # 遍历筛选后正在运行的配置并尝试停止它们
        for config in running_configs:
            try:
                debug_print(f"[调试] 尝试停止程序: {config.name}, ID: {config.id}")

                process = None
                if config.id in self.running_processes:
                    process = self.running_processes[config.id]

                process_name = None
                # 从配置的path属性中提取可执行文件名
                if hasattr(config, 'path') and config.path:
                    exe_path = config.path.strip('"')
                    process_name = os.path.basename(exe_path)
                    debug_print(f"[调试] 从path提取进程名: {process_name}")

                # 如果通过path无法获取有效进程名，尝试使用配置名称
                if not process_name and hasattr(config, 'name'):
                    process_name = f"{config.name}.exe"
                    debug_print(f"[调试] 尝试使用配置名称作为进程名: {process_name}")

                # 1. 首先尝试通过名称终止
                name_success = False
                if process_name:
                    try:
                        debug_print(f"[调试] 尝试通过名称终止进程: {process_name}")
                        subprocess.run(f'taskkill /F /T /IM {process_name}', shell=True, timeout=3)
                        debug_print(f"[调试] 成功通过名称终止进程: {process_name}")
                        name_success = True
                    except Exception as e:
                        debug_print(f"[调试] 通过名称终止进程失败: {str(e)}")

                # 2. 如果通过名称终止失败，尝试通过PID终止
                if not name_success and process:
                    try:
                        debug_print(f"[调试] 开始停止进程 {process.pid}")

                        # 尝试通过Windows任务管理器终止
                        try:
                            subprocess.run(f'taskkill /F /PID {process.pid}', shell=True, timeout=2)
                            debug_print(f"[调试] 使用taskkill终止进程 {process.pid}")
                        except Exception as e:
                            debug_print(f"[调试] taskkill失败: {str(e)}")

                            # 尝试Python的终止方法
                            try:
                                process.terminate()
                                debug_print(f"[调试] 调用terminate()")

                                # 等待进程终止，最多等待2秒
                                process.wait(timeout=2)
                                debug_print(f"[调试] 进程正常终止")
                            except subprocess.TimeoutExpired:
                                # 如果超时，尝试强制终止
                                debug_print(f"[调试] 终止超时，尝试kill()")
                                try:
                                    process.kill()
                                    debug_print(f"[调试] 调用kill()")
                                except Exception as e:
                                    debug_print(f"[调试] kill失败: {str(e)}")
                    except Exception as e:
                        debug_print(f"[调试] 终止过程异常: {str(e)}")

                # 移除进程记录
                if config.id in self.running_processes:
                    del self.running_processes[config.id]
                    debug_print(f"[调试] 从running_processes中移除进程: {config.id}")

                # 更新配置状态
                config.running = False
                success_count += 1

            except Exception as e:
                error_msg = f"停止{config.name}失败: {str(e)}"
                debug_print(f"[错误] {error_msg}")
                error_count += 1
                error_programs.append(config.name)

        # 刷新界面
        self.refresh_vpn_list()

        # 显示结果
        result_msg = f"成功停止{success_count}个程序"
        if error_count > 0:
            result_msg += f"，{error_count}个程序停止失败: {', '.join(error_programs)}"

        self.update_status(result_msg)

        if error_count > 0:
            messagebox.showwarning("操作结果", result_msg)
        else:
            messagebox.showinfo("操作结果", result_msg)

    def show_vpn_resources(self):
        """显示VPN资源和下载链接对话框"""
        # 需要导入webbrowser模块来打开链接
        import webbrowser

        # 预设的VPN资源列表
        vpn_resources = [
            {"name": "UNIVPN", "url": "https://ygeg1btvdn.feishu.cn/docx/JblbdHkJTosQXFxYxNmcVnvlnwg",
             "desc": "DVB办公网VPN用户手册"},
            {"name": "OCNVPN", "url": "https://ygeg1btvdn.feishu.cn/file/AGmYblkT8oRb2KxbPB4cuys1nqf",
             "desc": "OCN VPN下载地址"},
            {"name": "飞连", "url": "https://zero.opg.cn/download?next=", "desc": "飞连下载地址"}
        ]

        # 创建对话框窗口
        dialog = tk.Toplevel(self.root)
        dialog.title("VPN资源")
        dialog.geometry("600x400")
        dialog.resizable(True, True)

        # 设置对话框居中
        dialog.update_idletasks()
        width = dialog.winfo_width()
        height = dialog.winfo_height()
        x = (dialog.winfo_screenwidth() // 2) - (width // 2)
        y = (dialog.winfo_screenheight() // 2) - (height // 2)
        dialog.geometry(f"{width}x{height}+{x}+{y}")

        # 创建标题标签
        title_label = ttk.Label(dialog, text="VPN资源和下载链接", font=("SimHei", 12, "bold"))
        title_label.pack(pady=10)

        # 创建一个可滚动的框架
        frame = ttk.Frame(dialog)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 创建画布和滚动条
        canvas = tk.Canvas(frame)
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)

        # 配置画布和滚动条
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        # 放置画布和滚动条
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 添加每个VPN资源的信息
        for index, resource in enumerate(vpn_resources):
            # 创建每个VPN资源的框架
            resource_frame = ttk.Frame(scrollable_frame)
            resource_frame.pack(fill=tk.X, pady=8, ipady=5)

            # 添加边框效果
            if index % 2 == 0:
                resource_frame.configure(style="Alternate.TFrame")

            # VPN名称标签
            name_label = ttk.Label(resource_frame, text=resource["name"], font=("SimHei", 10, "bold"))
            name_label.grid(row=0, column=0, sticky=tk.W, padx=5, pady=2)

            # VPN描述标签
            desc_label = ttk.Label(resource_frame, text=resource["desc"], wraplength=400)
            desc_label.grid(row=1, column=0, sticky=tk.W, padx=5, pady=2)

            # 下载链接按钮（可点击打开浏览器）
            """
            url_button = ttk.Button(
                resource_frame,
                text="打开下载链接",
                command=lambda url=resource["url"]: webbrowser.open(url)
            )
            url_button.grid(row=0, column=1, rowspan=2, padx=10, pady=2, sticky=tk.E)
            """

            # URL文本标签（显示实际URL）
            url_label = ttk.Label(
                resource_frame,
                text=resource["url"],
                foreground="blue",
                cursor="hand2"
            )
            url_label.grid(row=2, column=0, columnspan=2, sticky=tk.W, padx=5, pady=2)

            # 为URL标签也添加点击事件
            url_label.bind(
                "<Button-1>",
                lambda e, url=resource["url"]: webbrowser.open(url)
            )

        # 添加关闭按钮
        close_button = ttk.Button(dialog, text="关闭", command=dialog.destroy)
        close_button.pack(pady=10)

    def import_configs(self):
        """导入配置"""
        file_path = filedialog.askopenfilename(
            title="选择配置文件",
            filetypes=[("JSON文件", "*.json"), ("所有文件", "*.*")]
        )

        if file_path:
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    imported_data = json.load(f)

                imported_count = 0
                for item in imported_data:
                    config = VPNConfig.from_dict(item)
                    # 避免ID冲突，生成新ID
                    config.id = config._generate_id(config.name)
                    if self.config_manager.add_config(config):
                        imported_count += 1

                self.refresh_vpn_list()
                messagebox.showinfo("导入完成", f"成功导入 {imported_count} 个配置")
                self.update_status(f"导入完成：{imported_count} 个配置")
            except Exception as e:
                messagebox.showerror("导入错误", f"导入配置失败: {str(e)}")
    def export_configs(self):
        """导出配置到外部文件"""
        file_path = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("JSON文件", "*.json"), ("所有文件", "*.*")]
        )

        if file_path:
            try:
                data = [config.to_dict() for config in self.config_manager.configs]
                with open(file_path, 'w', encoding='utf-8') as f:
                    json.dump(data, f, ensure_ascii=False, indent=2)

                messagebox.showinfo("导出完成", f"配置已保存到: {file_path}")
                self.update_status(f"导出完成：{len(self.config_manager.configs)} 个配置")

            except Exception as e:
                messagebox.showerror("导出错误", f"导出配置失败: {str(e)}")

    def update_status(self, message: str):
        """更新状态栏"""
        self.status_var.set(message)
        self.root.update_idletasks()

    def on_closing(self):
        """窗口关闭事件"""
        # 停止所有运行的VPN进程
        """for process in self.running_processes.values():
            try:
                process.terminate()
            except:
                pass"""

        self.root.destroy()

    def run(self):
        """运行程序"""
        # 设置窗口属性以提高显示性能
        if sys.platform == 'win32':
            # 在Windows上启用双缓冲减少闪烁
            self.root.attributes('-alpha', 1.0)

        # 启动主循环
        self.root.mainloop()


class ConfigDialog:
    """配置对话框"""

    def __init__(self, parent, title: str, config: Optional[VPNConfig] = None):
        self.result: Optional[VPNConfig] = None
        self.config = config

        # 创建对话框窗口
        self.dialog = tk.Toplevel(parent)
        self.dialog.title(title)
        # 增大对话框尺寸以容纳所有元素
        self.dialog.geometry("500x400")
        # 允许调整大小
        self.dialog.resizable(True, True)
        self.dialog.transient(parent)
        self.dialog.grab_set()

        # 居中显示
        self.dialog.update_idletasks()
        x = (self.dialog.winfo_screenwidth() // 2) - (self.dialog.winfo_width() // 2)
        y = (self.dialog.winfo_screenheight() // 2) - (self.dialog.winfo_height() // 2)
        self.dialog.geometry(f"+{x}+{y}")

        # 初始化配置管理器引用 - 更可靠的获取逻辑
        self.config_manager = None
        # 优先从父窗口获取
        if hasattr(parent, 'config_manager'):
            self.config_manager = parent.config_manager
            print(
                f"从父窗口获取到配置管理器，包含{len(self.config_manager.configs) if hasattr(self.config_manager, 'configs') else 0}个配置")
        # 如果没有获取到，尝试创建新的配置管理器实例
        else:
            from vpn_launcher_python39 import ConfigManager  # 确保导入
            self.config_manager = ConfigManager()
            self.config_manager.load_configs()  # 确保加载配置

        self.setup_ui()

        # 如果是编辑模式，填充现有数据
        if config:
            self.load_config_data()

        # 确保在对话框显示前刷新分类列表
        self.refresh_type_combo()
        self.refresh_icon_combo()

        # 等待对话框关闭
        self.dialog.wait_window()

    def refresh_type_combo(self):
        """刷新类型下拉菜单，显示所有自定义分类"""
        # 预设分类列表
        preset_types = [
            "VPN", "开发环境工具", "数据管理工具", "代码管理工具",
            "网络调试工具", "协作沟通工具", "办公生产力工具", "综合工具集", "其它工具"
        ]
        print(f"预设分类: {preset_types}")

        # 获取现有配置中的所有唯一类型
        existing_types = set()

        # 从父窗口获取最新的配置管理器
        config_manager = None
        # 首先尝试从self获取
        if hasattr(self, 'config_manager') and self.config_manager:
            config_manager = self.config_manager
            print("从self获取到配置管理器")
        # 然后尝试从对话框的master获取
        elif hasattr(self, 'dialog') and hasattr(self.dialog, 'master') and hasattr(self.dialog.master,
                                                                                    'config_manager'):
            config_manager = self.dialog.master.config_manager
            print("从对话框的master获取到配置管理器")
        # 再次尝试直接从父窗口获取
        elif hasattr(self, 'master') and hasattr(self.master, 'config_manager'):
            config_manager = self.master.config_manager
            print("从master获取到配置管理器")

        # 确保获取到了有效的config_manager
        if config_manager and hasattr(config_manager, 'configs'):
            print(f"配置管理器包含{len(config_manager.configs)}个配置")
            # 确保configs是可迭代的
            try:
                for config in config_manager.configs:
                    # 检查vpn_type属性
                    if hasattr(config, 'vpn_type') and config.vpn_type and config.vpn_type.strip():
                        custom_type = config.vpn_type.strip()
                        existing_types.add(custom_type)
                        print(f"发现分类: {custom_type}")
                    # 兼容检查type属性
                    elif hasattr(config, 'type') and config.type and config.type.strip():
                        custom_type = config.type.strip()
                        existing_types.add(custom_type)
                        print(f"发现分类(从type属性): {custom_type}")
            except Exception as e:
                print(f"获取现有分类时出错: {e}")
        else:
            print("未获取到有效的配置管理器或configs属性")

        print(f"收集到的自定义分类: {existing_types}")

        # 合并预设分类和现有自定义分类
        all_types = list(preset_types)  # 创建副本

        # 添加所有自定义分类，确保不重复
        for custom_type in sorted(existing_types):
            if custom_type not in all_types:
                all_types.append(custom_type)
                print(f"添加自定义分类到列表: {custom_type}")

        print(f"最终分类列表: {all_types}")

        # 保存当前选择的值
        current_value = self.type_combo.get() if hasattr(self, 'type_combo') else ''

        # 更新下拉菜单选项
        if hasattr(self, 'type_combo'):
            self.type_combo['values'] = all_types
            print(f"已更新下拉菜单选项，当前选择值: {current_value}")

            # 如果当前选择的值不在新列表中，将其添加到列表中（确保用户输入的自定义分类不丢失）
            if current_value and current_value.strip():
                if current_value not in all_types:
                    all_types.append(current_value)
                    self.type_combo['values'] = all_types
                    print(f"添加当前选择的自定义分类: {current_value}")
                # 确保设置回当前值
                self.type_combo.set(current_value)

    def refresh_icon_combo(self):
        """刷新图标下拉菜单，显示所有自定义图标"""
        # 预设图标列表
        preset_icons = [
            "🌐", "🔐", "🛡️", "🚀", "⚡", "🎯", "🔒",  # 现有图标
            "🌍", "🗝️", "🧭", "📍", "🛰️", "📡", "📶",  # 网络信号相关
            "💻", "🖥️", "📱", "🔗", "🔄", "🔀",  # 连接和切换相关
            "🚦", "🚧", "⚙️", "🔍", "🔎", "✅"  # 搜索和确认相关
        ]

        # 获取现有配置中的所有唯一图标
        existing_icons = set()

        # 从父窗口获取最新的配置管理器
        config_manager = None
        # 首先尝试从self获取
        if hasattr(self, 'config_manager') and self.config_manager:
            config_manager = self.config_manager
        # 然后尝试从对话框的master获取
        elif hasattr(self, 'dialog') and hasattr(self.dialog, 'master') and hasattr(self.dialog.master,
                                                                                    'config_manager'):
            config_manager = self.dialog.master.config_manager
        # 再次尝试直接从父窗口获取
        elif hasattr(self, 'master') and hasattr(self.master, 'config_manager'):
            config_manager = self.master.config_manager

        # 确保获取到了有效的config_manager
        if config_manager and hasattr(config_manager, 'configs'):
            # 确保configs是可迭代的
            try:
                for config in config_manager.configs:
                    # 检查icon属性
                    if hasattr(config, 'icon') and config.icon and config.icon.strip():
                        custom_icon = config.icon.strip()
                        existing_icons.add(custom_icon)
            except Exception:
                pass

        # 合并预设图标和现有自定义图标
        all_icons = list(preset_icons)  # 创建副本

        # 添加所有自定义图标，确保不重复
        for custom_icon in sorted(existing_icons):
            if custom_icon not in all_icons:
                all_icons.append(custom_icon)

        # 保存当前选择的值
        current_value = self.icon_combo.get() if hasattr(self, 'icon_combo') else ''

        # 更新下拉菜单选项
        if hasattr(self, 'icon_combo'):
            self.icon_combo['values'] = all_icons

            # 如果当前选择的值不在新列表中，将其添加到列表中（确保用户输入的自定义图标不丢失）
            if current_value and current_value.strip():
                if current_value not in all_icons:
                    all_icons.append(current_value)
                    self.icon_combo['values'] = all_icons
                # 确保设置回当前值
                self.icon_combo.set(current_value)

    def setup_ui(self):
        """设置对话框界面"""
        # 主容器
        main_frame = ttk.Frame(self.dialog, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)


        # 在编辑标签页中设置表单
        self._setup_edit_form(main_frame)


    # 新增方法用于设置编辑表单
    def _setup_edit_form(self, parent_frame):
        # VPN名称
        ttk.Label(parent_frame, text="程序名称:").grid(row=0, column=0, sticky=tk.W, pady=(0, 5))
        self.name_var = tk.StringVar()
        self.name_entry = ttk.Entry(parent_frame, textvariable=self.name_var, width=50)
        self.name_entry.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=(0, 10))

        # VPN类型
        ttk.Label(parent_frame, text="程序类型:").grid(row=1, column=0, sticky=tk.W, pady=(0, 5))
        # 只初始化一次type_var
        self.type_var = tk.StringVar()
        self.type_combo = ttk.Combobox(parent_frame, textvariable=self.type_var, width=47)

        # 设置为可编辑状态，允许用户输入自定义分类
        self.type_combo['state'] = 'normal'

        # 添加提示信息
        self.type_combo.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=(0, 10))
        ttk.Label(parent_frame, text="(支持自定义分类)", font=('SimHei', 8), foreground='#666666').grid(row=1, column=2,sticky=tk.W,padx=(5, 0))

        self.refresh_type_combo()

        # 图标
        ttk.Label(parent_frame, text="图标:").grid(row=2, column=0, sticky=tk.W, pady=(0, 5))


        self.icon_var = tk.StringVar()
        self.icon_combo = ttk.Combobox(parent_frame, textvariable=self.icon_var, width=47)
        self.icon_combo['values'] = [
            "🌐", "🔐", "🛡️", "🚀", "⚡", "🎯", "🔒",  # 现有图标
            "🌍", "🗝️", "🧭", "📍", "🛰️", "📡", "📶",  # 网络信号相关
            "💻", "🖥️", "📱", "🔗", "🔄", "🔀",  # 连接和切换相关
            "🚦", "🚧", "⚙️", "🔍", "🔎", "✅"  # 搜索和确认相关
        ]
        # 设置为可编辑状态，允许用户输入自定义图标
        self.icon_combo['state'] = 'normal'
        self.icon_combo.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=(0, 10))
        # 添加提示信息
        ttk.Label(parent_frame, text="(支持自定义图标)", font=('SimHei', 8), foreground='#666666').grid(
            row=2, column=2, sticky=tk.W, padx=(5, 0))

        self.refresh_icon_combo()

        # 程序路径
        ttk.Label(parent_frame, text="程序路径:").grid(row=3, column=0, sticky=tk.W, pady=(0, 5))
        path_frame = ttk.Frame(parent_frame)
        path_frame.grid(row=3, column=1, sticky=(tk.W, tk.E), pady=(0, 10))
        path_frame.columnconfigure(0, weight=1)

        self.path_var = tk.StringVar()
        self.path_entry = ttk.Entry(path_frame, textvariable=self.path_var)
        self.path_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5))
        self.browse_btn = ttk.Button(path_frame, text="浏览...", command=self.browse_path)
        self.browse_btn.grid(row=0, column=1)

        # 启动参数
        ttk.Label(parent_frame, text="启动参数:").grid(row=4, column=0, sticky=tk.W, pady=(0, 5))
        self.args_var = tk.StringVar()
        self.args_entry = ttk.Entry(parent_frame, textvariable=self.args_var, width=50)
        self.args_entry.grid(row=4, column=1, sticky=(tk.W, tk.E), pady=(0, 10))

        # 工作目录
        ttk.Label(parent_frame, text="工作目录:").grid(row=5, column=0, sticky=tk.W, pady=(0, 5))
        workdir_frame = ttk.Frame(parent_frame)
        workdir_frame.grid(row=5, column=1, sticky=(tk.W, tk.E), pady=(0, 20))
        workdir_frame.columnconfigure(0, weight=1)

        self.workdir_var = tk.StringVar()
        self.workdir_entry = ttk.Entry(workdir_frame, textvariable=self.workdir_var)
        self.workdir_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5))
        self.workdir_btn = ttk.Button(workdir_frame, text="浏览...", command=self.browse_workdir)
        self.workdir_btn.grid(row=0, column=1)

        # 按钮
        button_frame = ttk.Frame(parent_frame)
        button_frame.grid(row=6, column=0, columnspan=2, pady=(10, 0))

        ttk.Button(button_frame, text="取消", command=self.cancel).pack(side=tk.RIGHT, padx=(10, 0))
        ttk.Button(button_frame, text="确定", command=self.ok).pack(side=tk.RIGHT)

        # 设置网格权重
        parent_frame.columnconfigure(1, weight=1)

        # 为路径输入框添加粘贴功能
        self.path_entry.bind("<Button-3>", lambda e: self._show_path_context_menu(e))

    def refresh_type_combo(self):
        """刷新类型下拉菜单，显示所有自定义分类"""
        # 预设分类列表
        preset_types = [
            "VPN", "开发环境工具", "数据管理工具", "代码管理工具",
            "网络调试工具", "协作沟通工具", "办公生产力工具", "综合工具集", "其它工具"
        ]

        # 获取现有配置中的所有唯一类型
        existing_types = set()

        # 从父窗口获取最新的配置管理器
        config_manager = None
        # 首先尝试从self获取
        if hasattr(self, 'config_manager') and self.config_manager:
            config_manager = self.config_manager
        # 然后尝试从对话框的master获取
        elif hasattr(self, 'dialog') and hasattr(self.dialog, 'master') and hasattr(self.dialog.master,
                                                                                    'config_manager'):
            config_manager = self.dialog.master.config_manager
        # 再次尝试直接从父窗口获取
        elif hasattr(self, 'master') and hasattr(self.master, 'config_manager'):
            config_manager = self.master.config_manager

        # 确保获取到了有效的config_manager
        if config_manager and hasattr(config_manager, 'configs'):
            # 确保configs是可迭代的
            try:
                for config in config_manager.configs:
                    # 检查vpn_type属性 - 移除预设分类过滤，收集所有自定义分类
                    if hasattr(config, 'vpn_type') and config.vpn_type and config.vpn_type.strip():
                        custom_type = config.vpn_type.strip()
                        existing_types.add(custom_type)  # 直接添加，不再检查是否在预设分类中
                    # 兼容检查type属性
                    elif hasattr(config, 'type') and config.type and config.type.strip():
                        custom_type = config.type.strip()
                        existing_types.add(custom_type)  # 直接添加，不再检查是否在预设分类中
            except Exception as e:
                print(f"获取现有分类时出错: {e}")  # 使用print替代debug_print

        # 合并预设分类和现有自定义分类
        # 创建一个新的列表，避免修改原始preset_types
        all_types = list(preset_types)  # 创建副本

        # 添加所有自定义分类，确保不重复
        for custom_type in sorted(existing_types):
            if custom_type not in all_types:
                all_types.append(custom_type)

        # 保存当前选择的值
        current_value = self.type_combo.get() if hasattr(self, 'type_combo') else ''

        # 更新下拉菜单选项
        if hasattr(self, 'type_combo'):
            self.type_combo['values'] = all_types

            # 如果当前选择的值不在新列表中，将其添加到列表中（确保用户输入的自定义分类不丢失）
            if current_value and current_value.strip():
                if current_value not in all_types:
                    all_types.append(current_value)
                    self.type_combo['values'] = all_types
                # 确保设置回当前值
                self.type_combo.set(current_value)

    # 新增方法用于设置配置列表和拖拽功能
    def _setup_config_list(self, parent_frame):
        """设置配置列表和拖拽功能"""
        # 创建Treeview
        columns = ("图标", "名称", "类型", "状态")
        self.vpn_tree = ttk.Treeview(parent_frame, columns=columns, show="headings", height=15)

        # 设置列标题和宽度
        column_widths = [80, 250, 120, 100]
        for i, (col, width) in enumerate(zip(columns, column_widths)):
            self.vpn_tree.heading(col, text=col)
            self.vpn_tree.column(col, width=width, minwidth=80)

        # 添加滚动条
        scrollbar = ttk.Scrollbar(parent_frame, orient=tk.VERTICAL, command=self.vpn_tree.yview)
        self.vpn_tree.configure(yscrollcommand=scrollbar.set)

        # 放置Treeview和滚动条
        self.vpn_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

        # 设置网格权重
        parent_frame.columnconfigure(0, weight=1)
        parent_frame.rowconfigure(0, weight=1)

        # 绑定选择事件
        self.vpn_tree.bind("<<TreeviewSelect>>", self.on_vpn_select)


    def on_vpn_select(self, event=None):
        """处理配置项选择事件"""
        selected_items = self.vpn_tree.selection()
        if selected_items:
            # 获取选中的配置ID
            config_id = selected_items[0]
            # 查找对应的配置
            config_map = {config.id: config for config in self.config_manager.configs}
            if config_id in config_map:
                # 加载选中的配置到表单
                self.config = config_map[config_id]
                self.load_config_data()
                # 确保选择配置后刷新分类列表
                self.refresh_type_combo()

    # 新增方法用于加载配置列表数据
    def _load_config_list(self):
        """加载配置列表数据"""
        if not hasattr(self, 'vpn_tree') or not self.config_manager:
            return

        # 清空现有数据
        for item in self.vpn_tree.get_children():
            self.vpn_tree.delete(item)

        # 加载配置数据到Treeview
        for config in self.config_manager.configs:
            # 确定状态文本
            status = "运行中" if getattr(config, 'running', False) else "已停止"
            # 获取类型
            vpn_type = getattr(config, 'vpn_type', getattr(config, 'type', '其它工具'))
            # 添加到Treeview
            self.vpn_tree.insert('', tk.END, values=(config.icon, config.name, vpn_type, status), tags=(config.id,))


    def _show_path_context_menu(self, event):
        """显示路径输入框的右键菜单"""
        # 创建临时菜单
        menu = tk.Menu(self.dialog, tearoff=0)
        menu.add_command(label="粘贴", command=self._paste_to_path)
        menu.post(event.x_root, event.y_root)

    def _paste_to_path(self):
        """粘贴内容到路径输入框"""
        try:
            # 获取剪贴板内容
            clipboard_text = self.dialog.clipboard_get().strip()
            # 清理并设置到路径输入框
            clean_path = clipboard_text.strip('"\'')
            self.path_var.set(clean_path)

            # 如果粘贴的是有效文件路径，自动填充工作目录
            if os.path.exists(clean_path) and os.path.isfile(clean_path):
                work_dir = os.path.dirname(clean_path)
                self.workdir_var.set(work_dir)

                # 自动生成程序名称
                if not self.name_var.get().strip():
                    file_name = os.path.basename(clean_path)
                    default_name = os.path.splitext(file_name)[0]
                    self.name_var.set(default_name)
        except Exception as e:
            debug_print(f"粘贴到路径时出错: {e}")

    def load_config_data(self):
        """加载配置数据到表单"""
        if not self.config:
            return

        self.name_var.set(self.config.name)
        self.type_var.set(getattr(self.config, 'vpn_type', '其它工具'))
        self.icon_var.set(getattr(self.config, 'icon', '🌐'))
        self.path_var.set(self.config.path)
        self.args_var.set(getattr(self.config, 'args', ''))
        self.workdir_var.set(getattr(self.config, 'working_dir', ''))
        self.refresh_type_combo()

    def browse_path(self):
        """浏览选择程序路径"""
        file_path = filedialog.askopenfilename(
            title="选择程序程序文件",
            filetypes=[
                ("可执行文件", "*.exe"),
                ("批处理文件", "*.bat"),
                ("命令文件", "*.cmd"),
                ("所有文件", "*.*")
            ]
        )
        if file_path:
            self.path_var.set(file_path)
            # 自动设置工作目录为文件所在目录
            #self.workdir_var.set(os.path.dirname(file_path))
            # 如果名称为空，自动生成名称
            if not self.name_var.get().strip():
                file_name = os.path.basename(file_path)
                default_name = os.path.splitext(file_name)[0]
                self.name_var.set(default_name)

    def browse_workdir(self):
        """浏览选择工作目录"""
        dir_path = filedialog.askdirectory(title="选择工作目录")
        if dir_path:
            self.workdir_var.set(dir_path)

    def ok(self):
        """确定按钮"""
        name = self.name_var.get().strip()
        path = self.path_var.get().strip()

        if not name:
            messagebox.showerror("错误", "请输入程序名称")
            return

        if not path:
            messagebox.showerror("错误", "请选择程序路径")
            return

        if not os.path.exists(path):
            if not messagebox.askyesno("警告", "程序文件不存在，是否继续？"):
                return

        # 创建配置对象（修正缩进，移出条件判断）
        vpn_type_value = self.type_var.get().strip() or "其它工具"
        print(f"保存配置时使用的类型: {vpn_type_value}")

        self.result = VPNConfig(
            name=name,
            path=path,
            icon=self.icon_var.get() or "🌐",
            args=self.args_var.get().strip(),
            working_dir=self.workdir_var.get().strip(),
            vpn_type=vpn_type_value
        )

        # 如果是编辑模式，保留原ID
        if self.config:
            self.result.id = self.config.id
            self.result.running = self.config.running

        # 简化的配置保存逻辑
        # 尝试从父窗口获取最新的配置管理器
        parent = self.dialog.master if hasattr(self.dialog, 'master') else None
        if parent and hasattr(parent, 'config_manager'):
            # 直接使用父窗口的配置管理器保存配置
            if self.config:
                # 编辑模式 - 更新现有配置
                for i, config in enumerate(parent.config_manager.configs):
                    if config.id == self.result.id:
                        parent.config_manager.configs[i] = self.result
                        print(f"更新现有配置: {self.result.name}, 类型: {self.result.vpn_type}")
                        break
            else:
                # 新增模式 - 添加新配置
                parent.config_manager.configs.append(self.result)
                print(f"添加新配置: {self.result.name}, 类型: {self.result.vpn_type}")

            # 保存配置到文件
            if parent.config_manager.save_configs(parent.config_manager.configs):
                print("配置保存成功")
            else:
                print("配置保存失败")
        else:
            print("无法从父窗口获取配置管理器，使用对话框自身的配置管理器")
            # 使用对话框自身的配置管理器
            if self.config_manager:
                if self.config:
                    # 编辑模式
                    for i, config in enumerate(self.config_manager.configs):
                        if config.id == self.result.id:
                            self.config_manager.configs[i] = self.result
                            break
                else:
                    # 新增模式
                    self.config_manager.configs.append(self.result)

                if self.config_manager.save_configs(self.config_manager.configs):
                    print("使用自身配置管理器保存配置成功")

        # 通知父窗口刷新UI
        if parent:
            # 尝试调用更直接的refresh_vpn_list方法
            if hasattr(parent, 'refresh_vpn_list'):
                print("调用父窗口的refresh_vpn_list方法刷新列表")
                parent.refresh_vpn_list()
            # 如果没有该方法，再尝试调用refresh_ui
            elif hasattr(parent, 'refresh_ui'):
                print("调用父窗口的refresh_ui方法刷新UI")
                parent.refresh_ui()

        # 销毁对话框
        print("销毁对话框")
        self.dialog.destroy()

    def cancel(self):
        """取消按钮"""
        self.dialog.destroy()


def main():
    """主函数"""
    # 减少Python进程的优先级，避免影响系统性能
    if sys.platform == 'win32' and HAS_WIN32:
        try:
            # 设置正常优先级（默认为7，这里设为8）
            ctypes.windll.kernel32.SetPriorityClass(ctypes.windll.kernel32.GetCurrentProcess(), 0x00000080)
        except Exception as e:
            debug_print(f"设置进程优先级失败: {e}")

    try:
        app = VPNLauncherGUI()
        app.run()
    except KeyboardInterrupt:
        pass  # 静默处理中断
    except Exception as e:
        # 只在严重错误时显示
        if DEBUG:
            messagebox.showerror("程序错误", f"程序运行出错:\n{str(e)}")

if __name__ == "__main__":
    main()