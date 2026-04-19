"""
Step 01: 环境依赖检查 - 工具函数
用途：检测并安装 Druid 运行所需的 Python 环境和依赖库
支持系统：macOS / Windows
"""

import subprocess
import sys
import os
import json
import platform
from datetime import datetime


# ========== 操作系统检测 ==========

def detect_os():
    """检测操作系统类型
    Returns:
        "mac" | "windows" | "unknown"
    """
    system = platform.system()
    if system == "Darwin":
        return "mac"
    elif system == "Windows":
        return "windows"
    return "unknown"


def get_python_cmd():
    """根据操作系统获取可用的 Python 命令
    Windows 上按 python3 → python → py 顺序尝试
    macOS 上默认 python3
    """
    if detect_os() == "windows":
        for cmd in ["python3", "python", "py"]:
            try:
                subprocess.check_output([cmd, "--version"], stderr=subprocess.STDOUT)
                return cmd
            except (subprocess.CalledProcessError, FileNotFoundError):
                continue
    return "python3"


def get_pip_cmd():
    """根据操作系统获取可用的 pip 命令
    Windows 上按 pip3 → pip → py -m pip 顺序尝试
    macOS 上默认 pip3
    Returns:
        list: 命令参数列表，如 ["pip3"] 或 ["py", "-m", "pip"]
    """
    if detect_os() == "windows":
        for cmd_args in [["pip3"], ["pip"], ["py", "-m", "pip"]]:
            try:
                subprocess.check_output(cmd_args + ["--version"], stderr=subprocess.STDOUT)
                return cmd_args
            except (subprocess.CalledProcessError, FileNotFoundError):
                continue
    return ["pip3"]


# ========== 环境检查标记文件 ==========

ENV_CHECKED_FILENAME = ".env_checked"


def get_env_checked_path(druid_root):
    """获取标记文件的完整路径"""
    return os.path.join(druid_root, ENV_CHECKED_FILENAME)


def read_env_checked(druid_root):
    """读取标记文件，返回内容字典；文件不存在或解析失败返回 None"""
    path = get_env_checked_path(druid_root)
    if not os.path.exists(path):
        return None
    try:
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except (json.JSONDecodeError, IOError):
        return None


def write_env_checked(druid_root, druid_version, dependencies, os_type=None):
    """环境检查通过后，写入标记文件
    Args:
        druid_root: Druid 工作目录根路径
        druid_version: 当前 Druid 版本号，如 "v0.1"
        dependencies: 已确认的依赖字典，如 {"python": "3.9.6", "pandas": "2.3.3", ...}
        os_type: 操作系统类型，如 "mac" 或 "windows"，为 None 时自动检测
    """
    if os_type is None:
        os_type = detect_os()
    path = get_env_checked_path(druid_root)
    data = {
        "druid_version": druid_version,
        "checked_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "os_type": os_type,
        "dependencies": dependencies
    }
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def delete_env_checked(druid_root):
    """删除标记文件（用于用户手动要求重新检查环境时）"""
    path = get_env_checked_path(druid_root)
    if os.path.exists(path):
        os.remove(path)


def should_skip_env_check(druid_root, current_version):
    """判断是否可以跳过环境检查
    Returns:
        (skip: bool, info: dict or None)
        skip=True 时 info 为标记文件内容；skip=False 时 info 为 None
    """
    data = read_env_checked(druid_root)
    if data is None:
        return False, None
    if data.get("druid_version") != current_version:
        return False, None
    # 操作系统漂移检查：防止从 Mac 拷贝到 Windows 后跳过检查
    if data.get("os_type") and data.get("os_type") != detect_os():
        return False, None
    return True, data


# ========== 环境检测 ==========

def check_python_version():
    """检查Python版本，要求 >= 3.8"""
    version = sys.version_info
    ok = version.major >= 3 and version.minor >= 8
    ver_str = f"{version.major}.{version.minor}.{version.micro}"
    return ok, ver_str


def check_library(lib_name):
    """检查库是否已安装"""
    try:
        __import__(lib_name)
        return True
    except ImportError:
        return False


def get_library_version(lib_name):
    """获取已安装库的版本号"""
    try:
        mod = __import__(lib_name)
        return getattr(mod, '__version__', 'unknown')
    except ImportError:
        return None


def check_unzip_tool():
    """检测解压工具，自动适配操作系统
    Returns:
        (available: bool, tool_name: str or None)
    """
    os_type = detect_os()
    if os_type == "mac":
        try:
            subprocess.check_output(["unzip", "-v"], stderr=subprocess.STDOUT)
            return True, "unzip"
        except (subprocess.CalledProcessError, FileNotFoundError):
            return False, None
    elif os_type == "windows":
        # Windows 10+ 自带 tar
        try:
            subprocess.check_output(["tar", "--version"], stderr=subprocess.STDOUT)
            return True, "tar"
        except (subprocess.CalledProcessError, FileNotFoundError):
            # PowerShell Expand-Archive 作为备选（几乎所有 Windows 都有）
            return True, "powershell"
    return False, None


# ========== 安装 ==========

def install_library(lib_name, use_mirror=False):
    """安装Python库，自动适配操作系统的 pip 命令"""
    pip_cmd = get_pip_cmd()
    cmd = pip_cmd + ["install", lib_name]
    if use_mirror:
        cmd.extend(["-i", "https://pypi.tuna.tsinghua.edu.cn/simple"])
    try:
        subprocess.check_call(cmd)
        return True
    except subprocess.CalledProcessError:
        return False


def install_library_with_fallback(lib_name):
    """安装库，默认源失败自动切换国内镜像
    Returns:
        (success: bool, method: str)
        method: "default" | "mirror" | "failed"
    """
    if install_library(lib_name, use_mirror=False):
        return True, "default"
    if install_library(lib_name, use_mirror=True):
        return True, "mirror"
    return False, "failed"


# ========== 综合检查 ==========

def check_all_dependencies():
    """检查所有依赖，返回检查结果字典"""
    required_libs = ["pandas", "openpyxl", "xlrd"]
    unzip_available, unzip_tool = check_unzip_tool()
    results = {
        "os_type": detect_os(),
        "python": check_python_version(),
        "libraries": {},
        "unzip": {"available": unzip_available, "tool": unzip_tool}
    }
    for lib in required_libs:
        installed = check_library(lib)
        version = get_library_version(lib) if installed else None
        results["libraries"][lib] = {
            "installed": installed,
            "version": version
        }
    return results


def install_missing_dependencies(results, use_mirror=False):
    """安装缺失的依赖"""
    installed = []
    failed = []
    for lib, info in results["libraries"].items():
        if not info["installed"]:
            ok = install_library(lib, use_mirror=use_mirror)
            if ok:
                installed.append(lib)
            else:
                failed.append(lib)
    return installed, failed
