"""电脑清理：常见的占空间的地方、能不能删、怎么删。
路径里的 {home} {docs} {dl} {local} {roam} {sys} {drive} {lib} {cont} {grp} 运行时替换为这台电脑上的文件夹，* 是通配。"""
from __future__ import annotations

OK, LOOK, KEEP = "可删", "先看再删", "别动"

WECHAT_HOW = "微信「设置 → 存储空间」里清理缓存"
WECHAT_FILES_HOW = ("微信「设置 → 存储空间 → 管理」按聊天挑着删；也可以在「设置 → 文件管理」把存储位置改到别的盘。"
                    "别直接删整个文件夹，聊天记录也在里面")
BROWSER_HOW = "浏览器里按 Ctrl+Shift+Delete（Mac 是 Shift+Command+Delete），只勾「缓存的图片和文件」再清除，别勾密码和 Cookie"

# (项目, 级别, 路径模板[...], 怎么删)
WIN = [
    ("临时文件", OK, ["{local}/Temp"],
     "「设置 → 系统 → 存储 → 临时文件」勾上再删；或关掉所有软件后删这个文件夹里的东西，删不掉的跳过"),
    ("系统临时文件", OK, ["{sys}/Temp"], "开始菜单搜「磁盘清理」→「清理系统文件」→ 勾「临时文件」"),
    ("Windows 更新留下的安装包", OK, ["{sys}/SoftwareDistribution/Download"],
     "开始菜单搜「磁盘清理」→「清理系统文件」→ 勾「Windows 更新清理」"),
    ("以前的 Windows（Windows.old）", LOOK, ["{drive}/Windows.old"],
     "升级系统后留下的旧系统，确定不退回旧版本，就在「磁盘清理 → 清理系统文件」里勾「以前的 Windows 安装」"),
    ("回收站", OK, ["{drive}/$Recycle.Bin"], "桌面上右键「回收站」→「清空回收站」"),
    ("程序崩溃留下的转储文件", OK, ["{sys}/Minidump", "{sys}/MEMORY.DMP", "{local}/CrashDumps"],
     "「磁盘清理 → 清理系统文件」勾「系统错误内存转储文件」"),
    ("休眠文件 hiberfil.sys", LOOK, ["{drive}/hiberfil.sys"],
     "不用「休眠」的话：开始菜单搜 cmd，右键「以管理员身份运行」，输入 powercfg -h off，文件自己就没了；不要直接删"),
    ("虚拟内存 pagefile.sys", KEEP, ["{drive}/pagefile.sys"], "系统要用，别删"),
    ("微信缓存", OK, ["{docs}/xwechat_files/*/cache", "{docs}/xwechat_files/*/temp",
                   "{docs}/WeChat Files/*/FileStorage/Cache"], WECHAT_HOW),
    ("微信聊天里的文件、图片、视频", LOOK, ["{docs}/xwechat_files/*/msg", "{docs}/WeChat Files/*/FileStorage/File",
                                "{docs}/WeChat Files/*/FileStorage/Image", "{docs}/WeChat Files/*/FileStorage/Video",
                                "{docs}/WeChat Files/*/FileStorage/MsgAttach"], WECHAT_FILES_HOW),
    ("微信聊天记录备份", LOOK, ["{docs}/xwechat_files/Backup"],
     "微信「设置 → 通用 → 聊天记录迁移与备份 → 管理备份」删掉不要的备份"),
    ("QQ 的文件和缓存", LOOK, ["{docs}/Tencent Files"], "QQ「设置 → 存储管理」清理缓存；收到的文件自己挑着删"),
    ("企业微信", LOOK, ["{docs}/WXWork"], "企业微信「设置 → 通用 → 清理缓存」"),
    ("钉钉", LOOK, ["{roam}/DingTalk"], "钉钉「设置 → 通用 → 清理缓存」"),
    ("飞书", LOOK, ["{roam}/LarkShell"], "飞书「设置 → 通用 → 清除缓存」"),
    ("Chrome 缓存", OK, ["{local}/Google/Chrome/User Data/*/Cache", "{local}/Google/Chrome/User Data/*/Code Cache"],
     BROWSER_HOW),
    ("Edge 缓存", OK, ["{local}/Microsoft/Edge/User Data/*/Cache", "{local}/Microsoft/Edge/User Data/*/Code Cache"],
     BROWSER_HOW),
    ("剪映缓存", OK, ["{local}/JianyingPro/User Data/Cache", "{local}/CapCut/User Data/Cache"],
     "剪映「设置 → 缓存管理 → 清理缓存」（草稿不会删）"),
    ("网易云音乐缓存", OK, ["{local}/NetEase/CloudMusic/Cache"], "网易云音乐「设置 → 下载设置 → 清除缓存」"),
    ("苹果手机备份", LOOK, ["{roam}/Apple Computer/MobileSync/Backup", "{home}/Apple/MobileSync/Backup"],
     "iTunes / 爱思助手做的旧手机备份，手机不用再恢复的，在 iTunes「编辑 → 偏好设置 → 设备」里删"),
    ("下载文件夹", LOOK, ["{dl}"], "打开看看，装过的安装包、看过的文件删掉（old 命令列出旧安装包，dup 命令找重复的）"),
    ("pip 缓存", OK, ["{local}/pip/Cache"], "命令行运行 pip cache purge"),
    ("npm 缓存", OK, ["{local}/npm-cache", "{roam}/npm-cache"], "命令行运行 npm cache clean --force"),
    ("conda 安装包缓存", OK, ["{home}/anaconda3/pkgs", "{home}/miniconda3/pkgs"], "命令行运行 conda clean --all"),
    ("Gradle 缓存", OK, ["{home}/.gradle/caches"], "删掉会在下次编译时重新下载"),
    ("Maven 仓库", LOOK, ["{home}/.m2/repository"], "删掉会在下次编译时重新下载"),
    ("下载的 AI 模型", LOOK, ["{home}/.cache/huggingface", "{home}/.ollama/models"], "不用的模型删掉，用的时候要重新下"),
    ("Docker", LOOK, ["{local}/Docker"], "命令行运行 docker system prune 删掉不用的镜像、容器"),
]

MAC = [
    ("微信缓存", OK, ["{cont}/com.tencent.xinWeChat/Data/Documents/xwechat_files/*/cache",
                   "{cont}/com.tencent.xinWeChat/Data/Documents/xwechat_files/*/temp",
                   "{cont}/com.tencent.xinWeChat/Data/Library/Caches"], WECHAT_HOW),
    ("微信聊天里的文件、图片、视频", LOOK, ["{cont}/com.tencent.xinWeChat/Data/Documents/xwechat_files/*/msg"],
     WECHAT_FILES_HOW),
    ("微信聊天记录备份", LOOK, ["{cont}/com.tencent.xinWeChat/Data/Documents/xwechat_files/Backup"],
     "微信「设置 → 通用 → 聊天记录迁移与备份 → 管理备份」删掉不要的备份"),
    ("旧版微信的数据", LOOK, ["{cont}/com.tencent.xinWeChat/Data/Library/Application Support/com.tencent.xinWeChat"],
     "旧版微信（3.x）留下的；先确认新版微信里的聊天记录、文件都在，再考虑删，拿不准就别动"),
    ("QQ", LOOK, ["{cont}/com.tencent.qq"], "QQ「设置 → 存储管理」清理缓存；收到的文件自己挑着删"),
    ("企业微信", LOOK, ["{cont}/com.tencent.WeWorkMac", "{grp}/*.com.tencent.WeWorkMac"], "企业微信「设置 → 通用 → 清理缓存」"),
    ("钉钉", LOOK, ["{cont}/*com.dingtalk.mac", "{grp}/*com.dingtalk.mac"], "钉钉「设置 → 通用 → 清理缓存」"),
    ("飞书", LOOK, ["{cont}/com.bytedance.macos.feishu", "{grp}/*.com.bytedance.macos.feishu"], "飞书「设置 → 通用 → 清除缓存」"),
    ("腾讯会议", LOOK, ["{cont}/com.tencent.meeting", "{grp}/*.com.tencent.meeting"], "腾讯会议「设置 → 通用 → 清理缓存」；录屏文件自己挑着删"),
    ("百度网盘", LOOK, ["{cont}/com.baidu.netdisk"], "百度网盘「设置 → 清理缓存」；下载下来的文件自己挑着删"),
    ("Docker", LOOK, ["{cont}/com.docker.docker"], "命令行运行 docker system prune 删掉不用的镜像、容器"),
    ("邮件附件", OK, ["{cont}/com.apple.mail/Data/Library/Mail Downloads"], "邮件里打开过的附件副本，删了邮件里还在"),
    ("Homebrew 下载缓存", OK, ["{lib}/Caches/Homebrew"], "命令行运行 brew cleanup"),
    ("pip 缓存", OK, ["{lib}/Caches/pip"], "命令行运行 pip cache purge"),
    ("软件缓存（~/Library/Caches）", OK, ["{lib}/Caches"], "退出对应的软件后删里面大的子文件夹，软件会重新生成"),
    ("日志", OK, ["{lib}/Logs"], "删里面的东西不影响使用"),
    ("Xcode 编译缓存", OK, ["{lib}/Developer/Xcode/DerivedData"], "删里面的东西，下次编译重新生成"),
    ("Xcode 旧手机调试文件", OK, ["{lib}/Developer/Xcode/iOS DeviceSupport"], "只留最新的一两个版本，旧的删掉"),
    ("Xcode 模拟器", LOOK, ["{lib}/Developer/CoreSimulator"], "命令行运行 xcrun simctl delete unavailable"),
    ("苹果手机备份", LOOK, ["{lib}/Application Support/MobileSync/Backup"],
     "访达左边点手机 →「管理备份」，删掉不用的旧备份"),
    ("废纸篓", OK, ["{home}/.Trash"], "程序坞里右键「废纸篓」→「清倒废纸篓」"),
    ("下载文件夹", LOOK, ["{dl}"], "打开看看，装过的安装包、看过的文件删掉（old 命令列出旧安装包，dup 命令找重复的）"),
    ("剪映缓存", OK, ["{home}/Movies/JianyingPro/User Data/Cache", "{home}/Movies/CapCut/User Data/Cache"],
     "剪映「设置 → 缓存管理 → 清理缓存」（草稿不会删）"),
    ("npm 缓存", OK, ["{home}/.npm"], "命令行运行 npm cache clean --force"),
    ("conda 安装包缓存", OK, ["{home}/anaconda3/pkgs", "{home}/miniconda3/pkgs", "{home}/opt/anaconda3/pkgs"],
     "命令行运行 conda clean --all"),
    ("Gradle 缓存", OK, ["{home}/.gradle/caches"], "删掉会在下次编译时重新下载"),
    ("Maven 仓库", LOOK, ["{home}/.m2/repository"], "删掉会在下次编译时重新下载"),
    ("下载的 AI 模型", LOOK, ["{home}/.cache/huggingface", "{home}/.ollama/models"], "不用的模型删掉，用的时候要重新下"),
]

LINUX = [
    ("软件缓存（~/.cache）", OK, ["{home}/.cache"], "删里面大的子文件夹，软件会重新生成"),
    ("回收站", OK, ["{home}/.local/share/Trash"], "文件管理器里清空回收站"),
    ("下载文件夹", LOOK, ["{dl}"], "打开看看，装过的安装包、看过的文件删掉"),
]

# 这些文件夹里一个个子文件夹列出来（没归到上面的软件）
GENERIC = {
    "win": [("{local}", 1), ("{roam}", 1)],
    "mac": [("{cont}", 1), ("{grp}", 1), ("{lib}/Application Support", 1)],
    "linux": [],
}
GENERIC_HOW = "这个软件自己的数据：在软件的设置里清缓存；不用的软件直接卸载"
# 认得的软件，剩下的那部分怎么处理
APP_HOW = {
    "微信": "聊天记录数据库、表情、小程序等，别直接删；在微信「设置 → 存储空间」里清理",
    "企业微信": "企业微信「设置 → 通用 → 清理缓存」",
    "钉钉": "钉钉「设置 → 通用 → 清理缓存」",
    "飞书": "飞书「设置 → 通用 → 清除缓存」",
    "腾讯会议": "腾讯会议「设置 → 通用 → 清理缓存」；录屏文件自己挑着删",
    "QQ": "QQ「设置 → 存储管理」清理缓存；收到的文件自己挑着删",
    "百度网盘": "百度网盘「设置 → 清理缓存」；下载下来的文件自己挑着删",
    "Docker": "命令行运行 docker system prune 删掉不用的镜像、容器",
    "剪映": "剪映「设置 → 缓存管理 → 清理缓存」（草稿不会删）",
    "装在用户文件夹里的软件": "不用的软件在「设置 → 应用 → 安装的应用」里卸载，别直接删文件夹",
    "应用商店装的软件的数据": "不用的软件在「设置 → 应用 → 安装的应用」里卸载，别直接删文件夹",
    "npm 全局装的工具": "命令行运行 npm ls -g 看装了什么，不用的 npm uninstall -g 名字",
}

# 文件夹名里有这些字 → 显示成软件名
APP_NAMES = [
    ("programs", "装在用户文件夹里的软件"), ("packages", "应用商店装的软件的数据"), ("npm", "npm 全局装的工具"),
    ("qqmusic", "QQ音乐"), ("xinwechat", "微信"), ("wechat", "微信"), ("tencent.qq", "QQ"), ("wework", "企业微信"), ("wxwork", "企业微信"),
    ("dingtalk", "钉钉"), ("feishu", "飞书"), ("lark", "飞书"), ("meeting", "腾讯会议"), ("wemeet", "腾讯会议"),
    ("netdisk", "百度网盘"), ("baidu", "百度"), ("docker", "Docker"), ("163music", "网易云音乐"), ("cloudmusic", "网易云音乐"),
    ("yuanbao", "腾讯元宝"), ("doubao", "豆包"), ("jianying", "剪映"), ("capcut", "剪映"),
    ("google", "Google / Chrome"), ("chrome", "Chrome"), ("microsoft", "微软"), ("edge", "Edge"), ("adobe", "Adobe"),
    ("kingsoft", "WPS"), ("wps", "WPS"), ("thunder", "迅雷"), ("xunlei", "迅雷"), ("steam", "Steam"),
    ("apple.mail", "邮件"), ("photos", "照片"), ("parallels", "Parallels 虚拟机"), ("code", "VS Code"),
    ("cursor", "Cursor"), ("jetbrains", "JetBrains"), ("zoom", "Zoom"), ("spotify", "Spotify"),
]

# 文件类型
INSTALLER = (".exe", ".msi", ".dmg", ".pkg", ".apk", ".msix", ".appx")
SETUP_NAME = r"setup|install|安装|升级|installer|_x64|_x86|win64|win32|\d+\.\d+.*\.exe$"   # 像安装包的 .exe 名字
ARCHIVE = (".zip", ".rar", ".7z", ".tar", ".gz", ".tgz", ".bz2", ".xz", ".iso")
KIND = [
    (INSTALLER, "安装包"), (ARCHIVE, "压缩包 / 光盘镜像"),
    ((".mp4", ".mov", ".mkv", ".avi", ".wmv", ".flv", ".m4v", ".ts", ".webm"), "视频"),
    ((".vmdk", ".vdi", ".vhd", ".vhdx", ".qcow2", ".hdd", ".pvm", ".utm"), "虚拟机硬盘"),
    ((".bak", ".backup", ".dmp", ".log"), "备份 / 日志"),
    ((".psd", ".ai", ".prproj", ".aep", ".fcpbundle"), "设计 / 剪辑工程"),
    ((".pdf", ".docx", ".doc", ".pptx", ".ppt", ".xlsx", ".xls"), "文档"),
    ((".jpg", ".jpeg", ".png", ".heic", ".raw", ".cr2", ".nef", ".arw"), "照片"),
    ((".mp3", ".flac", ".wav", ".m4a"), "音乐"),
    ((".safetensors", ".gguf", ".ckpt", ".bin", ".pt", ".pth", ".onnx"), "AI 模型"),
]

# big / top 不进这些文件夹（系统的，删了出事）
SKIP_DIRS_WIN = ("Windows", "Program Files", "Program Files (x86)", "ProgramData", "$Recycle.Bin", "System Volume Information",
                 "Recovery", "$WinREAgent")
SKIP_DIRS_MAC = ("/System", "/private/var/vm", "/Volumes", "/dev", "/proc")

LOW_FREE_PCT = 10    # 剩余不到百分之几要提醒
LOW_FREE_GB = 10
