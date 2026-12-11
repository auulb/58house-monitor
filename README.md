# 58同城房源监控系统

> 58 同城二手房「筛选 + 多城翻页采集 + SQLite 去重 + Excel 导出」桌面工具。
> Windows 桌面程序，通过本机 Chrome 访问页面，**无需登录接口、不解析验证码、不碰任何私有 API**。

默认筛选条件与网站筛选面板一致：

- 总价 **8 万以下**
- 装修类型：**精装修**
- 物业类型：**普通住宅**
- 排序：**面积降序**

界面里可以随时改成别的条件（总价自定义区间、毛坯/简装/精装/豪装、住宅/商住等）。

---

## 一、直接使用（推荐）

下载 Release 里的 `58house-monitor-v1.0.0-win64.exe`，双击运行。**不需要安装 Python，也不需要任何依赖**。

运行前提（只有两条）：

1. Windows 系统 + 已安装 **Google Chrome**；
2. 建议先在 Chrome 里正常打开过 58 同城（有正常浏览痕迹，风控更宽松）。

首次启动会在 exe 同目录自动创建：

| 文件 | 说明 |
|---|---|
| `house_monitor.db` | 内置 SQLite 数据库（城市表 / 房源表 / 运行记录表） |
| `app_config.json` | 界面设置、筛选条件、定时任务 |

**搬迁软件时请整个文件夹一起拷**（exe + db + 配置），否则城市列表需要重新扫描。

---

## 二、界面说明

| 区块 | 功能 |
|---|---|
| ① 扫描城市 | 遍历 `city_map.json` 里的城市，每城只加载一次筛选结果页，把「有无结果 / 是否需翻页 / 总数 / 预计页数」写入数据库 |
| ② 监控房源 | 对数据库里「需翻页」的城市逐页采集，按房源网址去重入库，跑完导出带时间戳的 Excel |
| ③ 指定城市监控 | 与②完全相同，区别只是可以自己填城市（留空则等同于②） |
| 查看数据库（只读） | 打开只读查看器：城市 / 房源 / 运行记录三个页签，可筛选、翻页、导出 Excel，点击网址用默认浏览器打开 |
| 每日定时任务 | 给①/②分别设置每日执行时间，勾选即时生效 |
| 筛选条件 | 总价、装修、物业类型、排序；也可直接填网站路径代码（如 `j4z1ra2`） |

Excel 导出统一为 15 列：城市、省份、标题、总价、单价、面积(㎡)、室厅卫、朝向、楼层信息、建造年份、中介姓名、中介公司、小区名称、房源地址、房源网址。
表头冻结、开启筛选、网址为可点击超链接。

---

## 三、反爬设计（写死在代码里，不靠配置自觉）

- **单线程**，无并发、无多窗口并行
- **每个页面只请求一次**，从不进入房源详情页
- 页面加载后等待 **8~12 秒** 再读取数据
- 城市间隔 **10~18 秒** 随机；每 8 个城市额外休息 **60 秒**
- 翻页间隔 **10~18 秒** 随机
- **失败不重试**（`max_retries_per_city = 0`），避免猛刷
- 命中「验证 / 验证码 / 安全验证 / 访问频繁」等关键词 **立即停止并保存已完成数据**
- 只复用你**现有的 Chrome 与现有 cookie/登录状态**，不新建浏览器实例、不切换 profile

> 全量扫描 671 个城市约需 4 小时，这是刻意放慢的结果。请勿把间隔改小。

---

## 四、技术实现

数据获取方式：程序通过 Win32 API 锁定一个 Chrome 窗口句柄，在地址栏执行一段脚本，读取页面内嵌的结构化数据（`window.__NUXT__`），把结果 POST 回本机临时服务（`127.0.0.1:8765`），再落到 SQLite。

这样做的原因：

- 不额外发请求，一个页面就能拿到整页房源 + 下一页链接 + 总条数；
- 不需要登录接口、不需要 cookie 注入；
- 地址栏脚本**全程键盘键入**（Chrome 会拦截粘贴进地址栏的 `javascript:`，这是防 paste-jacking 机制）。

模块划分：

```
├─ GetCity.py            城市扫描（按钮①）
├─ run.py                翻页采集 + Excel 写出（按钮②）
├─ GetMultiCity.py       从扫描结果筛选「需翻页」城市
├─ cu_client.py          常驻 PowerShell 通道（桌面控制，无黑窗口）
├─ city_map.json         671 个城市 → 子域名映射
├─ config.json           采集参数与反爬间隔
├─ tools/
│   ├─ cu_server.ps1     常驻服务：窗口枚举 / 按句柄激活 / 键盘输入 / 剪贴板 / 截图
│   └─ computer_use.ps1  原始单次调用版本（调试用）
└─ pro/
    ├─ app.py            tkinter 双按钮界面 + 定时调度
    ├─ engine.py         扫描 / 监控编排（两种任务共用一套循环）
    ├─ store.py          SQLite 存储与去重（URL 唯一键）
    ├─ dbview.py         只读数据库查看器
    └─ res/              打包资源（城市映射、配置、PowerShell 脚本）
```

### 数据库结构

| 表 | 关键字段 |
|---|---|
| `cities` | city, province, url, has_results, need_paging, total, pages, updated_at |
| `listings` | url(唯一), city, province, data(JSON 13 字段), first_seen, last_seen |
| `runs` | kind(scan/monitor/monitor_custom), started_at, finished_at, stats(JSON) |

重复运行时，新房源入库、老房源只更新 `last_seen`，不会重复堆积。

---

## 五、从源码运行 / 自行打包

```bash
# 依赖（仅源码运行需要）
pip install openpyxl pyinstaller

# 运行界面（需要 Python 3.9+，含 tkinter）
python pro/app.py

# 打包独立 exe（在 pro 目录下执行）
pyinstaller --onefile --windowed --clean --noconfirm \
  --name "58同城房源监控系统" \
  --paths ".." \
  --hidden-import GetCity --hidden-import run --hidden-import store \
  --hidden-import engine --hidden-import cu_client --hidden-import dbview \
  --add-data "res/city_map.json;res" \
  --add-data "res/config.json;res" \
  --add-data "res/tools/computer_use.ps1;res/tools" \
  --add-data "res/tools/cu_server.ps1;res/tools" \
  app.py
```

---

## 六、免责声明

本项目仅用于个人学习与技术研究，采集的是网站公开展示的房源列表信息，请自行控制访问频率、遵守目标网站的服务条款与 robots 协议。
因使用本工具产生的任何后果（包括但不限于账号被限制、数据准确性、法律风险）由使用者自行承担。
请勿用于商业转售、批量倒卖数据等用途。

---

## License

MIT
