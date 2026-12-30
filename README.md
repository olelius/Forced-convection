# 强迫对流换热实验系统

Windows 桌面上位机。Vue 3、TypeScript、SVG 与 ECharts 负责界面，Python 负责四从站读取、换算、判稳、采集和导出。前端随 EXE 内联加载，不需要另启网页服务器。V1 对照基线为 `b2a0266`。

## 实验室使用

1. 将 `dist/强迫对流换热实验系统.exe` 放在独立、可写的目录中。要沿用当前实验参数请一并复制 `dist/config.ini`；只复制 EXE 时首次运行会生成默认配置和临时数据库，不要复制旧的 `experiment.db`。目标电脑需具备 Microsoft Edge WebView2 Runtime 和对应串口驱动，不需要安装 Python 或 Node.js。
2. 接好仪表后启动 EXE。右上角选择实际的试验台串口；默认显示枚举到的最后一个端口，不代表它一定是试验台。插拔后可在参数窗口刷新列表。点击「开始」才会访问串口。
3. 平板示意图、右侧 16 路读数与温度曲线联动。单击通道选择测点，单击图例切换对应曲线；切换「分布 / 功率 / 动压」查看已有数据。放大曲线后可缩放、拖动并保存 PNG。测点分布是示意，不应据此认定传感器的实物位置或接线。
4. 「暂停」后可手动采集。达到原稳态条件也会自动暂停，确认提示后点击「采集」才写入一组数据；采集完成自动打开数据查询。点击「开始」继续，历史判稳窗口保持不变。
5. 「数据查询」可刷新、选中或右键删除记录、保存 Excel 或 TXT。导出保持功率、风压、来流、通道 1～16、圆柱的 20 列与原有单位；电压、电流仍入库，室温只显示。超过十组也会完整导出。

**沿用 V1 的临时记录机制**：启动与确认退出时会清空当前目录 `experiment.db` 的实验表，清除数据也会删除当次记录。请及时导出，勿与旧程序共用运行目录。退出时可选「保存并退出」；取消另存为或保存失败不会退出并清空记录。曲线缓存不是实验档案。

## 协议与判稳基线

使用同一串口、Modbus RTU、38400、8N1，按顺序轮询，相邻从站间等待 30 ms。四个从站共用底层串口，有效读取超时 2 秒。寄存器地址为程序中的原始起始值。

| 从站 | 功能码 | 起始地址 | 数量 | 换算 |
| --- | --- | ---: | ---: | --- |
| 1 | 04 | 0 | 2 | 电压 ×0.003，电流 ×0.02，功率为两者相乘 |
| 2 | 03 | 4 | 1 | 动压 ×3，结果 >10000 Pa 则置零 |
| 3 | 03 | 40 | 16 | 通道 1～16，原始值 63488 置零，否则 ÷10 |
| 4 | 03 | 40 | 3 | 来流、室温、圆柱，同一温度换算规则 |

- 任一站读取失败不更新整帧，不补点、不把旧帧拼入新读数。按原规则置零的异常值只增加提示，不额外改变判稳条件。
- 各平板通道须积累 `num` 点且极差均严格小于 `Temperature`；圆柱与前一次比较值之差不大于该阈值。动压非零、电压 ≥0.5 V，且电压或动压相对基准变化严格超过各自阈值。
- `config.ini` 默认值：Voltage=0.15、Pressure=1000、Temperature=0.4、Timing=100、num=800。开始获得数据后锁定本次判稳参数。Timing 是目标定时器间隔，不是每轮串口读取的实测耗时。原查询窗口打开时的 1000 ms 调度行为保留。
- 状态圆环仅代表样本积累进度；100% 不代表已判稳。曲线只保留最近 2400 帧，与判稳窗口独立。

## 开发与构建

本次构建环境为 Windows x64、Python 3.11.4、Node.js 22.17.0。以下命令在仓库根目录的 PowerShell 中执行，已有虚拟环境无需重复创建。

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
Push-Location frontend
npm.cmd ci
Pop-Location
.\.venv\Scripts\python.exe -B build_desktop.py
```

构建脚本依次执行前端类型检查与打包、Python 测试、隐藏 WebView2 联调、PyInstaller 单文件打包和 EXE 自检。输出目录为 `dist/`，已有的发布配置不覆盖。只运行编译后的开发版使用 `.\.venv\Scripts\python.exe main.py`，它会使用项目根目录的配置和临时库。

| 入口 | 用途 |
| --- | --- |
| `backend/communication.py`、`backend/acquisition.py` | 轮询、后台线程、暂停与绘图增量 |
| `backend/measurements.py` | 不依赖 GUI 的换算与判稳 |
| `backend/records.py`、`backend/settings.py` | 数据库、导出及配置 |
| `backend/bridge.py`、`main.py` | 桌面命令、原生对话框与运行入口 |
| `frontend/src/App.vue`、`frontend/src/components/` | A+C 主界面及组件 |
| `tests/` | 临时库、串口字节回放、WebView2 交互验证 |

单独验证：`.\.venv\Scripts\python.exe -B -m unittest discover -s tests`；前端构建后可执行 `.\.venv\Scripts\python.exe -B -m tests.desktop_smoke`。EXE 的 `--self-check` 参数使用临时目录、隐藏窗口和空端口列表，退出码 0 表示桌面资源与桥接自检通过。以上均不能替代试验台实物联调。
