# VBA-mapmod 逆向分析报告

> 目标：搞清 `vba-mapmod`（修改版 VisualBoyAdvance 1.72）「走一遍迷宫即可在后台自动拼出完整地图」的生成逻辑，为自研 MapStitcher 小工具提供参考。
> 分析对象：`D:\tools\MapStitcher\vba-mapmod\VisualBoyAdvance.exe`
> 分析日期：2026-12-17
> 工具：REA (Reverse Engineer Anything) v7.1.0 + 静态二进制证据交叉验证

---

## 0. 结论先行（TL;DR）

vba-mapmod 的地图拼接本质上是一个**基于像素重叠的滚动式全景拼接（scroll-based panorama stitching）**算法，不依赖地理位置信息、也不解析游戏内部地图数据，纯粹"看图说话"：

1. **抓屏**：每隔 N 帧（Snap Frequency，默认 9），从模拟器帧缓冲里抓一帧画面，**剔除 OBJ（精灵）图层**，只保留背景层（BG0–BG3）。
2. **匹配**：拿新抓的帧，在**已拼好的大画布**上做二维滑动搜索，寻找一个偏移量 `(dx, dy)`，使得重叠区域的像素与画布对应区域"足够一致"。一致性判据是 **RGB 逐像素容差比较**（默认每通道差 ≤ 30）。
3. **融合**：找到最佳偏移后，把新帧没有覆盖到的新区域**拷贝/补充**进画布，画布随之向四周扩张。
4. **输出**：Stop Record 时把整块画布保存为 24 位 BMP，文件名 `ROM主名-<最小可用序号>.bmp`；可选 `-map.log` 记录每次成功拼接时的帧号，用于分析动画周期。

**这正是用户遇到的现象的根因**：判定"重合"用的是**当前帧像素 vs 已拼画布像素的直接比对**。水池波纹这类动态背景在两帧之间像素颜色发生变化，超出 RGB 容差，重叠区域就"对不上"，拼接失败。只有当水波恰好荡漾到与画布中**完全相同的那一相位**（像素值一致/在容差内）时，才会判定重合。因此动态地图必须靠调节 Snap Frequency 去"踩"动画的同相位帧。

---

## 1. REA 分析过程与可复现证据

> 说明：REA 的深度函数级反编译（decompile / function / decompile-all）需要绑定 Ghidra 或 IDA 分析引擎。本机只装有 JDK 22、未安装 Ghidra/IDA，因此 REA 的 `analyze` / `inspect` 深度通道返回 `provider_unavailable`（见附录 A）。本轮实际执行的是 REA 全部**免引擎（execution-free）**静态探针，配合二进制证据完成分析。所有命令可原样复现。

### 1.1 文件身份（REA `inspect-artifact`，实测）

| 属性 | REA 实测值 |
|---|---|
| 文件 | VisualBoyAdvance.exe |
| SHA-256 | `90dc8a7b0967c82c4a27550b135b3bf1db1899ae6a0beee5a9072eae8976508a` |
| 格式 / 架构 | PE32 / x86 (386, 32-bit) |
| 大小 | 1,306,706 bytes |
| ImageBase | `0x400000` |
| 观测 | root-manifest，未加壳（无 UPX 段），资源节 64 项 |

REA 给出的 `next_probes` 明确指向：`inspect_pe_imports`、`inspect_native_exports`、`inspect_pe_resources`、`inspect_binary_hardening`，以及需绑定分析引擎的 `open_binary`。前四项本轮均已执行。

### 1.2 导入表（REA `inspect-pe-imports --detail complete`，实测）

| DLL | 导入函数数 | 意义 |
|---|---|---|
| MFC42.DLL | 286 | MFC 图形界面框架 |
| USER32.dll | 105 | 窗口/消息/菜单 |
| MSVCRT.dll | 81 | C 运行时 |
| KERNEL32.dll | 42 | 文件/内存 |
| **GDI32.dll** | **45** | **位图抓取与处理核心** |
| OPENGL32.dll | 21 | 3D 渲染后端 |
| WSOCK32.dll | 17 | 联机 |
| AVIFIL32.dll | 10 | AVI 录制 |
| ADVAPI32 / SHELL32 / comdlg32 / WINMM | 少量 | 注册表/对话框/多媒体 |

GDI32 中与拼图直接相关的 API（REA 实测导出）：

```
CreateCompatibleDC, CreateCompatibleBitmap, CreateDIBSection, CreateDIBitmap,
GetDIBits, SetDIBits, SetDIBitsToDevice, StretchDIBits, BitBlt, StretchBlt,
SetStretchBltMode, GetObjectA, GetDeviceCaps, CreateBitmap, DeleteDC, DeleteObject, ...
```

→ 证实其抓屏链路为：**屏幕/帧缓冲 → CreateCompatibleDC + BitBlt/StretchBlt → GetDIBits 取 DIB 像素 → 逐像素处理 → SetDIBits/BMP 写出**。这是"直接比对像素"拼接方案的技术底座。

### 1.3 导出表（REA `inspect-native-exports`，实测）

- 导出函数 **202 个**，其中 **201 个全部是 CxImage 库函数**（`CxImage::GetPixelColor`、`CompareColors`、`GetOffset/SetOffset`、`IsInside`、`CreateFromHBITMAP`、`Draw`、`Tile`、`Load/Save` 等）。
- 非 CxImage 的仅 1 个（`??4tagCxTextInfo...`，也是 CxImage 附属）。

→ 关键推论：mapmod **静态链接了 CxImage 图像库并整库导出**；`CxImage::CompareColors(byte*,byte*)`、`GetPixelColor(x,y)`、`GetOffset/SetOffset`、`IsInside` 正是实现"像素比对 + 偏移搜索 + 画布合成"的现成构件。mapmod 自身的拼图逻辑函数未导出（内部符号），只能靠函数级反编译取得，详见附录 A。

### 1.4 PE 资源 / UI 字符串（REA `inspect-pe-resources` + 字符串提取）

REA 资源扫描：资源节 64 项，含 RT_DIALOG(43)、RT_STRING(11)、RT_MENU、RT_GROUP_ICON 等。从 PE 中提取到的 UTF-16 / ASCII 字符串精确还原了 Map 功能界面：

```
菜单 &Map :  Start Record | Stop Record | &Log | &Options... | Customize...
Map Options 对话框 :
   Map Base:            (基准图层的设定)
   Max map offset:      (最大偏移量)
   Preview frequency: 1 / N
   RGB tolerance:
   Snap frequency: 1 / N   (单位: system frame(s))
   Start:
日志/文件 :
   %s-%u.bmp        (地图输出)
   %s-map.log       (拼接帧日志)
   "Cannot create maplog file."
   "RGB tolerance must be in [0, 255]."
   "Max Offset must be in [1, 120]."
   "Preview Frequency must be greater or equal to 1."
   "Snap Frequency must be greater or equal to 1."
窗口控件 : VbaBitmapControl / MapDisplay / MapView (1/4 缩略图)
第三方库痕迹 : CxImage (JPEG/PNG/BMP 编解码)
```

第三方图像库 CxImage 的 mangled 符号（REA 导出表印证）中，与拼图相关的原语：
`GetPixelColor(x,y)`、`CompareColors(p1,p2)`、`IsInside(x,y)`、`GetOffset/SetOffset`、`CreateFromHBITMAP`、`Blend`、`Draw`、`Tile`。

### 1.5 产物分析（旁证）

| 文件 | 实测 | 说明 |
|---|---|---|
| `FF5A_C-1.bmp` | 480×687，24bpp | 一张已拼好的隐藏迷宫全图（GBA 单屏 240×160，输出为其 2× 分辨率量级） |
| `FF5A_C.sgm` / `FF5A_C1.sgm` | gzip 数据（gzip magic `1f 8b`） | VBA 存档状态（save state），非地图产物；用于复现实验场景 |
| `目标效果.mp4` | 770×786，115.13 s，H.264 | 演示录屏：人物走动 → 背景被逐帧拼接成完整地图 |

---

## 2. 地图生成逻辑（完整梳理）

### 2.1 数据流

```
[GBA 帧缓冲]
     │  ① 每帧渲染时，取"用户图层设定中除 OBJ 外"的背景合成结果
     ▼
[当前屏幕位图 240×160]  ── ② Snap Frequency 控制是否取样 ──▶ [候选帧 CxImage]
     │                                                          │
     │                                                  ③ 在画布上滑动搜索
     │                                                     偏移 (dx,dy)
     ▼                                                          ▼
[1/4 缩略图窗口实时预览]  ◀── ④ Preview Frequency ── [已拼大画布 CxImage]
     │
     │  ⑤ Stop Record
     ▼
[ROM主名-<N>.bmp]  + 可选 [ROM主名-map.log]
```

### 2.2 关键步骤逐条说明

**① 取哪一层（图层选择）**
readme 明确：每次拼凑取的是"图层显示设定（Options→Video→Layers）中除去 OBJ 层"的画面。OBJ 是精灵（人物、敌人、动态物件），必须剔除，否则人物会留在地图上。用户可再关掉某个 BG 层来分层拼接（如先 BG0/BG1，再 BG3/BG4，手工叠加）。这解释了 why 输出是"纯背景地图"。

**② 何时取样（Snap Frequency）**
默认 9：跳过 8 帧，在第 9 帧拼一次。取样频率是"用时间换稳定"的核心旋钮：
- 静态地图：任意频率都行。
- 动态地图（水波/闪烁）：必须调到与动画周期匹配，使每次取样落在**同一动画相位**的帧上。readme 推荐流程：Snap=1 先录一段 → 看 `-map.log` 里成功拼合的帧号 → 推出动画周期 → 把 Snap 设为该周期（或其约数/倍数）。

**③ 如何匹配（重叠搜索 + RGB 容差）——最关键**
这是整个算法的心脏，也是动态元素问题的根源：

- 把候选帧与"已拼大画布"做二维平移搜索，尝试各种整数偏移 `(dx,dy)`。
- 对每一个候选偏移，计算重叠区域内像素的一致性。判据来自 readme、并被 exe 字符串 `RGB tolerance must be in [0,255]` 印证：

  ```
  pixel_equal(p1,p2) := |R1-R2| <= T && |G1-G2| <= T && |B1-B2| <= T     (默认 T=30)
  ```

  对应 CxImage 的 `CompareColors()` / `GetPixelColor()`。
- 约束：新片断与已有画布的**重叠部分必须足够大**，否则视为无效。约束由 **Max map offset（默认 120）** 控制：`偏移量 = |X绝对偏移| + |Y绝对偏移|`，超过上限就拒绝这次拼接（防止"过快地移动导致重叠太少而错拼"）。
- 只有存在满足容差且重叠充分的偏移，才判定"两帧重合"，执行融合；否则本帧丢弃，等待下一帧。若场景移出太远导致长时间无法拼合，用户需把场景移回来重新提供重叠区。

**④ 何时刷新预览（Preview Frequency）**
默认 1：每成功拼一次就更新一次 1/4 缩略图（`VbaBitmapControl`）。用户靠缩略图判断当前位置是否正确被拼入，指导行走。

**⑤ 输出（BMP + 日志）**
- Stop Record：把画布存为 `ROM主名-<N>.bmp`（24 位），N 取 1..1000 中最小可用值（如已有 `-1`、`-3`，下次用 `-2`）。对应字符串 `%s-%u.bmp`。
- Log 开启时写 `ROM主名-map.log`，记录每次成功拼合时的已显示帧数，用于反推动画周期。对应字符串 `%s-map.log`。

### 2.3 参数一览（默认值来自 readme，范围来自 exe 校验字符串）

| 参数 | 默认 | 合法范围 | 作用 |
|---|---|---|---|
| Snap Frequency | 9 | ≥ 1 | 每 N 帧取样一次 |
| Preview Frequency | 1 | ≥ 1 | 每 M 次拼接刷新预览 |
| RGB tolerance | 30 | [0,255] | 像素判等的每通道容差 T |
| Max map offset | 120 | [1,120] | 允许的绝对 X+Y 偏移上限，保证足够重叠 |

---

## 3. 为什么动态元素（荡漾的水）难以正确拼接

这是用户特别关注、也是仿制工具必须正面解决的问题：

- 算法把"重合"定义为**像素值在容差内一致**。已拼画布里的水面是**某一时刻的一帧快照**。
- 水波是周期动画：当前帧的水在 (x,y) 处的 RGB 随相位变化。若当前相位与画布中记录相位不同，该区域 `|ΔR|,|ΔG|,|ΔB|` 超容差 → 重叠区比对失败 → 整帧找不到合格偏移 → 判定不重合。
- **只有当水波荡漾到与画布中完全相同的相位**（像素重新落在容差内），比对才通过。用户原话"需要水荡漾成截图中一模一样的，才会判定重合"完全符合这一机制。
- vba-mapmod 给出的官方缓解手段：
  1. 用 Log 分析动画周期，把 Snap Frequency 调成周期整数倍，使取样总是同相位；
  2. 增大 RGB tolerance，忽略颜色变化细微的动画（对大幅水波无效）；
  3. 分层拼接（关掉含动画的 BG 层），事后手工叠加。

**局限**：此法对"背景动画"是被动适应，无法真正"去除"动画——拼接结果会冻结动画的某一相位。

---

## 4. 对自研 MapStitcher 的设计启示

（供后续步骤参考，本报告不展开实现）

1. **核心可复用**：二维滑动搜索 + 重叠区像素容差比对 + 画布扩张 + 分层思路，是可行且已被验证的主干。
2. **必须改进动态元素处理**（相对 vba-mapmod 的痛点）：
   - 不只比 RGB 绝对值，可对"变化区域"做**多帧众数/中值合成**（同一位置取多帧里出现最多的静态像素），抑制水波；
   - 或引入**特征点/描述子匹配**（如 ORB/SIFT）只对齐不动的结构，动态区域用最新帧或遮罩排除；
   - 或对用户标注的"动态 ROI"降权/忽略，仅用静态区域算偏移。
- **抓屏方式**：本工具面对"任意游戏窗口"，用 Windows GDI `BitBlt/PrintWindow` 或 DXGI 桌面复制抓屏，等价于 vba-mapmod 的 GDI GetDIBits 链路，但作用于通用窗口而非模拟器帧缓冲。
3. **控制采样**：同样提供 Snap Frequency、RGB tolerance、Max offset 三个旋钮，并提供"只抓背景、不抓人物"的选项（一是靠光学字符/颜色排除 HUD，二是让用户框选静态区域）。
4. **输出**：全景画布 + BMP/PNG。

---

## 附录 A：REA 深度反编译引擎状态（待办）

如需函数级伪代码（真正的 `decompile` / `function` / 交叉引用），需为 REA 配置分析引擎：

- 方案一（免费）：安装 **JDK 25+** 与 **Ghidra 12.x (≥12.2)**，设置 `GHIDRA_INSTALL_DIR`，重跑 `rea setup` 并重启客户端，然后：
  ```
  rea open_binary <exe> --provider ghidra
  rea decompile-all <checkout> --provider ghidra
  ```
- 方案二（商业）：配置 IDA（`REA_IDA_MCP_CONFIG`）。
- 网络备忘：本机直连 GitHub 受限，`gh-proxy.com` 可作下载加速；JDK25 镜像约 141 MB、Ghidra 12.2 约 570 MB，下载成本较高，故本轮未安装。

可复现的 REA 命令（本轮实际执行）：

```bash
cd D:\tools\REA
rea inspect-artifact "D:\tools\MapStitcher\vba-mapmod\VisualBoyAdvance.exe" --format json
rea analyze      "…\VisualBoyAdvance.exe" --format json     # 返回 provider_unavailable（需 Ghidra/IDA）
rea inspect-pe-imports      "…\VisualBoyAdvance.exe" --detail complete --format json
rea inspect-native-exports  "…\VisualBoyAdvance.exe" --format json
rea inspect-pe-resources    "…\VisualBoyAdvance.exe" --format json
rea inspect-binary-hardening"…\VisualBoyAdvance.exe" --format json
```

---

## 附录 B：证据分级

| 结论 | 来源 | 可信度 |
|---|---|---|
| 像素 RGB 容差判等（T=30） | readme 明文 + exe 字符串校验信息 | 高 |
| 每 N 帧取样（Snap=9） | readme + Map Options UI 字符串 | 高 |
| 剔除 OBJ 层 | readme 明文 | 高 |
| 最大偏移上限（Max offset=120） | readme + exe 字符串校验信息 | 高 |
| BMP/LOG 命名 | readme + exe 格式串 `%s-%u.bmp` / `%s-map.log` | 高 |
| 用 GDI32+CxImage 抓屏与像素比对 | REA 导入表/导出表实测 | 高 |
| 二维滑动搜索、融合扩张画布 | readme"偏移量/相交"语义 + 算法常识推断 | 中（函数级反编译可进一步坐实） |
| 动态元素必须同相位才重合 | readme 动画处理说明 + 像素比对原理 | 高 |
