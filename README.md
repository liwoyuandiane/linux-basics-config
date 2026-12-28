# collect_hw_info.sh

**一个 Bash 脚本 + 两个静态二进制，在完全离线的 Linux 机器上采集硬件配置，导出一张能直接粘进资产台账的 Excel 表。**

无需联网、无需安装包、无需编译、不写系统目录。插上 U 盘敲一行命令，得到 `collect_hw_info.xls`。

---

## 仓库文件（U 盘里只放这 3 个）

| 文件 | 作用 | 目标架构 |
|---|---|---|
| `collect_hw_info.sh` | 主脚本，采集 + 导出 | 通用 Bash |
| `smartctl.aarch64` | 静态编译的 smartctl 7.5 | ARM64：飞腾 FT-2000/4、腾锐 D2000、鲲鹏 920 |
| `smartctl.amd64` | 静态编译的 smartctl 7.5 | x86_64：CentOS / 普通 PC 服务器 |

> `README.md` 是仓库文档，不需要拷进 U 盘；完整说明内置在 `--help-full`（`-H`），单文件离线也能查。
> 不要额外带 `.deb` / `.rpm` 安装包或 Python 文件：探针源码已内嵌在 `.sh`，运行时生成临时文件、退出即清理。

已在银河麒麟桌面 / 服务器 V10、CentOS 6.7 / 7.6、精简版 x86 系统等机型上验证；缺失命令自动跳过，不中断导出。脚本按 **GNU coreutils / GNU grep / GNU sed** 编写，BusyBox 等精简环境不在支持范围。

---

## 两个静态二进制的来源（重要）

**这两个文件不是本项目编译的，也不是 smartmontools 官方发布的**，来自第三方静态构建项目 [perryflynn/static-binaries](https://github.com/perryflynn/static-binaries)。

### 直接下载链接

| 本仓库文件名 | 架构 | 下载直链 | 大小 |
|---|---|---|---|
| `smartctl.aarch64` | ARM64v8 (aarch64) | <https://files.serverless.industries/bin/smartctl.aarch64> | 约 1.9 MB |
| `smartctl.amd64` | x86_64 (amd64) | <https://files.serverless.industries/bin/smartctl.amd64> | 约 1.9 MB |

```bash
curl -fLO https://files.serverless.industries/bin/smartctl.aarch64
curl -fLO https://files.serverless.industries/bin/smartctl.amd64
chmod +x smartctl.aarch64 smartctl.amd64
```

### 相关链接

| 用途 | 链接 |
|---|---|
| 构建源码与 CI 配置 | <https://github.com/perryflynn/static-binaries> |
| 二进制下载目录（含全部架构与 `info.txt`） | <https://files.serverless.industries/bin/> |
| 该项目的 Releases（**sha256 + GPG 校验文件在这里**） | <https://github.com/perryflynn/static-binaries/releases> |
| 项目说明 | <https://serverless.industries/2023/07/02/static-binaries.en.html> |
| ARM 架构恢复构建的公告（2025-11-23） | <https://serverless.industries/2025/11/23/static-binaries-update.en.html> |
| smartmontools 上游官网 | <https://www.smartmontools.org/> |
| smartmontools 官方 GitHub（2025-06-01 起为官方上游仓库） | <https://github.com/smartmontools/smartmontools> |
| 官方下载与安装说明 | <https://www.smartmontools.org/wiki/Download> |
| 官方 Releases / 源码 tarball | <https://github.com/smartmontools/smartmontools/releases> |

### 版本与校验

- 二进制对应 **smartmontools 7.5**（上游 2025-04-30 发布）。
- 该项目为每个工具提供 **sha256 + GPG** 校验，见上表 Releases 页面；下载目录另有 `info.txt` 记录构建信息。
- **本 README 不写死 sha256 值**：下载站会重新构建并覆盖文件（目录时间戳会变），写死的哈希只会过期误导人。建议每次下载后核对，并把确认过的值记进自己的发布台账或 `SHA256SUMS` 文件：

```bash
sha256sum smartctl.aarch64 smartctl.amd64     # 与上游 Releases / info.txt 对照
file smartctl.aarch64 smartctl.amd64          # 应显示 statically linked
ldd  smartctl.amd64                           # 应显示 not a dynamic executable
./smartctl.amd64 --version                    # 能打印版本即可用
```

> 涉密或生产环境建议在受控机器上**自行静态编译**，见下方「自行构建」。

### 为什么不用发行版安装包

[smartmontools 官方](https://www.smartmontools.org/wiki/Download) 对 Linux 只提供源码 tarball，预编译 `.deb` / `.rpm` 是各发行版自己打包的，可按 [pkgs.org](https://pkgs.org/download/smartmontools)、[archive.ubuntu.com](https://archive.ubuntu.com/ubuntu/)（x86）、[ports.ubuntu.com](https://ports.ubuntu.com/ubuntu-ports/)（ARM）等站点检索。

这些包都是**动态链接**，有各自的 glibc 基线：Ubuntu 24.04 的包要 `libc6 >= 2.38`，Ubuntu 22.04 要 `>= 2.34`，RHEL 9 系要 `GLIBC_2.34`。而 Kylin 桌面 V10 是 glibc 2.31、服务器版 2.28、CentOS 7 是 2.17、CentOS 6 是 2.12 —— 高基线编的程序在低版本系统上直接报 `GLIBC_x.xx not found`。

静态链接把依赖打进二进制自身，同一个 `aarch64` 文件就能通吃 2.28 / 2.31 / 更新版本，所以本项目只带两个文件。脚本本身也已移除 deb/rpm 自动解包逻辑，不再需要找包。

### 自行构建（可选，最可控）

```bash
# 在对应架构的构建机上，用官方 7.5 源码
tar xf smartmontools-7.5.tar.gz && cd smartmontools-7.5
./configure LDFLAGS="-static" --disable-shared --disable-nls
make -j"$(nproc)"
ldd src/smartctl        # not a dynamic executable
cp src/smartctl ../smartctl.aarch64     # 或 ../smartctl.amd64
```

构建机需要 `glibc-static libstdc++-static gcc-c++`（RHEL 系）或 `libc6-dev libstdc++-dev g++`（Debian 系）。官方源码 tarball 用 OpenPGP key `FF3AEFF5` 签名，指纹 `0C95 77FD 2C4C FCB4 B9A5 9964 0A30 812E FF3A EFF5`。

**文件名不能随意改**：脚本按 `uname -m` 查表匹配文件名里的架构关键字（`aarch64` / `arm64`、`amd64` / `x86_64` 等），改成 `smartctl-arm` 之类会识别不到。

### 许可说明

- `collect_hw_info.sh` 为本仓库脚本，许可见仓库根目录的 `LICENSE` 文件（MIT）。
- 随附的两个 `smartctl` 二进制由第三方从 [smartmontools](https://github.com/smartmontools/smartmontools) 源码静态编译，smartmontools 使用 **GNU GPL v2**（见上游 [COPYING](https://github.com/smartmontools/smartmontools/blob/main/COPYING)）。本仓库仅做未经修改的再分发。
- 若你二次分发这些二进制，请保留上游许可信息并提供源码获取途径（上面的官方仓库 / 源码 tarball 链接）。

---

## 快速开始

```bash
sudo bash /media/usb/collect_hw_info.sh /media/usb
```

输出 `collect_hw_info.xls`，用 Excel / WPS / LibreOffice 直接打开。**四条必守**：① 必须 `sudo` / root（SMART ioctl 需要 `CAP_SYS_RAWIO`）；② 两个静态文件 `chmod +x`；③ 文件名别改；④ 正常巡检不用删旧 `.xls`，脚本是追加页签。

页签名为 `<3位序号>-<硬盘SN>`，整机 DMI 序列号读不到时退回第一块硬盘 SN、再退回主机名；序号按十进制递增，`008 → 009 → 010` 均正常（页签名始终 ≤ 31 字符）。**单文件最多 255 个页签**（`MAX_SHEETS=255`，v5.24 起），不会自动分卷；第 256 次执行报错退出（`exit 1`）、原文件一字节不改，按提示「备份 → 删除 → 重试」即可。序号按现有页签个数 + 1 递增，页签名改成汉字 / 别名也不影响续编；删掉中间页签可能重复编号（页签名带 SN 不会同名）。并发由 `flock` 串行化，残留的空 `.xls.lock` 是设计上的锁载体，属正常。

---

## 输出内容

**Excel XML Spreadsheet 2003 (.xls)**：纯 XML 文本、6 列紧凑表格、七节，重复执行追加新页签。

| 节 | 内容 |
|---|---|
| 一、基本信息与系统版本 | 主机名 / 采集时间 / 设备序列号；操作系统、架构、内核、BIOS、主板、制造商 |
| 二、CPU 信息 | 路数、每路核心、物理核心总数、SMT、NUMA、每颗插槽明细 |
| 三、内存信息 | 厂商（DMI 原文）、总容量、内存条数量、SN 逐条汇总、类型 / DDR 代数、插槽明细 |
| 四、硬盘与 SMART 通电信息 | 厂商 / 系列 / 型号 / 接口 / 机械·固态 / SN；RAID 检测；通电时长 / 次数 / 健康 / 温度；寿命计数；出厂装配日期；SMART 后端来源 |
| 五、网卡信息 | 接口名 / MAC、型号、状态、速率、IP，同一行续 `ethtool` 链路健康原文 |
| 六、GPU、驱动与软件版本 | 显示控制器 / NVIDIA 卡驱动；各控制器驱动与固件版本、`sshd` 版本、常用软件探测 |
| 七、硬盘分区与挂载信息 | 紧凑 6 列树形表 + 两行汇总 |

`-d` 时每块盘追加一章「硬盘详细信息与性能测试」，分区与挂载表始终排最后。**所有值按设备 / 内核原文回显，不推断品牌、不解读私有码、不把「未检测到」写成「没有」**；读不到写「未提供 / —」或「未安装」，以设备标签为准。逐项数据边界、版本沿革与列宽口径见 `./collect_hw_info.sh -H`（内置，无需联网）。

---

## 命令行

```
用法: collect_hw_info.sh [选项] [输出目录]

  -h, --help              简短用法
  -H, --help-full         完整说明（内置，单文件离线可查）
  -v, --version           版本号
  -d, --disk <设备>       附带硬盘性能测试，可多次指定（自动去重）
  -s, --size <大小>       测试文件大小，默认 10G（K/M/G）
  -p, --test-path <目录>  测试文件写入目录，默认 /tmp
  -o, --output <文件>     指定输出 .xls（优先于位置参数，只能给一次）
  -c, --check-sn [文件]   只检查页签 SN 是否重复，不采集/不写文件（不给文件名默认 collect_hw_info.xls）
  --                      结束选项解析
```

示例：`sudo ./collect_hw_info.sh -o /tmp/机房A-01.xls`、`sudo ./collect_hw_info.sh -d /dev/sda -d /dev/sdb -s 5G`。
只检查不采集：`./collect_hw_info.sh -c`、`./collect_hw_info.sh -c /tmp/机房A-01.xls`。
**导出完成后会自动按页签名里的 SN 检查是否重复采集**：重复组醒目列出页签与 SN（纯提示，不算 `[WARN]`/`[ERROR]`、不影响退出码、不写文件）；`-c` 复用同一套检查但不采集。文件不存在 / 不可读 `exit 2`。
参数 / 路径类型错误统一 `exit 2`，采集 / 写盘 / 加锁等硬错误 `exit 1`，性能项未测成 `exit 0`。
环境变量：`SMARTCTL_BIN`（指定 smartctl，优先级最高）、`SMART_PY`（指定 python3，自检不过自动回退）、`SMART_FORCE_NATIVE=1`（强制内嵌 ioctl 探针，仅对照测试用）。

---

## SMART 四级后端回退

| 优先级 | 来源 |
|---|---|
| ① | `SMARTCTL_BIN` / 同目录 `smartctl.<架构>`（当前部署命中这一级） |
| ② | 系统 PATH 里的 `smartctl` |
| ③ | 内嵌 Python 原生 ioctl 探针（零安装零携带，仅依赖系统 python3） |
| ④ | 全部不可用：通电信息留空，其余硬件信息照常导出 |

每个候选先跑 `--version` 启动预检，架构不符或 glibc 过旧自动跳过试下一个；实际命中的**来源级别 + 版本 + 路径**写进日志和 Excel。日志 `[WARN]` / `[ERROR]` 行数与「执行结果汇总」计数严格一致，候选跳过、可选工具缺失等说明性信息走 `[INFO]`，不计入警告。

---

## 常见问题（速查）

- **厂商 / 系列 / SN 显示「—」或「未提供」**：固件没报的字段任何程序都读不出，以盘体标签为准。脚本 v5.21.8 起删除「型号前缀 → 中文品牌」规则表，刻意不猜品牌；硬盘 SN 有六级回退，读不到会在「采集说明」写明来源。
- **内存条数量 0 / 厂商「未提供」**：`dmidecode` 只是解析器，缺它时脚本用 python3 解析 `/sys/firmware/dmi/tables/DMI` 的 Type 17；没有 SMBIOS 表才按真实原因提示，不再笼统写「虚拟机 / 非 root / ARM」。
- **出厂日期显示 `2602`**：FARM 是希捷私有码，v5.24.2 起原始值原样写入、不猜年周；准确生产日期看盘体标签 `DOM`（精确到日）。
- **能不能看出组没组 RAID**：只回显 `/proc/mdstat`、sysfs MD 成员盘、PCI `class 0x0104` 控制器、`scsi_host` 驱动名原文，事实计数不推断阵列级别；硬件卡后的逻辑盘会藏起成员盘，请以 RAID 卡管理工具 / BIOS 为准。Btrfs / ZFS / LVM 不在范围。
- **硬件 RAID 卡逻辑盘读不到通电、却不报警告**：v5.24.7 起属**预期行为**（与虚拟机 / 云块存储同款）——写「环境说明」含判据原文、保留「提示」行、日志降 `[INFO]`、不计警告。取物理盘信息用 `smartctl -d megaraid,N -i /dev/sda`（N 从 0 试）或进卡管理工具 / BIOS。**台账注意**：这类机器上 `sda` 的 SN / 厂商是逻辑盘原文，不是背后物理盘的。
- **旧版生成的 .xls 还能追加吗**：能，**直接继续用就行，不用删掉重新生成、也不用 `-o` 另存**——脚本默认输出到当前目录的 `collect_hw_info.xls`，检测到已有文件就在原文件里追加新页签（检测到旧版页签会打 `[INFO]` 并写「版本提示」行），原页签一字不动。v5.26.6 起，若文件被 Excel/WPS 改写过 `<Styles>`，追加前会补齐缺失的样式定义，新页签格式与旧版一致。Excel「另存为」的二进制 OLE2 `.xls`、缺 Workbook 开闭标签的半截文件会拒收，原文件一字节不改。若文件正被 Excel/WPS / OneDrive 占用，追加会报「替换文件失败」并提示关闭后重试（v5.26.5 起），原文件同样不变。
- **为什么输出 `.xls` 不是 `.xlsx`**：Excel XML Spreadsheet 2003 是纯 XML，Bash 直接拼字符串即可，不需要任何库或目标机的 Excel 模块。

---

## 致谢

- [smartmontools](https://github.com/smartmontools/smartmontools) — SMART 数据读取与硬盘数据库，GNU GPL v2
- [perryflynn/static-binaries](https://github.com/perryflynn/static-binaries) — 多架构静态 `smartctl` 构建
- `dmidecode` / `lscpu` / `lsblk` / `ethtool` / `iproute2` / `pciutils` 等系统工具

---

当前脚本版本：**v5.26.8**（随时可用 `./collect_hw_info.sh -v` 确认）
