#!/bin/bash
# =============================================================================
# collect_hw_info.sh — Linux 硬件配置信息导出工具
# =============================================================================
# 用途  : 采集整机硬件配置，导出 Excel XML Spreadsheet 2003 (.xls)，供离线
#         资产盘点 / 巡检台账直接复制；重复执行在同一文件追加新页签。
# 环境  : Kylin / CentOS / Ubuntu / Debian / Fedora 等主流 Linux。
#         无需联网、无需安装软件包；缺失命令自动跳过，不中断导出。
# 交付  : 单个 .xls，6 列紧凑表格（列宽整表共用），彩色样式 + 合并单元格；
#         单文件最多 255 个页签，达到上限即报错并提示备份删除后重试，不自动分卷。
#         七节（标题按各节实际采集内容命名）：
#         一、基本信息与系统版本 / 二、CPU 信息 / 三、内存信息 /
#         四、硬盘与 SMART 通电信息 / 五、网卡信息 /
#         六、GPU、驱动与软件版本 / 七、硬盘分区与挂载信息；
#         -d 时性能测试从「七」顺延。
# SMART : 通电时长、通电次数、健康、温度、SN、出厂装配日期。四级后端回退
#         （详见 --help-full 第 5 节）：
#           ① 环境变量 SMARTCTL_BIN / 同目录静态 smartctl.<架构>
#           ② 系统 PATH 里的 smartctl
#           ③ 内嵌 Python 原生 ioctl 探针（零安装零携带）
#           ④ 全部不可用留空
#         随包静态 smartctl 可完全不依赖 python3；读取 SMART 需 root。
# 代码结构（按出现顺序）：
#   日志/错误 → 帮助与参数解析 → 工具检测 → XML 表格构造 → SMART 解析与后端
#   → 各硬件采集函数 → 分区表 → -d 性能测试 → XLS 生成 → main → 执行入口
# 注释约定：'# ====' 分章节，'# ----' 分小节，'#' 说明设计意图与已知坑。
# =============================================================================

SCRIPT_VERSION="5.26.8"
SCRIPT_NAME=$(basename "$0")

# ---- 硬盘性能测试配置 ----
DISK_TEST_SIZE="10G"          # 默认测试文件大小（可在此修改）
DISK_DEVICES=()              # 测试磁盘设备列表（-d 可多次指定，开跑前去重保序）
DISK_DEVICE_SET=0             # 用户是否显式给了 -d（决定是否做前置块设备校验）
TEST_FILE_DIR="/tmp"          # 测试文件写入目录
TEST_FILE_DIR_SET=0           # 用户是否显式给了 -p（默认 /tmp 不做前置校验）
# help 文案引用的"默认值"必须是内置值：show_help 在参数解析循环内执行，
# 若直接展开 DISK_TEST_SIZE，-s 5G -h 会把用户本次取值冒充成默认值
DISK_TEST_SIZE_DEFAULT="$DISK_TEST_SIZE"
TEST_FILE_DIR_DEFAULT="$TEST_FILE_DIR"

# ---- 单文件页签上限 ----
# 本脚本只维护一份 .xls，最多 255 个页签；达到上限后拒绝追加并提示备份删除。
# 不做自动分卷：同目录出现多份编号文件、前部卷被删除后序号回退/重号，
# 都会让资产台账错位；宁可明确报错，由人决定何时归档重开。
MAX_SHEETS=255

# ---- 全局工具检测标志 ----
TOOL_DMIDECODE=0
TOOL_LSPCI=0
TOOL_LSBLK=0
TOOL_LSCPU=0
TOOL_IP=0
TOOL_FREE=0

# ---- 错误/警告计数 ----
ERROR_COUNT=0
WARN_COUNT=0

# =============================================================================
# 日志与错误处理
# =============================================================================
# 日志全部走 stderr，颜色按 stderr 是否 tty 判定：
# stdout 重定向/进管道时日志仍保色，stdout 是 tty 而 stderr 进日志文件时不污染
if [ -t 2 ]; then
    RED='\033[0;31m'; GREEN='\033[0;32m'; YELLOW='\033[0;33m'; NC='\033[0m'
else
    RED=''; GREEN=''; YELLOW=''; NC=''
fi
log_info()  { echo -e "${GREEN}[INFO]${NC} $*" >&2; }
log_warn()  { echo -e "${YELLOW}[WARN]${NC} $*" >&2; }
log_error() { echo -e "${RED}[ERROR]${NC} $*" >&2; }

record_error() { ERROR_COUNT=$((ERROR_COUNT + 1)); log_error "$*"; }
record_warn()  { WARN_COUNT=$((WARN_COUNT + 1)); log_warn "$*"; }

# 去首尾空白。不要用 xargs 干这事：xargs 会把单引号当特殊字符，
# 遇到 "NVIDIA-SMI ... couldn't ..." 这类文本会报 unmatched single quote。
trim() { sed 's/^[[:space:]]*//; s/[[:space:]]*$//'; }

summary_errors() {
    if [ "$ERROR_COUNT" -gt 0 ] || [ "$WARN_COUNT" -gt 0 ]; then
        echo ""
        echo "=============================================="
        echo "  执行结果汇总"
        echo "=============================================="
        # 汇总行不加 [ERROR]/[WARN] 前缀，保证日志里带前缀的行数 === 计数
        [ "$ERROR_COUNT" -gt 0 ] && echo "  共发生 ${ERROR_COUNT} 个错误"
        [ "$WARN_COUNT" -gt 0 ]  && echo "  共发生 ${WARN_COUNT} 个警告"
    fi
}

# =============================================================================
# 页签 SN 重复检查
# 定义前置：参数解析后 -c 只检查模式要立即执行，此时后面的函数尚未定义。
# =============================================================================
# 只从页签属性 <Worksheet ... Name="NNN-<SN>"> 取 SN，与页签命名同源、每页签
# 一个值，不翻页签内容；报告所有重复组。纯提示，不计入警告/错误、不改退出码。
report_duplicate_sn() {
    local file="$1"
    [ -r "$file" ] || { log_info "页签 SN 重复检查: 文件不可读，跳过: ${file}"; return 0; }
    local lines total=0 skipped=0 groups="" group_count=0 kind a b sn sheets
    # RS='<' 把文件切成「< 之后到下一个 < 之前」的记录：WPS 压成单行也照样
    # 流式线性扫描，不建大数组；与 count_sheets 一致，不依赖 grep。
    lines=$(awk -v RS='<' '
        {
            tag = $0
            p = index(tag, ">")
            if (p) tag = substr(tag, 1, p - 1)
            if (tag !~ /^(ss:)?Worksheet.*Name=["\047][^"\047]*["\047]/) next
            name = tag
            sub(/^.*Name=["\047]/, "", name)
            sub(/["\047].*$/, "", name)
            total++
            sn = name
            # 改名为汉字/别名的页签没有 NNN- 前缀，无法取 SN，明确跳过
            if (sn !~ /^[0-9]+-/) { skipped++; next }
            sub(/^[0-9]+-/, "", sn)
            cnt[sn]++
            seen[sn] = seen[sn] " " name
        }
        END {
            for (s in seen) if (cnt[s] > 1) printf "DUP\t%s\t%s\n", s, substr(seen[s], 2)
            printf "TOTAL\t%d\n", total
            printf "SKIP\t%d\n", skipped
        }
    ' "$file" 2>/dev/null | sort)

    while IFS=$'\t' read -r kind a b; do
        case "$kind" in
            TOTAL) total="$a" ;;
            SKIP)  skipped="$a" ;;
            DUP)   groups="${groups}${a}\t${b}\n"; group_count=$((group_count + 1)) ;;
        esac
    done <<< "$lines"

    if [ "$group_count" -eq 0 ]; then
        log_info "页签 SN 重复检查: 未发现重复（共 ${total} 个页签）"
        [ "$skipped" -gt 0 ] \
            && log_info "页签 SN 重复检查: ${skipped} 个页签已改名/无数字前缀，未参与比对"
        return 0
    fi

    echo ""
    echo "=============================================="
    echo "  【提示】检测到重复的硬盘 SN（共 ${group_count} 组，同一设备可能重复采集）"
    echo "=============================================="
    while IFS=$'\t' read -r sn sheets; do
        echo "  硬盘 SN: ${sn}"
        echo "    重复页签: ${sheets}"
        echo "    说明: 以上页签的硬盘 SN 一致，疑似同一台设备重复采集，请核对并处理"
    done < <(printf '%b' "$groups")
    [ "$skipped" -gt 0 ] \
        && echo "  另有 ${skipped} 个页签已改名/无数字前缀，未参与比对"
    echo "  以上为提示信息，不计入错误/警告，脚本仍按成功处理"
    echo "=============================================="
    echo ""
    return 0
}

# 检查文件是否可写
check_file_writable() {
    local file_path="$1"
    local dir_path; dir_path=$(dirname -- "$file_path")

    if [ ! -d "$dir_path" ]; then
        record_error "输出目录不存在: ${dir_path}"
        return 1
    fi
    # 共享目录下预埋符号链接会让 root 顺着链覆盖任意文件，一律拒收。
    # 与目录/特殊文件同属"路径类型错误"，统一返回 2，避免同类拒绝两种退出码。
    if [ -h "$file_path" ]; then
        record_error "输出路径是符号链接，拒绝写入: ${file_path}"
        return 2
    fi
    # P1 硬拦截：-o 指向目录 / 字符设备 / 块设备 / FIFO / socket 时，旧版静默
    # 把节点替换成 16KB XML（实测用 /tmp/fakedev c 1 3 和 /tmp/fakefifo 复现）。
    # 目录场景退出码为 0 且消息"文件已创建 /existing/dir"，并在目录里残留
    # .odir.new_XXXXXX 临时文件，批量巡检里会产生假阴性日志 + 磁盘垃圾。
    # 修复后按"参数/路径类型错误"返回 2（与 README「参数错误 exit 2」一致），
    # 由 main 透传，不再被 `if ! ...` 吞成 1。
    if [ -d "$file_path" ]; then
        record_error "输出路径是目录，请换成文件名: ${file_path}"
        return 2
    fi
    if [ -b "$file_path" ] || [ -c "$file_path" ] || [ -p "$file_path" ] || [ -S "$file_path" ]; then
        record_error "输出路径是特殊文件（设备 / FIFO / socket），拒绝写入: ${file_path}"
        return 2
    fi
    if [ -f "$file_path" ] && [ ! -w "$file_path" ]; then
        record_error "文件不可写: ${file_path}"
        return 1
    fi
    # mktemp 以 O_EXCL 创建测试文件，固定名 + touch 存在被预埋 symlink 劫持的窗口
    local test_file
    test_file=$(mktemp "${dir_path}/.wtest_XXXXXX" 2>/dev/null) || {
        record_error "无法在目录 ${dir_path} 创建文件（权限不足）"
        return 1
    }
    rm -f "$test_file" 2>/dev/null
    return 0
}

# =============================================================================
# 帮助信息与参数解析
# =============================================================================
# 简版帮助：只放"怎么调用"。GNU 编码规范要求 --help 输出简短用法后退出，
# clig.dev 也建议示例放在最前、帮助控制在几十行内；完整文档内置于 --help-full。
show_help() {
    cat << EOF
用法: ${SCRIPT_NAME} [选项] [输出目录]

单文件离线采集 Linux 硬件配置，导出 Excel XML (.xls)；重复执行追加页签。

示例:
  sudo ./${SCRIPT_NAME}                          # 当前目录生成 collect_hw_info.xls
  sudo ./${SCRIPT_NAME} /mnt/usb                 # 指定输出目录
  sudo ./${SCRIPT_NAME} -d /dev/sda -s 5G        # 附带硬盘性能测试
  sudo ./${SCRIPT_NAME} -o /tmp/机房A-01.xls     # 指定输出文件名
  ./${SCRIPT_NAME} -c /tmp/机房A-01.xls          # 只检查页签 SN 是否重复（不采集）

选项:
  -h, --help                    显示此帮助
  -H, --help-full               显示完整说明（离线部署 / SMART / 环境变量 / 排错）
  -v, --version                 显示版本号
  -d, --disk <设备>             待测硬盘，可多次指定（自动去重），如 -d /dev/sda -d /dev/sdb
  -s, --size <大小>             测试文件大小，默认 ${DISK_TEST_SIZE_DEFAULT}（K/M/G，大小写均可）
  -p, --test-path <目录>        测试文件写入目录，默认 ${TEST_FILE_DIR_DEFAULT}
  -o, --output <文件>           指定输出 .xls 文件（默认 <输出目录>/collect_hw_info.xls）
  -c, --check-sn [文件]         只检查页签 SN 是否重复，不采集不写文件（默认 collect_hw_info.xls）
  --                            结束选项解析，其后仅作输出目录

输出:  <输出目录>/collect_hw_info.xls（单文件最多 ${MAX_SHEETS} 页签，满后报错；-o 优先）
       导出后自动检查页签 SN 重复，重复组醒目提示（纯提示，不算错误、不影响退出码）
       参数错误 exit 2；完整说明用 --help-full（内置，单文件离线可查）
EOF
    exit 0
}

# 完整文档：离线环境常只拷一个 .sh，不能依赖外部 md，故内置一份。
show_help_full() {
    cat << EOF
${SCRIPT_NAME} v${SCRIPT_VERSION} — 完整说明
用法: ${SCRIPT_NAME} [选项] [输出目录]

  编号约定：本说明用 1.~9. 编号；Excel 页签内的报表章节用中文数字「一~七」
  编号，两套互不相干。下面第 2 节清单中出现的「一、」「四、」等均指报表章节。

1. 输出与页签
  collect_hw_info.xls 为 Excel XML Spreadsheet，重复执行会追加新页签。
  页签名为 <3位序号>-<设备标识SN>，例如 001-ZFA1BFP9。整机 DMI 序列号读不到
  （Kylin/飞腾机器常回 "Not Set"）时自动改用第一块硬盘 SN，再退回主机名。
  序号前缀必须保留：Excel 不允许同名页签。
  导出完成后会按页签名里的 SN 检查是否重复采集，重复组醒目提示（纯提示、
  不算错误）；也可用 -c 只检查不采集，口径见第 8 节。
  序号按「当前是第几个页签」递增：新页签编号 = 现有页签个数 + 1。把页签名
  改成汉字 / 别名（不含数字）也不影响续编：5 个页签再执行就写 006。
  用 Excel/WPS 删除任意一个页签后另存，同样按剩余页签个数 +1 顺延；删中间
  页签会让编号重复，但页签名带 SN 后缀不会同名，Excel 仍可打开。
  外部工具重排过的 XML（缩进 / 尾随空格 / ss: 元素与属性前缀 / Name= 无前缀
  属性 / 闭合标签内空白 / CRLF / BOM / 压成单行）都能识别；但「另存为」
  二进制 .xls 不是文本 XML，脚本会拒收，此时请用 -o 另存新文件。
  -o 可直接指定输出文件名与路径，父目录不存在会自动创建。
  单文件上限：最多 ${MAX_SHEETS} 个页签（001~${MAX_SHEETS}）。达到上限后再次执行
  会报错退出（exit 1），日志提示先备份、再删除该 .xls 后重试；新文件从 001
  重新编号。脚本不会自动分卷、不会新建 collect_hw_info1.xls 之类的文件，
  目录里始终只有一份汇总 .xls（-o 指定名字时以该名字为准）；同名的
  .xls.lock 是无害的空锁载体，不算第二份报表。
  ${MAX_SHEETS} 是本脚本设定的硬上限：Excel 官方规格里工作表数是「受可用内存
  限制」，取 255 是给批量巡检一个明确、可预期的边界，避免单个文件无限膨胀。
  并发执行时多个实例会有限等待（最多约 60 秒）后依次写入同一文件，不会重号。
  锁文件 <输出名>.xls.lock 是 flock 的载体：进程退出后内核自动释放锁，
  但脚本不会删除这个空文件（避免 TOCTOU 让两进程同时进入临界区）。
  它不影响交付、也不影响下次执行，可随 .xls 留存或人工清理。
  目录里若残留旧版分卷产生的 collect_hw_info1.xls / 2.xls，本版不会读取，
  请人工归档；想继续沿用其中的数据，把它改名为基础文件名再执行即可。

2. 报表章节（v5.22 起七节，一个模块一个序号，无补充章节；合并节标题按实际内容命名）
  一、基本信息与系统版本
      主机名 / 采集时间 / 设备序列号 + 操作系统 / 架构 / 内核 / BIOS /
      主板 / 制造商（原「二、系统版本信息」并入，两组行之间保留空行分隔）
  二、CPU 信息
      路数（单/双/多路）、每路核心、物理核心总数、SMT、NUMA、每颗插槽明细
  三、内存信息
      厂商（DMI 原文，不推断）、总容量、内存条数量、
      「内存条序列号 (SN)」按插槽汇总行、类型 / DDR 代数（并入一行，按
      SMBIOS Type 原文归一，不按速率猜）、插槽容量合计、模组型号 / SN / Rank 明细
  四、硬盘与 SMART 通电信息
      厂商 / 系列（设备原文，不推断）/ 型号 / 接口 / 机械·固态 / SN 独立列；
      接口与机械固态只在这一行给出，判定依据口径并入末尾「采集说明」（内核
      TRAN/ROTA 或 smartctl Rotation Rate 原文，未报告写「未提供」不按型号猜）；
      「采集说明」同时写明 SN 与厂商来源；续 RAID 检测（/proc/mdstat 原文、
      sysfs MD 成员盘、PCI class 0x0104 RAID 控制器、scsi_host 驱动名原文，
      只回显不推断阵列级别）；同节续 SMART 通电时长 / 次数 / 健康 / 温度 /
      寿命计数（NVMe Percentage Used / Available Spare / Critical Warning /
      Media and Data Integrity Errors、SATA UDMA_CRC_Error_Count，原文不换算）/
      出厂装配日期，首部写明「SMART 后端程序」= 来源级别 + smartctl 版本 +
      路径，版本 < 7.4 时另给「后端能力」行
      RAID「未检测到」只表示内核 / PCI 未报告，不等于一定没组；硬件 RAID 卡
      把成员盘隐藏为逻辑盘时看不到成员关系；Btrfs / ZFS / LVM 不在检测范围
  五、网卡信息
      接口名 / MAC / 型号 / 状态 / 速率 / IP（已过滤 sit、ip6tnl、veth、CAN
      总线等虚拟或非以太网接口）；每口同一行内续 ethtool 原文链路健康：
      链路 / 双工 / 端口类型 / 支持模式（速率已在上方给出不重复），用于排查
      半双工、降速、未插线；不再单列重复的链路健康表
  六、GPU、驱动与软件版本
      显示控制器 / NVIDIA 卡与驱动版本 + 网卡 / 显示 / 存储 / USB 控制器
      驱动版本、固件版本、sshd 版本；续常用软件是否存在与版本（docker /
      docker-compose / java / javac / nginx / mysql / redis / php / python3 /
      node / go / git / gcc / tomcat，未安装写「未安装」，只读探测不联网）
  七、硬盘分区与挂载信息
      紧凑 6 列树形表 + 两行汇总
  带 -d 时：每块盘一个「硬盘详细信息与性能测试」章节，从「七」起按 -d
  顺序顺延（七、八、九…），分区表紧随其后。SMART 数值在
  「四、硬盘与 SMART 通电信息」已有表格，详细段只给摘要 + 固件/扇区计数等独有项。
  分区表为紧凑 6 列：分区(树形 NAME) / 大小 / 文件系统 / 挂载点 /
  用量(已用/可用/率) / 标签·UUID，下方汇总压成两行。
  列宽为整表共用，不足 6 列的表格末格自动跨列，长文本不会被挤成多行。

3. 驱动与软件版本
  网卡：ethtool -i 取 driver / version / firmware-version；无 ethtool 时读
  /sys/class/net/<iface>/device/driver 链接，再用 modinfo -F version 或
  /sys/module/<mod>/version 补版本。同驱动同版本的多个网口合并成一行。
  其他 PCI：按 /sys/bus/pci/devices/*/class 分出显示 / 存储 / USB 控制器，
  不依赖 lspci -k（CentOS 6 老 pciutils 可能没有 -k）。内核内置驱动常不声明
  version 字段，此时显示「未提供」，不是采集失败。
  sshd 版本：注意 sshd -V 仅较新 OpenSSH 支持，老系统（CentOS 6 的 5.3p1、
  Kylin V10 的 8.2p1）会报 illegal option，脚本依次回退「服务端二进制版本串
  (grep -a)」→ ssh -V（同包客户端）→ rpm/dpkg 查询；「来源」列写明用了哪一级。
  服务端二进制串比客户端版本号更准。
  v5.26.0 起常用软件探测：docker / docker-compose / java / javac / nginx /
  mysql(mariadb) / redis-server / php / python3 / node(nodejs) / go / git / gcc
  用 command -v 判定是否安装，版本取 --version / -version / -v / version 的
  第一条含数字原文（过滤 illegal option / usage / error 等错误文本）；go version
  走子命令。tomcat 额外扫 PATH 与常见 catalina.sh 安装目录（含 $CATALINA_HOME）。
  装了但读不到版本写「已安装（版本未获取到）」，未安装写「未安装」——不联网、
  不安装、不猜版本。软件行与驱动行共用六列：类型=软件、驱动模块/固件写「—」、
  版本落在第 4 列、来源列附路径与取值命令。

4. 硬盘 SN 与出厂日期
  SN 六级回退：① smartctl -i（与 SMART 后端解耦：旧版后端走内嵌探针时
  即使有 smartctl 也不读标识，这是 SATA/NVMe 固态盘漏 SN 的主因；NVMe 另
  试控制器节点 /dev/nvmeN）→ ② lsblk -o SERIAL（-d 组合失败时去掉 -d 重试）
  → ③ udevadm → ④ sysfs（device/serial；NVMe 只取本盘推导出的
  /sys/class/nvme/nvmeN/serial，不遍历其他控制器，避免多盘串号）→
  ⑤ SCSI VPD 0x80 → ⑥ nvme id-ctrl。
  注意 ④⑥ 只对 NVMe 生效；SATA SSD 主要靠 ①②③⑤。若 SATA 盘经 USB/SATA
  桥接，smartctl 可能需 -d sat，此时按「采集说明」给的提示手工核对即可。
  读不到显示「未提供」，以盘体标签为准；不用 WWN 冒充 SN。
  ATA / NVMe / SMART 标准【没有】生产日期字段：脚本尝试 ① Seagate FARM
  日志的 Assembly Date（需 smartctl 7.4+，且仅部分希捷盘支持，USB 桥可能
  不透传）；② 少数 SCSI/SAS 盘 smartctl -i 的 Manufactured 行。都拿不到
  显示「未提供」，可凭 SN 到厂商官网或盘体标签查询。装配日期不等于首次
  使用日期；FARM 通电小时会与 SMART 通电小时交叉核对，不一致时提示疑似
  计数器被重置。
  FARM 是希捷厂商私有码（私有日志页 0xA6），仅部分希捷盘支持，编码方式
  不统一。脚本【只原样写入 Assembly Date (YYWW) 的数字串、不解读】：不猜
  年周、不换算世纪、不做任何判断，读到什么写什么。年周含义与准确生产日期
  以盘体标签 DOM（Date of Manufacture，精确到日）为准，标签始终比 FARM 权威。
  v5.24.0 曾把原始值 2602 误算成「1962 年第 20 周」，那是脚本的解析 bug，
  不是盘的数据；v5.24.2 起不再解读，这一行只显示设备报出的原始值。

5. 离线 / 免安装（SMART 通电信息）
  不需要在目标机联网或安装软件包。当前部署只需三个文件：
    collect_hw_info.sh  smartctl.aarch64  smartctl.amd64
  四级后端回退（优先级）：
    1. 环境变量 SMARTCTL_BIN / 同目录静态二进制 smartctl.<架构>
       （含 bin/<架构>/smartctl、./smartctl，按 uname -m 自动选）
    2. 系统 PATH 里的 smartctl（例如 Kylin 自带的 7.1）
    3. 内嵌 Python 原生 ioctl 探针（仅依赖自带 python3，零安装零携带）
    4. 全部不可用时通电信息留空，其余硬件信息照常导出
  每个候选先做 --version 启动预检，架构不符或 glibc 过旧自动跳过并试下一个。
  实际命中的来源级别与版本会写进日志和 Excel，便于多机批量核对；
  smartctl < 7.4 不支持 FARM 日志，报表会明确提示而非静默留空。

  静态链接不看目标机 glibc，也不需要 python3；两个架构的静态文件即可通吃
  Kylin 桌面/服务器(aarch64) 与 CentOS 服务器(x86_64)。按 uname -m 依次探测
  smartctl.<架构>、bin/<架构>/smartctl、smartctl/<架构>/smartctl 与同目录裸名
  ./smartctl（均需 chmod +x）。前三种候选的文件名/目录名必须含架构关键字
  （aarch64 / amd64 等），只有裸名 ./smartctl 可以不带；读取 SMART 需 root。
  纯 Bash/sh 无法发 ioctl，所以"零依赖"只能是脚本+解释器，或脚本+已编译 ELF。

6. 环境变量
    SMARTCTL_BIN=/path/to/smartctl   指定随包 smartctl 路径
    SMART_PY=/usr/bin/python3        优先指定 python3；不可执行/自检未过自动回退系统 python3
    SMART_FORCE_NATIVE=1             跳过所有 smartctl 候选，强制用内嵌 ioctl 探针
                                    （仅用于对照测试"机器上完全没装 smartctl"）

7. 注意
  读取 SMART 需要 root（或 CAP_SYS_RAWIO），与是否安装工具无关。
  虚拟机磁盘、云块存储（如 Oracle BlockVolume）、部分 USB 桥接不提供物理
  通电计数器：显示「未获取到」属预期行为，脚本会识别虚拟环境并在 Excel
  写明原因，且不计入警告；请在宿主机或物理机采集。
  v5.24.7 起：第四节 RAID 检测扫到 PCI class 0x0104 硬件 RAID 控制器时，
  卡后的逻辑盘读不到通电信息同样按预期行为处理（写「环境说明」+ 保留
  「提示」行、降为 [INFO]、不计警告），判据是 PCI 事实计数而非驱动名推断；
  报表另给 megaraid,N 专用通道与 RAID 卡管理工具的核对建议。软 RAID（md）
  不算此列，物理盘读不到仍计警告。
  v5.24.8 起：补齐几类"固件 / 精简系统已提供但旧版漏采"的信息，全部只读、
  按设备原文回显、不推断——① dmidecode 未安装或 DMI 表只有占位值时，第一节
  主板 / BIOS 改读 /sys/class/dmi/id（sysfs），读不到仍写「未提供」；② lspci
  输出因缺 PCI ID 库只剩 "Class 0300/0302: Device VVVV:DDDD" 时，GPU 按 class
  识别并原文回显，不再误报「未检测到」；③ 第四节 SMART 表增列固件版本与转速
  （取 smartctl -i，读不到写「—」）；④ 第七节分区标签列在文件系统 LABEL 为空
  时回退到 PARTLABEL（GPT 分区名）；⑤ 第一节增时区与 NTP 同步状态。
  v5.24.9 起：修正内存条漏采。dmidecode 未安装不再直接写「0 条」——内核把
  SMBIOS 原始表导出到 /sys/firmware/dmi/tables/DMI，有自带 python3 即可解析
  Type 17 得到内存条数量 / 容量 / 类型 / 速率 / 插槽 / 厂商原文 / SN，输出与
  dmidecode 同格式后复用原有解析；没有 SMBIOS 表才按真实原因提示。dmidecode
  只是解析器，缺它不等于没有内存条信息。全部只读、按原文回显、不推断品牌。
  v5.25.0 起：三项适配优化，仍全部只读、按设备原文回显、不推断——① GPU 类型识别
  补 ASPEED（lspci 原文含 ASPEED 时标为「ASPEED / BMC 管理显示芯片」，不再归入
  「其他/未识别」）；② 第四节 RAID 检测新增「判定小结」行，基于 MD 阵列数 / PCI
  0x0104 控制器数的客观计数给出明确结论（含「单盘直连 / 见软件或硬件 RAID」及
  BIOS / 管理工具确认出口），原检测原文与检测口径各行不变；③ 网卡型号 lspci
  查不到时的「未知」改为回显内核驱动名原文（如 SoC/板载 stmmaceth），标注
  「型号未提供」，不按驱动名推断具体型号。
  v5.26.0 起（四项，全部只读、原文回显、不推断、不改 6 列 / 七节）：
  ① 第一档优化——网卡补 ethtool 链路健康表（链路 / 双工 / 协商速率 / 端口 /
  支持模式）、SMART 补寿命计数表（NVMe 已用寿命 / 可用备用 / 严重警告 /
  介质数据错误，SATA UDMA CRC 错误）、硬盘补接口与机械/固态判定表；
  ② 第六节补常用软件是否存在与版本（docker / java / tomcat 等 15 类）；
  ③ 第四节机械/固态不再在 ROTA 缺失时默认 SSD，改「未提供」+ 原因；
  ④ 第三节 DDR 代数按 SMBIOS Type 原文归一独立成行，补 DDR5/LPDDR5 映射。
  v5.26.1 起（展示去冗余，字段/数据不变）：① 网卡「链路健康」原独立表并入
  主表同一行（接口名、速率不再各写两遍，ethtool 速率在主表已有 sysfs 速率时
  自动省略）；② 硬盘「接口 / 介质」原独立表删除，接口与机械/固态只保留主表
  第 4 列一处，判定依据口径并入「采集说明」；③ 内存「DDR 代数」并入「内存
  类型 / DDR 代数」一行；④ 全局 6 列列宽整体加宽约 43%（851→1220pt），
  长文本换行更少。SMART 寿命计数表字段与主表不同，不重复，予以保留。
  v5.26.2 起（仅修边角口径，字段/数据/采集口径不变）：① 老 lsblk / /proc
  兜底路径 blkid_fields() 对非块设备的空回退由 tab 改为与三个调用点一致的
  「|」分隔，避免文件系统列出现空白、UUID/标签错位；② 校准本说明与
  README 的列宽描述为 851→1220pt（约 +43%），同步代码注释里的列宽数值。
  v5.26.3 起（仅文档脱敏，字段/数据/采集口径不变）：README 与本说明
  移除内部产品型号 / 系统名等设备标识，保留通用技术口径；脚本逻辑未动。
  v5.26.4 起（仅文档精简，字段/数据/采集口径不变）：README 压缩为速查
  版，二进制来源一节全文保留；完整数据边界与版本沿革仍以本说明为准。
  v5.26.5 起（页签编号与追加报错口径，字段/数据/采集口径不变）：页签序号
  改按现有页签个数 +1，与页签名是否被改名无关；替换文件失败时给出占用
  诊断并有限重试，原文件不变；回滚结果不再静默吞错。
  v5.26.6 起（仅样式补齐，字段/数据/采集与既有逻辑不变）：追加到被 Excel
  /WPS 改写过 <Styles> 的存量文件时，补齐缺失的 title/section/label/value
  定义以恢复新页签格式；样式完好时完全不介入，单行压缩 XML 亦按行内插入
  处理，原页签与既有样式一字不动。旧版生成的 .xls 可继续追加，无需重建。
  v5.26.7 起（仅页签计数实现调整，行为/字段/数据不变）：页签个数改由 awk
  累加 <Worksheet ... Name= 匹配次数统计，不再经 grep；单行压缩 XML、
  <ss:Worksheet>、无 ss: 前缀 Name=、单引号属性仍照常计数，取号与 ${MAX_SHEETS}
  上限判断结果与旧版一致；同时移除已不参与取号的旧最大号解析函数。
  v5.26.8 起（新增提示与只检查模式，字段/数据/采集与既有逻辑不变）：导出
  完成后检查所有页签命名用的 SN，重复组醒目列出（纯提示、不计警告/错误、
  不改退出码、不写文件）；新增 -c/--check-sn [文件] 只检查模式，不给文件名
  时默认当前目录 collect_hw_info.xls，不采集、不写文件。
  健康状态显示 OK 仅为设备自评，不代表有完整属性表。其余物理机读不到才计警告。
  脚本按 GNU coreutils / GNU grep / GNU sed 编写与验证；BusyBox 等精简
  环境未在支持范围内（其 grep 词边界、sed 换行处理与 GNU 存在差异）。

8. 命令行约定
  -h 只给简短用法，-H 给本说明，-v 只打印版本号。
  参数 / 路径类型错误（如 -o 指向目录、设备、FIFO、socket、符号链接）打印
  一行可操作提示并 exit 2（便于批量脚本判断成败），不会静默成功。
  日志口径：[WARN]/[ERROR] 行数与汇总计数一致；候选跳过、可选工具缺失、
  写测试路径提示等用 [INFO]，不计入警告；汇总行本身不带前缀。
  退出码：参数 / 路径类型错误 exit 2；采集/写盘/加锁等硬错误 exit 1；性能项缺值
  （dd/fio/ioping 没拿到数值、测试目录空间不足）只记警告、不判失败，
  硬件信息照常交付。页签数达到 ${MAX_SHEETS} 上限也按硬错误 exit 1，
  并打印"备份 → 删除 → 重试"的具体操作提示。
  -o 优先于位置参数；输出父目录不存在时自动创建。
  -c/--check-sn 只检查页签 SN 是否重复：不采集、不写文件、不加锁，文件名
  可选，不给时默认当前目录 collect_hw_info.xls；重复组只是醒目提示，不是
  错误，检查成功时退出码恒 0（与是否重复无关）。与 -d/-s/-p/-o/输出目录
  互斥；文件不存在或不可读 exit 2。
  -- 之后的参数一律按输出目录处理；输出目录重复指定会报错。
  -s 接受 数字+K/M/G（大小写均可），如 10G / 512m。
  -d 可多次指定（自动去重保序，开跑前校验块设备），每盘单独成章；
  章节号从「七」顺延，分区表排在最后一块之后；不带 -d 时分区表即「七」。

9. 示例
  ${SCRIPT_NAME}                                # 当前目录生成
  ${SCRIPT_NAME} -o /tmp/机房A-01.xls           # 指定输出文件名
  ${SCRIPT_NAME} -d /dev/sda -s 5G /tmp         # 5G 测试并输出到 /tmp
  ${SCRIPT_NAME} -c                             # 只检查当前目录文件
  ${SCRIPT_NAME} -c /tmp/机房A-01.xls           # 只检查指定文件
  ${SCRIPT_NAME} -H                             # 显示本说明
EOF
    exit 0
}

OUTPUT_DIR="."
OUTPUT_DIR_SET=0            # 位置参数只能给一次
OUTPUT_FILE_OVERRIDE=""     # -o 指定的输出文件（优先于 输出目录）
OUTPUT_FILE_OVERRIDE_SET=0  # -o 也只能指定一次，与位置参数口径一致
ONLY_POSITIONAL=0           # 遇到 -- 后，剩余参数一律按输出目录处理
CHECK_SN_MODE=0             # -c 只检查模式：不采集、不写文件
CHECK_SN_FILE="collect_hw_info.xls"  # 不给文件名时默认检查当前目录这个文件
CHECK_SN_FILE_SET=0
DISK_TEST_SIZE_SET=0        # -s 是否显式给过：-c 只检查模式下不允许混用

# CLI 约定：参数错误要给出可操作的提示，并以非零码退出（便于批量脚本判断成败），
# 而不是打印整页帮助后 exit 0。
usage_error() {
    echo "错误: $*" >&2
    echo "用 ${SCRIPT_NAME} --help 查看用法，--help-full 查看完整说明" >&2
    exit 2
}

# 带值选项统一校验：缺值、或下一个参数本身是选项，都算误用。
# 不写成 "[ -z "$2" ] || [[ "$2" == -* ]] && usage_error"：依赖 ||/&& 左结合
# 虽能跑，但可读性差且 shellcheck 会报 SC2015；显式 if 一目了然。
need_arg() {
    local opt="$1" val="$2" hint="$3"
    if [ -z "$val" ] || [[ "$val" == -* ]]; then
        usage_error "${opt} 需要${hint}"
    fi
}

while [ $# -gt 0 ]; do
    if [ "$ONLY_POSITIONAL" -eq 1 ]; then
        [ "$OUTPUT_DIR_SET" -eq 1 ] && usage_error "输出目录只能指定一次（已指定: ${OUTPUT_DIR}）"
        [ -n "$1" ] || usage_error "输出目录不能为空字符串"
        OUTPUT_DIR="$1"; OUTPUT_DIR_SET=1; shift
        continue
    fi
    case "$1" in
        -h|--help) show_help ;;
        -H|--help-full) show_help_full ;;
        -v|--version) echo "${SCRIPT_NAME} v${SCRIPT_VERSION}"; exit 0 ;;
        --) ONLY_POSITIONAL=1; shift ;;
        -o|--output)
            need_arg "-o/--output" "$2" "指定输出 .xls 文件路径"
            [ "$OUTPUT_FILE_OVERRIDE_SET" -eq 1 ] \
                && usage_error "-o/--output 只能指定一次（已指定: ${OUTPUT_FILE_OVERRIDE}）"
            OUTPUT_FILE_OVERRIDE="$2"; OUTPUT_FILE_OVERRIDE_SET=1; shift 2 ;;
        -d|--disk)
            need_arg "-d/--disk" "$2" "指定磁盘设备路径"
            DISK_DEVICES+=("$2"); DISK_DEVICE_SET=1; shift 2 ;;
        -s|--size)
            need_arg "-s/--size" "$2" "指定测试文件大小"
            # 单位统一成大写，下游 parse_size_mb / fio / 报表文案口径一致
            DISK_TEST_SIZE=$(echo "$2" | sed 's/k$/K/; s/m$/M/; s/g$/G/')
            DISK_TEST_SIZE_SET=1
            echo "$DISK_TEST_SIZE" | grep -qE '^[1-9][0-9]*[KMG]$' \
                || usage_error "无效的大小格式 '$2'，支持 数字+K/M/G (如 10G, 512M)；数字须为正整数（拒绝 0 与前导零）"
            shift 2 ;;
        -p|--test-path)
            need_arg "-p/--test-path" "$2" "指定测试文件目录"
            TEST_FILE_DIR="$2"; TEST_FILE_DIR_SET=1; shift 2 ;;
        -c|--check-sn)
            [ "$CHECK_SN_FILE_SET" -eq 1 ] \
                && usage_error "-c/--check-sn 只能指定一次（已指定: ${CHECK_SN_FILE}）"
            CHECK_SN_MODE=1; CHECK_SN_FILE_SET=1
            # 文件名可选：下一个参数本身是选项（含 --）时不吃它，避免把
            # -v / -o 等当成待检查文件名；不给则用当前目录的默认文件。
            if [ $# -gt 1 ] && [ -n "$2" ] && [[ "$2" != -* ]]; then
                CHECK_SN_FILE="$2"; shift 2
            else
                shift
            fi ;;
        -*) usage_error "未知参数 '$1'" ;;
        *)
            [ "$OUTPUT_DIR_SET" -eq 1 ] && usage_error "输出目录只能指定一次（已指定: ${OUTPUT_DIR}）"
            [ -n "$1" ] || usage_error "输出目录不能为空字符串"
            OUTPUT_DIR="$1"
            OUTPUT_DIR_SET=1; shift ;;
    esac
done

# -c/--check-sn 只检查模式：不采集、不写文件、不加锁，参数解析后立即退出，
# 避免走到下面的采集前准备（尤其是输出父目录自动创建）。
if [ "$CHECK_SN_MODE" -eq 1 ]; then
    if [ "$DISK_DEVICE_SET" -eq 1 ] || [ "$TEST_FILE_DIR_SET" -eq 1 ] \
        || [ "$DISK_TEST_SIZE_SET" -eq 1 ] \
        || [ "$OUTPUT_FILE_OVERRIDE_SET" -eq 1 ] || [ "$OUTPUT_DIR_SET" -eq 1 ]; then
        usage_error "-c/--check-sn 只做检查，不能同时指定采集/输出参数（待测硬盘、测试大小、测试目录、输出目录、-o）"
    fi
    [ -f "$CHECK_SN_FILE" ] \
        || usage_error "待检查文件不存在: ${CHECK_SN_FILE}（默认 collect_hw_info.xls，可用 -c <文件> 指定）"
    [ -r "$CHECK_SN_FILE" ] || usage_error "待检查文件不可读: ${CHECK_SN_FILE}"
    report_duplicate_sn "$CHECK_SN_FILE"
    exit 0
fi

# -d/-p 真实性校验放在开跑前：性能测试参数错误应立即 exit 2，
# 而不是采集完全部硬件、跑完测试后才在报表里记一笔（批量脚本会误判成败）
if [ "$DISK_DEVICE_SET" -eq 1 ]; then
    # O(n²) 循环去重（保序）：兼容 bash 3.2，不依赖关联数组；
    # -d /dev/sda -d /dev/sda 只测一次
    _uniq_disks=()
    for _d in "${DISK_DEVICES[@]}"; do
        _dup=0
        for _u in "${_uniq_disks[@]}"; do
            [ "$_u" = "$_d" ] && { _dup=1; break; }
        done
        [ "$_dup" -eq 0 ] && _uniq_disks+=("$_d")
    done
    DISK_DEVICES=("${_uniq_disks[@]}")
    unset _uniq_disks _d _u _dup
    # 打印实际待测清单：批量核对"我写什么就测什么"，去重结果可观测
    log_info "待测硬盘(去重后): ${DISK_DEVICES[*]}"
    for _d in "${DISK_DEVICES[@]}"; do
        [ -b "$_d" ] || usage_error "-d 指定的不是块设备: ${_d}"
    done
    unset _d
fi
if [ "$TEST_FILE_DIR_SET" -eq 1 ]; then
    if [ ! -d "$TEST_FILE_DIR" ] || [ ! -w "$TEST_FILE_DIR" ]; then
        usage_error "-p 指定的目录不存在或不可写: ${TEST_FILE_DIR}"
    fi
fi

# -o 优先；未指定时用 <输出目录>/collect_hw_info.xls
if [ -n "$OUTPUT_FILE_OVERRIDE" ]; then
    OUTPUT_FILE="$OUTPUT_FILE_OVERRIDE"
else
    OUTPUT_FILE="${OUTPUT_DIR}/collect_hw_info.xls"
fi
# 路径以 - 开头会被 dirname/basename/mkdir 当成选项（-- 之后的一切也按目录
# 处理，用户容易把 -d 误留在 -- 后面），一律提前给出可操作提示而非裸 GNU 报错
case "$OUTPUT_FILE" in
    -*) usage_error "输出路径不能以 - 开头: ${OUTPUT_FILE}（请改用 ./${OUTPUT_FILE} 或绝对路径；若要测磁盘请把 -d 放在 -- 之前）" ;;
esac
# 常见 CLI 约定：目标父目录不存在时自动创建；创建失败（权限/路径非法）
# 立即按参数错误 exit 2，不能吞掉后等采集完才暴露
OUT_DIR_ACTUAL=$(dirname -- "$OUTPUT_FILE")
if [ ! -d "$OUT_DIR_ACTUAL" ]; then
    # 已存在但不是目录：普通文件 / 块设备 / 悬空链接都会走到这里。
    # 最常见的误用是把磁盘路径当成输出目录（如 ./collect_hw_info.sh /dev/sda），
    # 明确区分于"权限不足"，并直接给出正确写法。
    if [ -e "$OUT_DIR_ACTUAL" ]; then
        usage_error "输出目录位置已被非目录文件占用: ${OUT_DIR_ACTUAL}（它是文件/块设备而非目录；若要测这块盘请用 -d ${OUT_DIR_ACTUAL}，输出目录另指定，如 . 或 /tmp）"
    fi
    mkdir -p "$OUT_DIR_ACTUAL" 2>/dev/null \
        || usage_error "无法创建输出目录: ${OUT_DIR_ACTUAL}（权限不足或路径非法）"
fi

# =============================================================================
# 工具检测
# =============================================================================
check_tools() {
    command -v dmidecode &>/dev/null && TOOL_DMIDECODE=1
    command -v lspci     &>/dev/null && TOOL_LSPCI=1
    command -v lsblk     &>/dev/null && TOOL_LSBLK=1
    command -v lscpu     &>/dev/null && TOOL_LSCPU=1
    command -v ip        &>/dev/null && TOOL_IP=1
    command -v free      &>/dev/null && TOOL_FREE=1
    log_info "工具检测完成"
}

# =============================================================================
# XML 工具函数
# =============================================================================
xml_esc() {
    [ -z "$1" ] && echo "" && return
    # 1) XML 特殊字符先 replace（& 必须先于 < > "）；
    # 2) 换行 / 回车 / tab 用空格替代，避免把多行单元格值直接粘成一串
    #    （例如 smartctl "12345\n 678" 的两行会连成 "12345  678"（含第二行前导空格），
    #    旧版直接删除则变成 "12345678"）；
    # 3) 其他控制字符（0x00-0x08, 0x0B-0x1F）必须删除：XML 1.0 不接受。
    # 用 printf '%s'（不能带 \n）：下面的 tr 会把换行映射成空格，若 printf
    # 自带一个换行，每个非空单元格都会多出尾随空格，污染文本和精确匹配。
    printf '%s' "$1" \
        | sed 's/&/\&amp;/g; s/</\&lt;/g; s/>/\&gt;/g; s/"/\&quot;/g' \
        | tr '\n\r\t' '   ' \
        | tr -d '\000-\010\013-\037'
}

get_system_sn() {
    local sn=""
    if [ "$TOOL_DMIDECODE" -eq 1 ]; then
        sn=$(dmidecode -s system-serial-number 2>/dev/null | head -1)
    fi
    [ -z "$sn" ] && sn=$(cat /sys/class/dmi/id/product_serial 2>/dev/null | tr -d '\n\r')
    [ -z "$sn" ] && sn="Not Set"
    echo "$sn"
}

# =============================================================================
# 设备标识 SN（用于标题和页签名）
# 国产整机（飞腾/鲲鹏 + Kylin）的 dmidecode 常回 "Not Set" / 占位串，
# 但硬盘 SN 是真实可读的。整机 SN 无效时就用第一块物理盘的 SN，
# 这样页签名不再是 001-Not_Set，批量盘点时能直接看出是哪台机器。
# =============================================================================
DEVICE_SN=""
DEVICE_SN_SRC=""

first_physical_disk() {
    local n=""
    if [ "${TOOL_LSBLK:-0}" -eq 1 ]; then
        n=$(lsblk -d -n -o NAME 2>/dev/null \
            | grep -vE '^(loop|ram|zram|dm-|md|sr|fd|nbd|pmem)' | head -1)
    else
        local p bn
        for p in /sys/block/*; do
            [ -e "$p" ] || continue
            bn=$(basename "$p")
            case "$bn" in loop*|ram*|zram*|dm-*|md*|sr*|fd*|nbd*|pmem*) continue ;; esac
            n="$bn"; break
        done
    fi
    echo "$n" | trim
}

resolve_device_sn() {
    local sn; sn=$(get_system_sn)
    local src="整机 DMI"
    case "$sn" in
        ""|"Not Set"|"Not set"|"None"|"N/A"|"n/a"|"-"|"0"|"0000000000"|\
        "To be filled by O.E.M."|"To Be Filled By O.E.M."|\
        "System Serial Number"|"Chassis Serial Number"|"Not Specified"|\
        "Default string"|"Unknown"|"unknown")
            local name dsn=""
            name=$(first_physical_disk)
            if [ -n "$name" ]; then
                dsn=$(get_disk_serial "$name" | sed -n '1p')
                if [ -n "$dsn" ]; then
                    sn="$dsn"; src="第一块硬盘 SN（${name}）"
                fi
            fi
            # 虚拟机 / 云盘连硬盘 SN 都没有时，最后用主机名兜底，
            # 不留 "Not Set" 这种没有识别度的页签名。
            if [ -z "$dsn" ]; then
                local hn; hn=$(hostname 2>/dev/null | trim)
                if [ -n "$hn" ]; then sn="$hn"; src="主机名"; fi
            fi
            ;;
    esac
    DEVICE_SN="$sn"
    DEVICE_SN_SRC="$src"
}

# =============================================================================
# 数据行构建
# =============================================================================
DATA_ROWS=""

reset_rows() { DATA_ROWS=""; }

_str_cell() {
    local style="$1" value="$2" merge="$3"
    local s="" m=""
    [ -n "$style" ] && s=" ss:StyleID=\"${style}\""
    [ -n "$merge" ] && m=" ${merge}"
    echo "      <Cell${s}${m}><Data ss:Type=\"String\">${value}</Data></Cell>"
}

# 列宽是整张工作表共用的（170/200/150/185/215/300），没法给某节单独设。
# 不足 6 列的表，最后一格自动 MergeAcross 到剩余列，长文本就不会被挤在
# 100~150 宽的窄列里折成好几行 —— 网卡型号、出厂说明、分区汇总都受益。
TOTAL_COLS=6
_cell_list() {
    local style="$1"; shift
    local n=$# i=1 c merge="" out=""
    for c in "$@"; do
        merge=""
        if [ "$i" -eq "$n" ] && [ "$n" -lt "$TOTAL_COLS" ]; then
            merge="ss:MergeAcross=\"$((TOTAL_COLS - n))\""
        fi
        out="${out}
      $(_str_cell "$style" "$(xml_esc "$c")" "$merge")"
        i=$((i + 1))
    done
    printf '%s' "$out"
}

add_title() {
    local text; text=$(xml_esc "$1")
    DATA_ROWS="${DATA_ROWS}
    <Row>
      $(_str_cell "title" "$text" "ss:MergeAcross=\"5\"")
    </Row>"
}

add_blank() {
    DATA_ROWS="${DATA_ROWS}
    <Row/>"
}

add_section() {
    local text; text=$(xml_esc "$1")
    DATA_ROWS="${DATA_ROWS}
    <Row>
      $(_str_cell "section" "$text" "ss:MergeAcross=\"5\"")
    </Row>"
}

add_row() {
    # 两列 kv 行：值横跨第 2~6 列（约 1050 点），系统版本、控制器等长文本一行放得下
    DATA_ROWS="${DATA_ROWS}
    <Row>
      $(_str_cell "label" "$(xml_esc "$1")")
      $(_str_cell "value" "$(xml_esc "$2")" "ss:MergeAcross=\"4\"")
    </Row>"
}

add_subheader() {
    DATA_ROWS="${DATA_ROWS}
    <Row>$(_cell_list "label" "$@")
    </Row>"
}

add_table_row() {
    DATA_ROWS="${DATA_ROWS}
    <Row>$(_cell_list "value" "$@")
    </Row>"
}

# 早期 4 列表头版本，保留以兼容旧调用（现统一为 6 列紧凑表）
add_subheader4() {
    DATA_ROWS="${DATA_ROWS}
    <Row>$(_cell_list "label" "$@")
    </Row>"
}

add_table_row4() {
    DATA_ROWS="${DATA_ROWS}
    <Row>$(_cell_list "value" "$@")
    </Row>"
}

# 通用 N 列表格：最后一格自动补足到 6 列；正好 6 列时不合并。
add_hdrN() {
    DATA_ROWS="${DATA_ROWS}
    <Row>$(_cell_list "label" "$@")
    </Row>"
}

add_rowN() {
    DATA_ROWS="${DATA_ROWS}
    <Row>$(_cell_list "value" "$@")
    </Row>"
}

add_footer() {
    local text; text=$(xml_esc "$1")
    DATA_ROWS="${DATA_ROWS}
    <Row>
      $(_str_cell "" "$text" "ss:MergeAcross=\"5\"")
    </Row>"
}

# =============================================================================
# SMART 属性提取辅助函数
# =============================================================================
smart_get_attr() {
    local data="$1" attr_name="$2"
    # smartctl 7.x 的 RAW_VALUE 后面常跟 "(Min/Max ...)" 或 "(0 20 0 0 0)"，
    # 直接取 $NF 会拿到 "0)" 之类；先截掉括号注释再取最后一列。
    echo "$data" | grep -i "$attr_name" | sed 's/(.*//' | awk '{print $NF}' | tail -1
}

# 从 smartctl -A 输出中提取指定 SMART 值
# 兼容 ATA 属性表（Power_On_Hours / Power_Cycle_Count）
#   与 NVMe 文本格式（Power On Hours: 1,234 / Power Cycles: 56）
smart_extract_value() {
    local data="$1" pattern="$2" val=""
    # 形式 1: "Key: value"（NVMe / smartctl 文本输出）
    val=$(echo "$data" | grep -iE "^[[:space:]]*${pattern}[[:space:]]*:" \
          | head -1 | cut -d: -f2- | trim)
    # 形式 2: ATA 属性表 "  9 Power_On_Hours  ...  12345"
    # 截掉 RAW_VALUE 后的括号注释（Temperature_Celsius 常见 "28 (0 20 0 0 0)"）
    [ -z "$val" ] && val=$(echo "$data" \
          | grep -iE "^[[:space:]]*[0-9]+[[:space:]]+${pattern}[[:space:]]" \
          | sed 's/(.*//' | awk '{print $NF}' | tail -1)
    # 形式 3: 宽松兜底
    [ -z "$val" ] && val=$(echo "$data" | grep -iE "${pattern}" \
          | sed 's/(.*//' | awk '{print $NF}' | tail -1)
    # 去掉千分位逗号，便于 Excel 中排序/计算
    val=${val//,/}
    echo "$val"
}

# smartctl 7.4+ 对部分希捷企业盘把 Power_On_Hours 输出成
# "55h+11m+01.231s"；后面再拼 " 小时" 就成了 "55h+11m+01.231s 小时"。
# 统一收敛成纯小时数，Excel 里可直接排序/比较。
smart_normalize_hours() {
    local v="$1" n
    case "$v" in
        *[hH+]*)
            n=$(echo "$v" | grep -oE '^[0-9]+' | head -1)
            [ -n "$n" ] && { echo "$n"; return 0; }
            ;;
    esac
    echo "$v"
}

smart_get_health() {
    local disk="$1"
    "${SMARTCTL_BIN:-smartctl}" -H "$disk" 2>/dev/null \
        | grep -iE 'SMART overall-health|SMART Health Status' \
        | sed 's/.*:[[:space:]]*//' | head -1 | trim
}

smart_get_temp() {
    local data="$1" temp=""
    # NVMe: "Temperature: 32 Celsius"
    temp=$(echo "$data" | grep -iE '^[[:space:]]*Temperature:' \
           | head -1 | sed 's/.*:[[:space:]]*//' | trim)
    # ATA: "Temperature_Celsius" 属性行
    if [ -z "$temp" ]; then
        temp=$(smart_extract_value "$data" 'Temperature[_ ]Celsius')
        [ -n "$temp" ] && temp="${temp}°C"
    fi
    echo "$temp"
}

# v5.26.0 第一档②：SMART 寿命 / 可靠性计数原文提取（不换算、不推断健康结论）。
# 输入 smartctl -A 全文，输出一行紧凑串；只回显设备报告的值，缺失项写 —。
# NVMe: Percentage Used / Available Spare / Critical Warning / Media and Data Integrity Errors
# SATA: UDMA_CRC_Error_Count（ID 199，线材/背板不良线索；Current_Pending 已在 -d 段采集）
smart_life_counters() {
    local data="$1" out="" pu av cw md crc
    # NVMe 字段是 "Key: value" 形式；注意 Available Spare 有 Threshold 同名前缀，
    # 用行首精确匹配 + 冒号避免把 "Available Spare Threshold" 误取成备用值。
    pu=$(echo "$data" | grep -iE '^[[:space:]]*Percentage Used:' | head -1 | cut -d: -f2- | trim)
    av=$(echo "$data" | grep -iE '^[[:space:]]*Available Spare:[[:space:]]' | head -1 | cut -d: -f2- | trim)
    cw=$(echo "$data" | grep -iE '^[[:space:]]*Critical Warning:' | head -1 | cut -d: -f2- | trim)
    md=$(echo "$data" | grep -iE '^[[:space:]]*Media and Data Integrity Errors:' | head -1 | cut -d: -f2- | trim)
    [ -n "$pu" ] && out="已用寿命 ${pu}"
    [ -n "$av" ] && out="${out}${out:+, }可用备用 ${av}"
    [ -n "$cw" ] && out="${out}${out:+, }严重警告 ${cw}"
    [ -n "$md" ] && out="${out}${out:+, }介质数据错误 ${md}"
    # SATA ATA 属性表：UDMA_CRC_Error_Count（smart_get_attr 已处理括号注释与 $NF）
    crc=$(smart_get_attr "$data" "UDMA_CRC_Error_Count")
    [ -n "$crc" ] && out="${out}${out:+, }UDMA CRC 错误 ${crc}"
    echo "$out"
}

# =============================================================================
# 硬盘生产日期 / 装配日期
#
# 重要事实：ATA IDENTIFY、NVMe Identify、SMART 属性表都【没有】标准的
# "生产日期"字段。能拿到的只有厂商私有来源：
#   ① Seagate FARM 日志的 "Assembly Date (YYWW)"（smartctl -l farm，需 7.4+）
#   ② 少数 SCSI/SAS 设备 smartctl -i 输出的 "Manufactured:" 行
#   ③ 序列号里厂商自己编的日期码（规则各家不同，只作线索，不自动推断）
# 其余情况只能靠盘体标签、厂商工具或官网保修查询。
# =============================================================================

# FARM 的 "Assembly Date (YYWW)" 原始值：只回显数字串，不做任何解读。
#
# 按「不编造」原则，读到什么写什么。FARM 是希捷厂商私有码（私有日志页），
# 编码方式不统一，任何换算 / 世纪回退 / 年周判断都等于替用户推断；旧版曾因
# 自行换算产出明显错误的年份，就是教训。年周含义与准确生产日期一律以盘体
# 标签 DOM（Date of Manufacture，精确到日）为准，标签始终比 FARM 权威。
# 提取不到数字时返回 1，由调用方按「未提供 / 格式未识别」处理。
smart_farm_date_fmt() {
    local raw="$1"
    raw=$(echo "$raw" | grep -oE '[0-9]+' | head -1)
    [ -n "$raw" ] || return 1
    echo "$raw"
}

# 返回三行：日期 | 来源 | 补充说明（用换行分隔，由调用方拆分）
smart_get_disk_mfg() {
    local dev="$1" backend="$2" date="" src="" note=""

    if [ "$backend" != "smartctl" ] || [ -z "${SMARTCTL_BIN:-}" ]; then
        if [ "$backend" = "none" ]; then
            printf '%s\n%s\n%s\n' "未提供" "无可用 SMART 后端" \
                "请放静态 smartctl 到脚本同目录（或安装 python3），才能读取 FARM / 厂商日期信息"
        else
            printf '%s\n%s\n%s\n' "未提供" "内嵌 ioctl 探针" \
                "FARM / 厂商日期码需要 smartctl 7.4+；请放静态 smartctl 到脚本同目录"
        fi
        return 0
    fi

    local si model farm raw farm_hours smart_hours v
    si=$("$SMARTCTL_BIN" -i "$dev" 2>/dev/null)
    model=$(echo "$si" | grep -iE '^(Device Model|Model Number|Product):' \
            | head -1 | cut -d: -f2- | trim)

    # ① 少数 SCSI/SAS 设备会在 -i 里直接给 Manufactured / Date of Manufacture
    v=$(echo "$si" | grep -iE '^(Manufactured|Manufacture Date|Date of Manufacture|Mfg Date)[[:space:]]*:' \
        | head -1 | cut -d: -f2- | trim)
    if [ -n "$v" ]; then
        date="$v"; src="smartctl -i（厂商提供）"
    fi

    # ② Seagate FARM：只对疑似希捷盘尝试，避免每块盘多一次无谓调用
    if [ -z "$date" ] && echo "$model $si" | grep -qiE 'seagate|ST[0-9]{4}[A-Z]'; then
        farm=$("$SMARTCTL_BIN" -l farm "$dev" 2>/dev/null)
        raw=$(echo "$farm" | grep -iE '^[[:space:]]*Assembly Date' \
              | head -1 | cut -d: -f2- | trim)
        if [ -n "$raw" ]; then
            v=$(smart_farm_date_fmt "$raw")
            if [ -n "$v" ]; then
                date="$v"
                src="Seagate FARM（smartctl -l farm）"
                farm_hours=$(echo "$farm" | grep -iE '^[[:space:]]*Power on Hours:' \
                             | head -1 | cut -d: -f2- | trim)
            else
                date="格式未识别（原始值 ${raw}）"
                src="Seagate FARM（smartctl -l farm）"
            fi
        fi
    fi

    # 型号与 SN 已在「四、硬盘与 SMART 通电信息」单独成列，这里不再重复
    note=""
    if [ -z "$date" ]; then
        date="未提供"
        src="无标准字段"
        note="凭 SN 查厂商官网或盘体标签（型号/SN 见本节上方硬盘信息表）"
        if [ "${SMARTCTL_FARM_OK:-0}" -eq 0 ] && [ "$backend" = "smartctl" ]; then
            note="${note}；当前后端不支持 FARM，换希捷盘也读不到装配日期（见上方「后端能力」行）"
        fi
    else
        note="装配日期不等于购买或首次使用日期，以盘体标签为准"
    fi
    # FARM 通电小时与 SMART 通电小时交叉核对（识别被清零的翻新盘）
    if [ -n "${farm_hours:-}" ]; then
        smart_hours=$(smart_extract_value "$("$SMARTCTL_BIN" -A "$dev" 2>/dev/null)" 'Power[_ ]On[_ ]Hours')
        smart_hours=$(smart_normalize_hours "$smart_hours")
        if [ -n "$smart_hours" ] && [ "$smart_hours" != "$farm_hours" ]; then
            note="${note}；⚠️ FARM 通电 ${farm_hours}h ≠ SMART 通电 ${smart_hours}h，疑似计数器被重置，建议复核"
        else
            note="${note}；FARM 通电 ${farm_hours}h（与 SMART 一致）"
        fi
    fi
    printf '%s\n%s\n%s\n' "$date" "$src" "$note"
}

# =============================================================================
# SMART 后端：随包静态 smartctl → 系统 smartctl → 内嵌原生 ioctl 探针
# 设计目标：离线批量分发时，目标机无需联网、无需安装任何软件包
# =============================================================================
SMART_BACKEND="none"                    # smartctl | native | none
SMARTCTL_BIN="${SMARTCTL_BIN:-}"        # 可由环境变量指定随包二进制
SMART_PY="${SMART_PY:-}"                # 可由环境变量指定 python3
SMART_PROBE_PY=""
SMART_PROBE_IS_TMP=0
SMARTCTL_VERSION=""             # 实际采用的 smartctl 版本（如 7.1 / 7.5）
SMARTCTL_SOURCE=""              # 来源级别：环境变量 / 随包静态 / 系统自带 / 内嵌探针
SMARTCTL_FARM_OK=0              # 版本是否 >= 7.4（支持 -l farm 读出厂日期）
SMART_ENV_IS_VM=0               # 是否虚拟机 / 云主机 / 虚拟块设备
SMART_ENV_DESC=""               # 运行环境描述
SMART_ENV_REASON=""             # 判定依据
HW_RAID_CTRL=0                  # collect_raid_info 检测到 PCI class 0x0104 控制器时置 1
HW_RAID_CTRL_NOTE=""            # 判据原文（PCI 地址 + class + lspci 可读名），供 SMART 段说明
SMART_NATIVE_FAIL_REASON=""     # 内嵌探针不可用的真实原因（无 python3 / 自检失败 / 写不了临时文件）
PERF_TEST_FILE=""               # 当前性能测试 mktemp 文件路径；EXIT/INT/TERM trap 用来清理大文件
LOCK_FILE=""                    # 当前输出文件的 flock 载体；EXIT trap 只关 FD，不删文件
SCRIPT_DIR=$(cd "$(dirname "$0")" 2>/dev/null && pwd)
[ -z "$SCRIPT_DIR" ] && SCRIPT_DIR="."

cleanup_smart_runtime() {
    if [ "$SMART_PROBE_IS_TMP" -eq 1 ] && [ -n "$SMART_PROBE_PY" ] && [ -f "$SMART_PROBE_PY" ]; then
        rm -f "$SMART_PROBE_PY" 2>/dev/null
    fi
    # 若性能测试中途退出（Ctrl-C / TERM），mktemp 生成的 .disk_write_test_*
    # 会留在磁盘上（最大可达 DISK_TEST_SIZE，巡检时可能 10G+）。
    # 仅在非 blockdev TEST_FILE_DIR 上尝试清理，避免误删块设备节点。
    if [ -n "${PERF_TEST_FILE:-}" ] && [ -f "${PERF_TEST_FILE}" ] \
        && [ ! -b "${PERF_TEST_FILE}" ] && [ ! -c "${PERF_TEST_FILE}" ]; then
        rm -f "${PERF_TEST_FILE}" 2>/dev/null
    fi
    # 锁文件：**永不删除**。
    # 旧版 EXIT trap rm 锁文件会触发经典 TOCTOU 并发 bug：持有者刚解锁、
    # trap 把 inode 删掉、等待者此时才 flock（旧 inode 被解锁）、新进程立刻
    # 创 inode 又 flock 成功，三者同时进入临界区，丢页签 + 重号 + 全 exit 0。
    # flock 与文件描述符绑定，进程退出后内核自动释放；残留的 .lock 只是个
    # 空文件载体，不影响正确性、也不影响交付（README 已同步更新）。
    if [ -n "${LOCK_FILE:-}" ]; then
        exec 200>&- 2>/dev/null
    fi
}
trap cleanup_smart_runtime EXIT
# 单独接管 INT/TERM：默认 handler 返回后 bash 会继续执行，Ctrl-C 实际不会
# 中止采集（还会继续写盘）。这里显式 exit，并让 EXIT trap 负责清理。
trap 'exit 130' INT
trap 'exit 143' TERM

# 内嵌探针源码（单文件分发时用；与随包 smart_probe.py 内容完全一致）
write_embedded_probe() {
    local out="$1"
    cat > "$out" << 'SMART_PROBE_EOF'
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
smart_probe.py —— 零依赖硬盘 SMART 探针（免安装 / 离线可用）

无需 smartmontools、无需编译、无需联网，仅用 Python 3 标准库：
  * SATA / SAS / 多数 USB 桥：SG_IO + ATA PASS-THROUGH(12/16) 读 SMART READ DATA
  * NVMe：NVME_IOCTL_ADMIN_CMD + Get Log Page (LID=0x02 SMART/Health)

运行要求：root（或 CAP_SYS_RAWIO）；设备需能透传 ATA/NVMe 命令。
用法：python3 smart_probe.py /dev/sda [/dev/nvme0n1 ...]
      python3 smart_probe.py --self-test   # 合成数据自检，不访问真实磁盘
输出：每行一条记录，字段用 US(\\x1f) 分隔，共 10 列：
      设备 | 后端 | 通电小时 | 通电次数 | 健康 | 温度 | 备注 | 重映射 | 待处理 | 不可修复
      读不到的字段留空；失败不抛异常、不影响调用方。
"""
import ctypes
import fcntl
import os
import sys

US = "\x1f"

# ---------------------------------------------------------------------------
# SCSI Generic / ATA PASS-THROUGH
# ---------------------------------------------------------------------------
SG_IO = 0x2285
SG_DXFER_FROM_DEV = -3


class SgIoHdr(ctypes.Structure):
    _fields_ = [
        ("interface_id", ctypes.c_int),
        ("dxfer_direction", ctypes.c_int),
        ("cmd_len", ctypes.c_ubyte),
        ("mx_sb_len", ctypes.c_ubyte),
        ("iovec_count", ctypes.c_ushort),
        ("dxfer_len", ctypes.c_uint),
        ("dxferp", ctypes.c_void_p),
        ("cmdp", ctypes.c_void_p),
        ("sbp", ctypes.c_void_p),
        ("timeout", ctypes.c_uint),
        ("flags", ctypes.c_uint),
        ("pack_id", ctypes.c_int),
        ("usr_ptr", ctypes.c_void_p),
        ("status", ctypes.c_ubyte),
        ("masked_status", ctypes.c_ubyte),
        ("msg_status", ctypes.c_ubyte),
        ("sb_len_wr", ctypes.c_ubyte),
        ("host_status", ctypes.c_ubyte),
        ("driver_status", ctypes.c_ubyte),
        ("resid", ctypes.c_int),
        ("duration", ctypes.c_uint),
        ("info", ctypes.c_uint),
    ]


# ATA SMART READ DATA: features=0xD0, count=1, LBA mid=0x4F, LBA high=0xC2, cmd=0xB0
ATA_CDBS = (
    # SAT ATA PASS-THROUGH(12)，Linux libata 上最常用
    bytes((0xA1, 0x08, 0x0E, 0xD0, 0x01, 0x00, 0x4F, 0xC2, 0x00, 0xB0, 0x00, 0x00)),
    # DEVICE=0xA0（部分 HBA / USB 桥要求 device 寄存器为 LBA 模式）
    bytes((0xA1, 0x08, 0x0E, 0xD0, 0x01, 0x00, 0x4F, 0xC2, 0xA0, 0xB0, 0x00, 0x00)),
    # 部分桥接芯片要求 count=0
    bytes((0xA1, 0x08, 0x0E, 0xD0, 0x00, 0x00, 0x4F, 0xC2, 0x00, 0xB0, 0x00, 0x00)),
    # ATA PASS-THROUGH(16) 兜底
    bytes((0x85, 0x08, 0x0E, 0xD0, 0x00, 0x01, 0x00, 0x00,
           0x00, 0x4F, 0x00, 0xC2, 0x00, 0x00, 0xB0, 0x00)),
)


def parse_ata(buf):
    """解析 512 字节 SMART READ DATA，返回 {属性ID: RAW_VALUE}"""
    attrs = {}
    for i in range(30):
        off = 2 + i * 12
        e = buf[off:off + 12]
        if len(e) < 12:
            break
        aid = e[0]
        if aid == 0:
            continue
        attrs[aid] = int.from_bytes(e[5:11], "little")
    return attrs


# 设备根本不支持该 ioctl 时立即放弃，不再逐个试 CDB 变体，
# 避免批量场景下每块盘白等若干秒。
FATAL_ERRNOS = {1, 13, 19, 22, 25}  # EPERM EACCES ENODEV EINVAL ENOTTY


def probe_ata(dev):
    """返回 (attrs, note)；失败时 attrs 为空 dict"""
    fd = None
    last_err = ""
    try:
        fd = os.open(dev, os.O_RDONLY | getattr(os, "O_NONBLOCK", 0))
    except OSError as ex:
        return {}, "打开设备失败: %s" % ex.strerror

    try:
        for cdb in ATA_CDBS:
            try:
                data = ctypes.create_string_buffer(512)
                sense = ctypes.create_string_buffer(32)
                cdb_buf = ctypes.create_string_buffer(cdb, len(cdb))

                h = SgIoHdr()
                h.interface_id = ord("S")
                h.dxfer_direction = SG_DXFER_FROM_DEV
                h.cmd_len = len(cdb)
                h.mx_sb_len = 32
                h.dxfer_len = 512
                h.dxferp = ctypes.addressof(data)
                h.cmdp = ctypes.addressof(cdb_buf)
                h.sbp = ctypes.addressof(sense)
                h.timeout = 3000
                h.flags = 0
                h.pack_id = 0

                buf = ctypes.create_string_buffer(ctypes.sizeof(h))
                ctypes.memmove(buf, ctypes.byref(h), ctypes.sizeof(h))
                out = fcntl.ioctl(fd, SG_IO, bytearray(buf.raw))
                ho = SgIoHdr.from_buffer_copy(out)
                if ho.status != 0 or (ho.info & 0x1) or ho.driver_status != 0:
                    last_err = "SG_IO 返回异常 (status=0x%02x info=0x%x)" % (ho.status, ho.info)
                    continue

                attrs = parse_ata(data.raw[:512])
                if not any(k in attrs for k in (9, 12, 194, 190, 5, 197)):
                    last_err = "返回数据不是有效的 SMART 属性表"
                    continue
                return attrs, ""
            except OSError as ex:
                last_err = "ioctl SG_IO: %s" % (ex.strerror or ex)
                if ex.errno in FATAL_ERRNOS:
                    break
                continue
            except Exception as ex:  # 结构体/对齐差异等，不致命
                last_err = "SG_IO 解析异常: %s" % ex
                continue
    finally:
        try:
            os.close(fd)
        except OSError:
            pass

    return {}, last_err or "设备未返回 SMART 数据"


# ---------------------------------------------------------------------------
# NVMe Get Log Page (SMART / Health, LID 0x02)
# ---------------------------------------------------------------------------
class NvmeAdminCmd(ctypes.Structure):
    _fields_ = [
        ("opcode", ctypes.c_uint8),
        ("flags", ctypes.c_uint8),
        ("rsvd1", ctypes.c_uint16),
        ("nsid", ctypes.c_uint32),
        ("cdw2", ctypes.c_uint32),
        ("cdw3", ctypes.c_uint32),
        ("metadata", ctypes.c_uint64),
        ("addr", ctypes.c_uint64),
        ("metadata_len", ctypes.c_uint32),
        ("data_len", ctypes.c_uint32),
        ("cdw10", ctypes.c_uint32),
        ("cdw11", ctypes.c_uint32),
        ("cdw12", ctypes.c_uint32),
        ("cdw13", ctypes.c_uint32),
        ("cdw14", ctypes.c_uint32),
        ("cdw15", ctypes.c_uint32),
        ("timeout_ms", ctypes.c_uint32),
        ("result", ctypes.c_uint32),
    ]


def _iowr(magic, nr, size):
    return (3 << 30) | (size << 16) | (ord(magic) << 8) | nr


NVME_IOCTL_ADMIN_CMD = _iowr("N", 0x41, ctypes.sizeof(NvmeAdminCmd))


def parse_nvme(log):
    """解析 512 字节 SMART/Health Log，返回 dict"""
    return {
        "critical": log[0],
        "temp_k": int.from_bytes(log[1:3], "little"),
        "power_cycles": int.from_bytes(log[112:120], "little"),
        "power_on_hours": int.from_bytes(log[128:136], "little"),
        "unsafe_shutdowns": int.from_bytes(log[144:152], "little"),
    }


def probe_nvme(dev, name):
    # 命名空间节点 /dev/nvme0n1 与控制器节点 /dev/nvme0 都试一遍
    import re
    cands = [dev]
    ctrl = os.path.join(os.path.dirname(dev) or "/dev",
                        re.sub(r"n\d+$", "", name))
    if ctrl != dev and os.path.exists(ctrl):
        cands.append(ctrl)

    nsids = [0xFFFFFFFF, 0]
    try:
        p = "/sys/block/%s/nsid" % name
        if os.path.isfile(p):
            nsids.insert(0, int(open(p).read().strip()))
    except Exception:
        pass

    last_err = ""
    for path in cands:
        fd = None
        try:
            fd = os.open(path, os.O_RDONLY | getattr(os, "O_NONBLOCK", 0))
        except OSError as ex:
            last_err = "打开设备失败: %s" % ex.strerror
            continue
        try:
            for nsid in nsids:
                try:
                    data = ctypes.create_string_buffer(512)
                    c = NvmeAdminCmd()
                    c.opcode = 0x02          # Get Log Page
                    c.nsid = nsid
                    c.addr = ctypes.addressof(data)
                    c.data_len = 512
                    c.cdw10 = 0x02 | (127 << 16)   # LID=0x02, NUMDL=127 (128 dwords)
                    c.cdw11 = 0
                    c.timeout_ms = 3000

                    raw = ctypes.string_at(ctypes.byref(c), ctypes.sizeof(c))
                    fcntl.ioctl(fd, NVME_IOCTL_ADMIN_CMD, bytearray(raw))
                    info = parse_nvme(data.raw[:512])
                    # 合理性校验，避免把未初始化的内存当作 SMART 日志
                    if not (250 <= info["temp_k"] <= 450):
                        last_err = "SMART/Health 日志校验失败"
                        continue
                    if not (0 <= info["power_on_hours"] <= 2000000):
                        last_err = "通电时长超出合理范围"
                        continue
                    if info["critical"] & 0xC0:
                        last_err = "Critical Warning 保留位非零"
                        continue
                    return info, ""
                except OSError as ex:
                    last_err = "ioctl NVME_IOCTL_ADMIN_CMD: %s" % (ex.strerror or ex)
                    if ex.errno in FATAL_ERRNOS:
                        break
                    continue
                except Exception as ex:
                    last_err = "NVMe 日志解析异常: %s" % ex
                    continue
        finally:
            try:
                os.close(fd)
            except OSError:
                pass

    return {}, last_err or "设备未返回 NVMe SMART/Health 日志"


# ---------------------------------------------------------------------------
# 统一输出
# ---------------------------------------------------------------------------
def clean(s):
    return str(s).replace(US, ";").replace("\n", " ").replace("\r", " ").replace("\t", " ")


def probe_one(dev):
    name = os.path.basename(dev)
    hours = cycles = health = temp = ""
    realloc = pending = offline = ""
    note = ""

    if name.startswith("nvme"):
        backend = "原生ioctl-NVMe"
        info, err = probe_nvme(dev, name)
        if info:
            hours = info["power_on_hours"]
            cycles = info["power_cycles"]
            tc = info["temp_k"] - 273
            temp = "%d°C" % tc if 0 < tc < 120 else ""
            health = "PASSED" if info["critical"] == 0 else "WARNING (critical=0x%02x)" % info["critical"]
        else:
            note = err
    else:
        backend = "原生ioctl-ATA/SAT"
        attrs, err = probe_ata(dev)
        if attrs:
            if 9 in attrs:
                hours = attrs[9]
            if 12 in attrs:
                cycles = attrs[12]
            if 194 in attrs:
                t = attrs[194] & 0xFF
                temp = "%d°C" % t if 0 < t < 120 else ""
            elif 190 in attrs:
                t = attrs[190] & 0xFF
                temp = "%d°C" % t if 0 < t < 120 else ""
            realloc = attrs.get(5, "")
            pending = attrs.get(197, "")
            offline = attrs.get(198, "")
            bad = [k for k in (5, 197, 198) if attrs.get(k, 0)]
            health = "属性正常" if not bad else "警告 (异常属性: %s)" % "/".join(str(x) for x in bad)
            if not hours and not cycles:
                note = "属性表中无 ID9/ID12（厂商自定义布局）"
        else:
            note = err

    fields = (dev, backend, hours, cycles, health, temp, note,
              realloc, pending, offline)
    return US.join(clean(f) for f in fields)


def self_test():
    """用合成数据自检解析器；不访问任何真实磁盘，可在任意离线机器上跑"""
    b = bytearray(512)

    def put(idx, aid, raw):
        off = 2 + idx * 12
        b[off] = aid
        b[off + 5:off + 11] = raw.to_bytes(6, "little")

    put(0, 9, 12345)
    put(1, 12, 234)
    put(2, 194, 32)
    put(3, 198, 3)
    a = parse_ata(bytes(b))
    assert a[9] == 12345 and a[12] == 234 and a[194] == 32 and a[198] == 3, a

    n = bytearray(512)
    n[1:3] = (304).to_bytes(2, "little")
    n[112:120] = (56).to_bytes(8, "little")
    n[128:136] = (1234).to_bytes(8, "little")
    i = parse_nvme(bytes(n))
    assert i["power_on_hours"] == 1234 and i["power_cycles"] == 56, i
    assert i["temp_k"] - 273 == 31, i

    # SgIoHdr 布局必须与 Linux sg_io_hdr.h 一致：偏移错位会让 ioctl 把
    # cmdp/dxferp 指向错误内存，轻则 EIO、重则踩内存
    if ctypes.sizeof(ctypes.c_void_p) == 8:
        expect_off = {"dxferp": 16, "cmdp": 24, "sbp": 32, "timeout": 40,
                      "status": 64}
        expect_size = 88
    else:
        expect_off = {"dxferp": 16, "cmdp": 20, "sbp": 24, "timeout": 28,
                      "status": 44}
        expect_size = 64
    for _fname, _off in expect_off.items():
        _got = getattr(SgIoHdr, _fname).offset
        assert _got == _off, "SgIoHdr.%s offset=%d 期望 %d" % (
            _fname, _got, _off)
    assert ctypes.sizeof(SgIoHdr) == expect_size, ctypes.sizeof(SgIoHdr)

    # CDB 关键字节：opcode、feature=SMART(0xD0)、LBA mid=0x4F、
    # LBA high=0xC2、command=0xB0——错一个字节设备直接返回 ILLEGAL REQUEST
    assert len(ATA_CDBS) == 4, len(ATA_CDBS)
    for _cdb in ATA_CDBS[:3]:
        assert len(_cdb) == 12 and _cdb[0] == 0xA1, _cdb
        assert (_cdb[3], _cdb[6], _cdb[7], _cdb[9]) == (0xD0, 0x4F, 0xC2, 0xB0), _cdb
    _c16 = ATA_CDBS[3]
    assert len(_c16) == 16 and _c16[0] == 0x85, _c16
    assert (_c16[3], _c16[9], _c16[11], _c16[14]) == (0xD0, 0x4F, 0xC2, 0xB0), _c16

    # SG_IO 冒烟（仅 Linux 生效）：对 /dev/null 发 ioctl，期望得到
    # FATAL_ERRNOS 里的「设备不支持」类错误；TypeError 说明参数/缓冲区
    # 类型错——不捕获，直接炸出来判失败
    try:
        _fd = os.open("/dev/null", os.O_RDONLY)
    except OSError:
        _fd = -1
    if _fd >= 0:
        try:
            _buf = ctypes.create_string_buffer(ctypes.sizeof(SgIoHdr))
            try:
                fcntl.ioctl(_fd, SG_IO, bytearray(_buf.raw))
                raise AssertionError("SG_IO(/dev/null) 意外成功")
            except OSError as _ex:
                assert _ex.errno in FATAL_ERRNOS, \
                    "SG_IO errno=%s 不在 FATAL_ERRNOS" % _ex.errno
        finally:
            os.close(_fd)

    # 对外输出契约：US 分隔 10 列，设备打不开也要干净返回、不抛异常
    _row = probe_one("/dev/this-device-does-not-exist-cd0")
    assert len(_row.split(US)) == 10, _row

    print("OK  ATA/NVMe 解析器自检通过 | NVME_IOCTL_ADMIN_CMD=0x%08X | "
          "nvme_admin_cmd=%d bytes | python=%s" %
          (NVME_IOCTL_ADMIN_CMD, ctypes.sizeof(NvmeAdminCmd),
           sys.version.split()[0]))
    return 0


def main():
    devs = sys.argv[1:]
    if devs and devs[0] == "--self-test":
        return self_test()
    if not devs:
        return 0
    for d in devs:
        try:
            print(probe_one(d))
        except Exception as ex:
            print(US.join((clean(d), "原生ioctl", "", "", "", "",
                           "探针异常: %s" % clean(ex), "", "", "")))
    return 0


if __name__ == "__main__":
    sys.exit(main())
SMART_PROBE_EOF
    chmod 600 "$out" 2>/dev/null
}

SMARTCTL_REJECT_REASON=""

# 当前机器架构 → 随包二进制的候选后缀（按优先级排列）
smart_arch_tags() {
    local m; m=$(uname -m 2>/dev/null)
    case "$m" in
        x86_64|amd64)            echo "amd64 x86_64 x64" ;;
        aarch64|arm64)           echo "arm64 aarch64" ;;
        armv7l|armv8l|armhf)     echo "armhf armv7 arm" ;;
        i386|i486|i586|i686)     echo "i386 x86" ;;
        loongarch64)             echo "loongarch64 loong64" ;;
        mips64el)                echo "mips64el" ;;
        ppc64le|ppc64el)         echo "ppc64el ppc64le" ;;
        riscv64)                 echo "riscv64" ;;
        *)                       echo "$m" ;;
    esac
}

# 启动预检：可执行文件不仅要存在，还得真能在本机跑起来。
# 拦下 "Exec format error"（架构不符）和 "GLIBC_x.xx not found"（glibc 过旧）。
smartctl_usable() {
    local bin="$1" out rc
    [ -x "$bin" ] || { SMARTCTL_REJECT_REASON="不可执行（请 chmod +x）"; return 1; }
    out=$("$bin" --version 2>&1)
    rc=$?
    if echo "$out" | grep -qiE 'GLIBC_|GLIBCXX_|Exec format error|cannot execute binary|error while loading shared libraries|Wrong ELF class'; then
        SMARTCTL_REJECT_REASON="架构或系统库不兼容: $(echo "$out" | head -1 | cut -c1-160)"
        return 1
    fi
    if [ "$rc" -eq 0 ] || echo "$out" | grep -qi 'smartctl'; then
        return 0
    fi
    SMARTCTL_REJECT_REASON="启动失败(退出码 ${rc}): $(echo "$out" | head -1 | cut -c1-160)"
    return 1
}

smart_use_binary() {
    local cand="$1" src="$2"
    SMARTCTL_BIN="$cand"
    SMART_BACKEND="smartctl"
    SMARTCTL_SOURCE="${src:-未标注}"
    local full; full=$("$cand" --version 2>/dev/null | head -1 | trim)
    SMARTCTL_VERSION=$(echo "$full" | grep -oE 'smartctl [0-9]+\.[0-9]+' | awk '{print $2}')
    [ -z "$SMARTCTL_VERSION" ] && SMARTCTL_VERSION=$(echo "$full" | grep -oE '[0-9]+\.[0-9]+' | head -1)
    # -l farm（希捷出厂装配日期）是 7.4 才加入的；7.1 等老版本调用会失败，
    # 报表里必须写明原因，否则以后换希捷盘会误以为"盘不支持"。
    SMARTCTL_FARM_OK=0
    [ -n "$SMARTCTL_VERSION" ] && ver_ge "$SMARTCTL_VERSION" "7.4" && SMARTCTL_FARM_OK=1
    return 0
}

# ③ 内嵌 ioctl 探针（独立成函数，便于 SMART_FORCE_NATIVE 强制走这条路做对照）
smart_try_native() {
    SMART_NATIVE_FAIL_REASON=""
    local probe_ok=0 py_found=0 c cand d probe_out
    if [ -f "${SCRIPT_DIR}/smart_probe.py" ]; then
        SMART_PROBE_PY="${SCRIPT_DIR}/smart_probe.py"
        probe_ok=1
    else
        for d in "${TMPDIR:-/tmp}" "${OUTPUT_DIR:-.}" "."; do
            [ -d "$d" ] && [ -w "$d" ] || continue
            # mktemp 以 O_EXCL 创建，防 /tmp 下预埋同名 symlink 劫持写入
            SMART_PROBE_PY=$(mktemp "${d}/.smart_probe_XXXXXXXX.py" 2>/dev/null) \
                || { SMART_PROBE_PY=""; continue; }
            if write_embedded_probe "$SMART_PROBE_PY" && [ -s "$SMART_PROBE_PY" ]; then
                SMART_PROBE_IS_TMP=1; probe_ok=1; break
            fi
            rm -f "$SMART_PROBE_PY"
            SMART_PROBE_PY=""
        done
        if [ "$probe_ok" -eq 0 ]; then
            SMART_BACKEND="none"
            SMART_NATIVE_FAIL_REASON="无法写入内嵌探针临时文件（检查 /tmp 与输出目录写权限）"
            return 1
        fi
    fi
    # 自检必须同时满足 rc=0 且输出含探针自己的标记：只看返回码时，
    # /bin/true、空壳包装脚本等"假解释器"会被误判为可用，随后真正采集
    # 拿到空输出 → 通电信息静默留空且无诊断。标记来自探针 self_test()。
    if [ -n "$SMART_PY" ] && [ -x "$SMART_PY" ]; then
        py_found=1
        if probe_out=$("$SMART_PY" "$SMART_PROBE_PY" --self-test 2>/dev/null) \
           && printf '%s' "$probe_out" | grep -q '^OK  ATA/NVMe'; then
            SMART_BACKEND="native"; return 0
        fi
    fi
    for c in python3 python; do
        if command -v "$c" &>/dev/null; then
            py_found=1
            cand=$(command -v "$c")
            if probe_out=$("$cand" "$SMART_PROBE_PY" --self-test 2>/dev/null) \
               && printf '%s' "$probe_out" | grep -q '^OK  ATA/NVMe'; then
                SMART_PY="$cand"; SMART_BACKEND="native"; return 0
            fi
        fi
    done
    SMART_BACKEND="none"
    # 「无解释器」和「有解释器但自检失败」处置方式不同，
    # 必须分别给结论，否则排错方向会被带偏（历史文案的教训）
    if [ "$py_found" -eq 0 ]; then
        SMART_NATIVE_FAIL_REASON="未找到可用的 python3 解释器，且无可用 smartctl"
    else
        SMART_NATIVE_FAIL_REASON="python3 存在但内嵌 ioctl 探针 --self-test 未通过（多为 Python 2 / ABI 不兼容），且无可用 smartctl"
    fi
    return 1
}

detect_smart_backend() {
    local tags t cand sysctl
    tags=$(smart_arch_tags)

    # 只用于对照测试：跳过所有 smartctl 候选，精确复现"机器上完全没装 smartctl"
    # 的场景，不必去改 /usr/sbin 或临时挪动系统文件。
    if [ "${SMART_FORCE_NATIVE:-0}" = "1" ]; then
        log_info "SMART_FORCE_NATIVE=1：跳过全部 smartctl 候选，强制使用内嵌 ioctl 探针"
        smart_try_native; return $?
    fi

    # ① 显式指定的二进制（环境变量 + 预解包文件）
    # 用数组收集候选：SCRIPT_DIR 或 SMARTCTL_BIN 含空格时，
    # `for cand in $cands` 的词分割会把路径拆碎丢弃
    local env_bin="$SMARTCTL_BIN" t
    local -a cands=()
    [ -n "$SMARTCTL_BIN" ] && cands+=("$SMARTCTL_BIN")
    for t in $tags; do
        cands+=("${SCRIPT_DIR}/smartctl.${t}")
        cands+=("${SCRIPT_DIR}/bin/${t}/smartctl")
        cands+=("${SCRIPT_DIR}/smartctl/${t}/smartctl")
    done
    cands+=("${SCRIPT_DIR}/smartctl")
    for cand in "${cands[@]}"; do
        [ -e "$cand" ] || continue
        local src="随包静态文件"
        [ -n "$env_bin" ] && [ "$cand" = "$env_bin" ] && src="环境变量 SMARTCTL_BIN"
        if smartctl_usable "$cand"; then
            smart_use_binary "$cand" "$src"; return 0
        fi
        log_info "跳过 ${cand}: ${SMARTCTL_REJECT_REASON}"
    done
    SMARTCTL_BIN=""

    # ② 系统 PATH 里的 smartctl
    if command -v smartctl &>/dev/null; then
        sysctl=$(command -v smartctl)
        if smartctl_usable "$sysctl"; then
            smart_use_binary "$sysctl" "系统自带"; return 0
        fi
        log_info "跳过系统 ${sysctl}: ${SMARTCTL_REJECT_REASON}"
    fi

    # ③ 回退：随包 / 内嵌 Python 原生 ioctl 探针
    smart_try_native; return $?
}

# =============================================================================
# 版本比较：smartctl 是否 >= 7.4（决定能否用 -l farm 读希捷出厂装配日期）
# =============================================================================
ver_ge() {  # a >= b ?
    if [ -z "$1" ] || [ -z "$2" ]; then return 1; fi
    if printf '%s\n' "$1" | sort -V >/dev/null 2>&1; then
        [ "$(printf '%s\n%s\n' "$1" "$2" | sort -V | head -1)" = "$2" ]
    else
        awk -v a="$1" -v b="$2" 'BEGIN{
            split(a,x,"."); split(b,y,".");
            for(i=1;i<=3;i++){
                if((x[i]+0)>(y[i]+0)) exit 0;
                if((x[i]+0)<(y[i]+0)) exit 1;
            }
            exit 0;
        }'
    fi
}

# =============================================================================
# 运行环境探测：虚拟磁盘 / 云块存储不提供 SMART 通电属性，这是预期行为，
# 不该记成警告，也不该提示"可能需要 root"误导用户。
# =============================================================================
smart_detect_env() {
    [ -n "${SMART_ENV_DETECTED:-}" ] && return 0
    SMART_ENV_IS_VM=0
    SMART_ENV_DESC="物理机（未检测到虚拟化特征）"
    SMART_ENV_REASON=""

    local vendor="" product="" virt="" disk_model="" blob="" ev="" hit="" p
    if [ "${TOOL_DMIDECODE:-0}" -eq 1 ]; then
        vendor=$(dmidecode -s system-manufacturer 2>/dev/null | head -1 | trim)
        product=$(dmidecode -s system-product-name 2>/dev/null | head -1 | trim)
    fi
    [ -z "$vendor" ]  && vendor=$(cat /sys/class/dmi/id/sys_vendor 2>/dev/null | head -1 | trim)
    [ -z "$product" ] && product=$(cat /sys/class/dmi/id/product_name 2>/dev/null | head -1 | trim)
    if command -v systemd-detect-virt &>/dev/null; then
        virt=$(systemd-detect-virt --vm 2>/dev/null | head -1 | trim)
    fi
    if [ "${TOOL_LSBLK:-0}" -eq 1 ]; then
        disk_model=$(lsblk -d -n -o VENDOR,MODEL 2>/dev/null \
                     | grep -viE '^[[:space:]]*$' | head -3 | tr '\n' ' ' | trim)
    fi
    blob="$vendor $product $virt $disk_model"

    # systemd-detect-virt 明确报告虚拟化类型时直接采信（kvm / qemu / xen / oracle ...）
    if [ -n "$virt" ] && [ "$virt" != "none" ]; then
        hit="systemd-detect-virt: ${virt}"
    fi

    if [ -z "$hit" ]; then
    for ev in "QEMU" "KVM" "OracleCloud" "Oracle Cloud" "VMware" "VirtualBox" \
              "Xen" "Parallels" "Bochs" "virtio" \
              "Virtio" "BlockVolume" "Virtual Machine" "Hyper-V" "Amazon EC2" \
              "Google Compute" "Alibaba Cloud" "OpenStack" "Proxmox" "libvirt" \
              "OpenTelekomCloud" "Huawei Cloud" "FusionCompute" "ZStack"; do
        case "$blob" in *"$ev"*) hit="$ev"; break ;; esac
    done
    fi
    if [ -z "$hit" ]; then
        for p in /sys/block/*/device; do
            [ -e "$p" ] || continue
            case "$p" in
                */loop*|*/ram*|*/zram*|*/dm-*|*/md*|*/pmem*|*/nbd*) continue ;;
            esac
            case "$(readlink -f "$p" 2>/dev/null)" in
                *virtio*) hit="virtio-blk"; break ;;
            esac
        done
    fi

    if [ -n "$hit" ]; then
        SMART_ENV_IS_VM=1
        SMART_ENV_DESC="虚拟机 / 云主机（特征: ${hit}）"
        SMART_ENV_REASON="制造商: ${vendor:-未知} | 产品: ${product:-未知} | 磁盘: ${disk_model:-未知} | 虚拟化: ${virt:-未识别}"
    fi
    SMART_ENV_DETECTED=1
}

# 统一 TSV（US 分隔，10 列）：
# 设备 | 后端 | 通电小时 | 通电次数 | 健康 | 温度 | 备注 | 重映射 | 待处理 | 不可修复
smart_query_smartctl() {
    local dev="$1" a hours cycles health temp note="" realloc pending offline raw_msg
    # 2>&1 才能拿到 "does not support SMART" / "Permission denied" 等诊断信息
    a=$("$SMARTCTL_BIN" -A "$dev" 2>&1)
    hours=$(smart_extract_value "$a" 'Power[_ ]On[_ ]Hours')
    hours=$(smart_normalize_hours "$hours")
    cycles=$(smart_extract_value "$a" 'Power[_ ]Cycle[s]?([_ ]Count)?')
    health=$(smart_get_health "$dev")
    temp=$(smart_get_temp "$a")
    realloc=$(smart_get_attr "$a" "Reallocated_Sector_Ct")
    pending=$(smart_get_attr "$a" "Current_Pending_Sector")
    offline=$(smart_get_attr "$a" "Offline_Uncorrectable")

    if [ -z "$hours" ] && [ -z "$cycles" ]; then
        if   echo "$a" | grep -qiE 'permission denied|operation not permitted'; then
            note="权限不足：请以 root 运行（或授予 CAP_SYS_RAWIO）"
        elif echo "$a" | grep -qiE 'does not support SMART|not supported|inappropriate ioctl|unsupported|SMART support is.*[Uu]navailable'; then
            note="设备不支持或未返回 SMART 属性表（虚拟盘 / 云盘 / USB 桥 / RAID 未透传时常见）"
        elif echo "$a" | grep -qiE 'device open failed|no such device|read failed|Input/output error'; then
            note="设备无法打开或读取：请确认设备路径与内核驱动"
        else
            note="设备未返回 ID 9 通电时长 / ID 12 通电次数属性"
        fi
        raw_msg=$(echo "$a" \
                  | grep -iE \
                        -e 'permission denied'  -e 'operation not permitted' \
                        -e 'does not support'   -e 'not supported' \
                        -e 'unsupported'        -e 'inappropriate ioctl' \
                        -e 'device open'        -e 'no such device' \
                        -e 'read failed'        -e 'SMART support is' \
                        -e 'error' -e 'warning' \
                  | head -2 | tr '\n' ';' | sed 's/;*$//' | cut -c1-140 | trim)
        [ -n "$raw_msg" ] && note="${note}｜smartctl: ${raw_msg}"
    fi
    printf '%s\037%s\037%s\037%s\037%s\037%s\037%s\037%s\037%s\037%s\n' \
        "$dev" "smartctl" "$hours" "$cycles" "$health" "$temp" "$note" \
        "$realloc" "$pending" "$offline"
}

smart_query() {
    local dev="$1"
    if [ "$SMART_BACKEND" = "smartctl" ]; then
        smart_query_smartctl "$dev"
    elif [ "$SMART_BACKEND" = "native" ]; then
        "$SMART_PY" "$SMART_PROBE_PY" "$dev" 2>/dev/null | head -1
    else
        printf '%s\037%s\037%s\037%s\037%s\037%s\037%s\037%s\037%s\037%s\n' \
            "$dev" "无可用后端" "" "" "" "" "${SMART_NATIVE_FAIL_REASON:-无可用 SMART 后端}" "" "" ""
    fi
}

# 解析一行 TSV 并写入全局变量，避免子 shell 丢失数据
smart_parse_line() {
    local line="$1"
    IFS=$'\037' read -r \
        Q_DEV Q_BACKEND Q_HOURS Q_CYCLES Q_HEALTH Q_TEMP Q_NOTE \
        Q_REALLOC Q_PENDING Q_OFFLINE <<< "$line"
}

# 把 SMART 结果写成一组明细行（-d 详细测试段复用）。
# 通电/健康/温度/出厂日期在「四、硬盘与 SMART 通电信息」已有完整表格，这里压成摘要并指向该节，
# 避免 -d 段把同一组数字重复 8 行；只保留详细段独有的固件版本、关键扇区计数。
add_smart_detail_rows() {
    local disk="$1" line si sn fw
    line=$(smart_query "$disk")
    smart_parse_line "$line"

    if [ "$SMART_BACKEND" = "smartctl" ]; then
        si=$("$SMARTCTL_BIN" -i "$disk" 2>/dev/null)
        sn=$(echo "$si" | grep -i 'Serial Number'   | head -1 | cut -d: -f2- | trim)
        fw=$(echo "$si" | grep -i 'Firmware Version' | head -1 | cut -d: -f2- | trim)
        add_row "序列号 / 固件版本" "${sn:-未提供} / ${fw:-未提供}"
    fi

    local life="" extra=""
    [ -n "$Q_HOURS" ]  && life="${Q_HOURS} 小时"
    [ -n "$Q_CYCLES" ] && life="${life}${life:+ / }${Q_CYCLES} 次"
    [ -n "$Q_HEALTH" ] && extra="$Q_HEALTH"
    [ -n "$Q_TEMP" ]   && extra="${extra}${extra:+ / }${Q_TEMP}"
    add_row "通电与健康" "${life:-未获取到} / ${extra:-未获取到}（详见「四、硬盘与 SMART 通电信息」）"

    # 三项都列出来，缺的写「—」（没读到），不能拼成只有一项的
    # 「重分配 0」让人误以为其余两项也是 0
    if [ -n "${Q_REALLOC}${Q_PENDING}${Q_OFFLINE}" ]; then
        add_row "关键扇区计数" "重分配 ${Q_REALLOC:-—} / 待处理 ${Q_PENDING:-—} / 不可修复 ${Q_OFFLINE:-—}"
    fi
    [ -n "$Q_NOTE" ] && add_row "采集备注" "$Q_NOTE"

    local mfg md
    mfg=$(smart_get_disk_mfg "$disk" "$SMART_BACKEND")
    md=$(echo "$mfg" | sed -n '1p')
    add_row "出厂 / 装配日期" "${md:-未提供}（详见「四、硬盘与 SMART 通电信息」）"

    smart_detect_env
    if [ "$SMART_ENV_IS_VM" -eq 1 ]; then
        add_row "运行环境" "$SMART_ENV_DESC"
        if [ -z "$Q_HOURS" ] && [ -z "$Q_CYCLES" ]; then
            add_row "通电信息说明" "虚拟磁盘 / 云块存储不提供物理通电计数器，属预期行为；如需该数据请在宿主机或物理机上采集"
        fi
    fi
    add_blank
}

# =============================================================================
# 数据收集
# =============================================================================
# 基本信息 / 系统版本：DMI、/etc/os-release、uname；主机名与采集时间放这里
collect_os_info() {
    log_info "正在收集系统信息..."
    local os_name="" os_hostname="" os_arch="" os_kernel=""
    os_hostname=$(hostname 2>/dev/null)
    [ -z "$os_hostname" ] && os_hostname="未知"
    os_arch=$(uname -m 2>/dev/null)
    [ -z "$os_arch" ] && os_arch="未知"
    os_kernel=$(uname -r 2>/dev/null)
    [ -z "$os_kernel" ] && os_kernel="未知"

    if [ -f /etc/os-release ]; then
        os_name=$(grep -E '^PRETTY_NAME=' /etc/os-release 2>/dev/null | cut -d'"' -f2)
        [ -z "$os_name" ] && os_name=$(grep -E '^PRETTY_NAME=' /etc/os-release 2>/dev/null | cut -d"'" -f2)
    fi
    [ -z "$os_name" ] && [ -f /etc/kylin-release ]  && os_name="$(cat /etc/kylin-release 2>/dev/null)"
    [ -z "$os_name" ] && [ -f /etc/centos-release ] && os_name="$(cat /etc/centos-release 2>/dev/null)"
    [ -z "$os_name" ] && [ -f /etc/redhat-release ]  && os_name="$(cat /etc/redhat-release 2>/dev/null)"
    [ -z "$os_name" ] && [ -f /etc/debian_version ]  && os_name="Debian $(cat /etc/debian_version 2>/dev/null)"
    [ -z "$os_name" ] && [ -f /etc/lsb-release ]     && os_name="$(grep '^DISTRIB_DESCRIPTION=' /etc/lsb-release 2>/dev/null | cut -d'"' -f2)"
    [ -z "$os_name" ] && os_name="未知"

    local now; now=$(date '+%Y-%m-%d %H:%M:%S')
    [ -z "$DEVICE_SN" ] && resolve_device_sn

    add_section "一、基本信息与系统版本"
    add_row "主机名" "$os_hostname"
    add_row "采集时间" "$now"
    case "$DEVICE_SN_SRC" in
        "整机 DMI")   add_row "设备序列号" "$DEVICE_SN" ;;
        "主机名")     add_row "设备序列号（取主机名）" "$DEVICE_SN" ;;
        *)            add_row "设备序列号（取硬盘 SN）" "$DEVICE_SN" ;;
    esac
    add_blank

    # 原「二、系统版本信息」并入第一节，标题随之改为「一、基本信息与系统版本」，
    # 让名字覆盖实际内容。保留这里的空行分隔
    # 语义（基本身份三行 / 系统版本行组），两组的行一行不删，只是不再另起章节号。
    add_row "操作系统" "$os_name"
    add_row "系统架构" "$os_arch"
    add_row "内核版本" "$os_kernel"

    if [ -f /etc/.kyinfo ]; then
        local kv km
        kv=$(grep '^version=' /etc/.kyinfo 2>/dev/null | cut -d'=' -f2)
        km=$(grep '^milestone=' /etc/.kyinfo 2>/dev/null | cut -d'=' -f2)
        [ -n "$kv" ] && add_row "版本标识" "$kv"
        [ -n "$km" ] && add_row "系统版本" "$km"
    fi

    if [ "$TOOL_DMIDECODE" -eq 1 ]; then
        # 整段 DMI 字符串统一清洗：国产 BIOS 不只把 BIOS 版本填成
        # "<BAD INDEX>"，制造商/产品名/主板也可能填 "To be filled by O.E.M."
        # 或全 0 占位。与内存段共用 mem_clean，避免只修 BIOS 三行留下漏网。
        # 注意 mem_clean 是「参数式」函数（mem_clean "$v"），不是过滤器：
        # 写成 `dmidecode | mem_clean` 时 $1 为空，会把 PHYTIUM LTD 这类
        # 有效值也一并吞成「—」。必须用命令替换把值当参数传进去。
        local sm sp
        sm=$(mem_clean "$(dmidecode -s system-manufacturer 2>/dev/null | head -1 | trim)")
        sp=$(mem_clean "$(dmidecode -s system-product-name 2>/dev/null | head -1 | trim)")
        [ -n "$sm" ] && add_row "系统制造商" "$sm"
        [ -n "$sp" ] && add_row "产品名称" "$sp"

        local bios_vendor bios_ver bios_date
        # 飞腾/国产 BIOS 常回 "<BAD INDEX>" 占位串；显示成「—」而不是
        # 把 DMI 索引错误当成真实版本写进资产台账
        bios_vendor=$(mem_clean "$(dmidecode -s bios-vendor 2>/dev/null | head -1 | trim)")
        bios_ver=$(mem_clean "$(dmidecode -s bios-version 2>/dev/null | head -1 | trim)")
        bios_date=$(mem_clean "$(dmidecode -s bios-release-date 2>/dev/null | head -1 | trim)")
        [ -n "$bios_vendor" ] && add_row "BIOS 厂商" "$bios_vendor"
        [ -n "$bios_ver" ]    && add_row "BIOS 版本" "$bios_ver"
        [ -n "$bios_date" ]   && add_row "BIOS 日期" "$bios_date"

        local board_mfr board_name
        board_mfr=$(mem_clean "$(dmidecode -s baseboard-manufacturer 2>/dev/null | head -1 | trim)")
        board_name=$(mem_clean "$(dmidecode -s baseboard-product-name 2>/dev/null | head -1 | trim)")
        [ -n "$board_mfr" ]  && add_row "主板厂商" "$board_mfr"
        [ -n "$board_name" ] && add_row "主板型号" "$board_name"
    fi

    # v5.24.8：dmidecode 缺失或 DMI 表只有占位值（如加固/精简系统只写了
    # Type 0）时，从内核 sysfs 的 /sys/class/dmi/id/ 补主板 / BIOS。这些是
    # 内核从固件读到的原文，与 dmidecode 同源；mem_clean 继续过滤 Default
    # string / 00000000 等占位。仅在上面没写出对应行时补，避免重复。
    local dmi_had_board=0
    [ "$TOOL_DMIDECODE" -eq 1 ] && dmi_had_board=1
    if [ -d /sys/class/dmi/id ]; then
        local s_board_vendor s_board_name s_board_ver s_bios_vendor s_bios_ver s_bios_date
        s_board_vendor=$(mem_clean "$(cat /sys/class/dmi/id/board_vendor 2>/dev/null | trim)")
        s_board_name=$(mem_clean   "$(cat /sys/class/dmi/id/board_name 2>/dev/null | trim)")
        s_board_ver=$(mem_clean    "$(cat /sys/class/dmi/id/board_version 2>/dev/null | trim)")
        s_bios_vendor=$(mem_clean  "$(cat /sys/class/dmi/id/bios_vendor 2>/dev/null | trim)")
        s_bios_ver=$(mem_clean     "$(cat /sys/class/dmi/id/bios_version 2>/dev/null | trim)")
        s_bios_date=$(mem_clean    "$(cat /sys/class/dmi/id/bios_date 2>/dev/null | trim)")
        # 没走 dmidecode 分支时才补，避免同一项写两行
        if [ "$dmi_had_board" -eq 0 ]; then
            [ -n "$s_board_vendor" ] && add_row "主板厂商" "$s_board_vendor"
            [ -n "$s_board_name" ]   && add_row "主板型号" "$s_board_name"
            [ -n "$s_board_ver" ]    && add_row "主板版本" "$s_board_ver"
            [ -n "$s_bios_vendor" ]  && add_row "BIOS 厂商" "$s_bios_vendor"
            [ -n "$s_bios_ver" ]     && add_row "BIOS 版本" "$s_bios_ver"
            [ -n "$s_bios_date" ]    && add_row "BIOS 日期" "$s_bios_date"
        fi
    fi

    # v5.24.8：时区与 NTP 同步状态（/etc/localtime 符号链接 + timedatectl；
    # 精简系统无 timedatectl 时只写时区）。原文回显，不推断。
    local tz="" ntp=""
    if [ -L /etc/localtime ]; then
        tz=$(readlink /etc/localtime 2>/dev/null | sed 's#.*/zoneinfo/##')
    elif [ -r /etc/timezone ]; then
        tz=$(cat /etc/timezone 2>/dev/null | trim)
    fi
    [ -z "$tz" ] && tz="未提供"
    add_row "时区" "$tz"
    if command -v timedatectl &>/dev/null; then
        local td_sync td_ntp
        td_ntp=$(timedatectl 2>/dev/null | sed -n 's/^[[:space:]]*NTP service:[[:space:]]*//p' | trim)
        td_sync=$(timedatectl 2>/dev/null | sed -n 's/^[[:space:]]*System clock synchronized:[[:space:]]*//p' | trim)
        [ -n "$td_ntp" ] && [ -n "$td_sync" ] && add_row "时间同步" "NTP ${td_ntp} / 系统时钟同步 ${td_sync}"
    fi
}

# 从 "Key: value" 文本里取值（行首匹配、忽略大小写），供 lscpu / smartctl -i 复用
kv_get() {
    # 用括号把调用方传入的交替式包起来，保证 ^[[:space:]]* 作用于整个模式；
    # 否则 "A|B" 会被解析成 "^...A" 或 "任意位置 B"，匹配到无关行。
    echo "$1" | grep -iE "^[[:space:]]*(${2})[[:space:]]*:" \
        | head -1 | cut -d: -f2- | trim
}

# 解析 dmidecode -t processor：按 Handle 分块，只保留已插 CPU 的插槽。
# 输出 TSV：插槽 | 厂商 | 型号/版本 | 核心数 | 线程数 | 最大频率
parse_dmi_cpu_sockets() {
    echo "$1" | awk '
    function sock_ok(s) {
        # 国产 BIOS 有时把 Socket Designation 填成 CPU 型号（如 "Phytium D2000/8 E8C"），
        # 不像插槽名就统一编号，避免第一列出现型号、双路机器两行同名。
        return (tolower(s) ~ /(cpu|socket|proc|^s[0-9]|^p[0-9]|^u[0-9])/)
    }
    function flush() {
        if (sock != "" && blk !~ /Status:.*[Uu]npopulated/ && blk !~ /Status:.*Empty/ && blk !~ /No Module Installed/) {
            if (!sock_ok(sock)) sock = "CPU" idx
            printf "%s\t%s\t%s\t%s\t%s\t%s\n", sock, mfr, ver, core, thr, spd
            idx++
        }
    }
    BEGIN { idx=0 }
    /^Handle .*DMI type 4/ { flush(); blk=""; sock=""; mfr=""; ver=""; core=""; thr=""; spd=""; next }
    {
        line=$0; blk = blk "\n" line
        k=line; sub(/^[[:space:]]*/,"",k); sub(/:.*$/,"",k)
        v=line; sub(/^[^:]*:[[:space:]]*/,"",v)
        if      (k=="Socket Designation") sock=v
        else if (k=="Manufacturer")       mfr=v
        else if (k=="Version")            ver=v
        else if (k=="Core Count")         core=v
        else if (k=="Thread Count")       thr=v
        else if (k=="Max Speed")          spd=v
    }
    END { flush() }
    ' | grep -v '^[[:space:]]*$'
}

# CPU：lscpu Socket(s) + dmidecode type 4 + /proc/cpuinfo 三源交叉判路数；
# ARM 上 physical id 常恒为 0，不拿它做差异报警；末尾附每颗插槽明细
collect_cpu_info() {
    log_info "正在收集 CPU 信息..."
    add_section "二、CPU 信息"

    local out=""; [ "$TOOL_LSCPU" -eq 1 ] && out=$(LC_ALL=C lscpu 2>/dev/null)
    local model arch mhz numa sockets cores_per threads_per cpus
    # ARM64 的 lscpu 同时有 "Model: 3"(CPU variant 编号) 和 "Model name: xxx"，
    # 且 Model 常排在前面。必须分步取，绝不能把两者放进同一个交替式里。
    model=$(kv_get "$out" 'Model name')
    [ -z "$model" ] && model=$(kv_get "$out" 'Model')
    # 部分国产 BIOS 把 lscpu 的 Model name 写成 "Phytium,D2000/8 E8C"，
    # 与 DMI 的 "Phytium D2000/8 E8C" 不一致，统一成空格
    model=$(echo "$model" | tr ',' ' ' | tr -s ' ' | trim)
    arch=$(kv_get "$out" 'Architecture')
    mhz=$(kv_get "$out" 'CPU max MHz')
    numa=$(kv_get "$out" 'NUMA node\(s\)')
    sockets=$(kv_get "$out" 'Socket\(s\)')
    cores_per=$(kv_get "$out" 'Core\(s\) per socket')
    threads_per=$(kv_get "$out" 'Thread\(s\) per core')
    cpus=$(kv_get "$out" 'CPU\(s\)')

    # 无 lscpu（CentOS 6 老机）或从 ARM 定制内核拿不到时，退回 /proc/cpuinfo
    if [ -z "$model" ]; then
        model=$(grep -m1 -iE '^(model name|Hardware|Processor)' /proc/cpuinfo 2>/dev/null \
                | cut -d: -f2- | trim)
    fi
    [ -z "$model" ] && model="未知"
    [ -z "$arch" ]  && arch=$(uname -m 2>/dev/null)
    [ -z "$cpus" ]  && cpus=$(grep -c '^processor' /proc/cpuinfo 2>/dev/null)
    [ -z "$cpus" ]  && cpus="未知"

    # ---- 多路（双 CPU）判定：三源交叉 ----
    local dmi_rows="" dmi_socks=0 phys_ids=0 sock_src=""
    if [ "$TOOL_DMIDECODE" -eq 1 ]; then
        dmi_rows=$(parse_dmi_cpu_sockets "$(dmidecode -t processor 2>/dev/null)")
        [ -n "$dmi_rows" ] && dmi_socks=$(echo "$dmi_rows" | wc -l | trim)
    fi
    if grep -q '^physical id' /proc/cpuinfo 2>/dev/null; then
        phys_ids=$(grep '^physical id' /proc/cpuinfo 2>/dev/null \
                   | awk '{print $NF}' | sort -u | wc -l | trim)
    fi
    if [[ "$sockets" =~ ^[0-9]+$ ]] && [ "$sockets" -gt 0 ]; then
        sock_src="lscpu Socket(s)"
    elif [ "$dmi_socks" -gt 0 ]; then
        sockets="$dmi_socks"; sock_src="dmidecode 已插 CPU 插槽数"
    elif [ "$phys_ids" -gt 0 ]; then
        sockets="$phys_ids"; sock_src="/proc/cpuinfo physical id 去重"
    else
        sockets=1; sock_src="未读到路数信息，按单路处理"
    fi

    local sock_desc="$sockets"
    case "$sockets" in
        1) sock_desc="1（单路）" ;;
        2) sock_desc="2（双路 / 双 CPU）" ;;
        4) sock_desc="4（四路）" ;;
        8) sock_desc="8（八路）" ;;
        *) [ "$sockets" -gt 2 ] && sock_desc="${sockets}（多路 / ${sockets} 颗 CPU）" ;;
    esac

    add_row "型号" "$model"
    # 「架构」已在「一、基本信息与系统版本」给出，这里不再重复
    add_row "CPU 路数（物理颗数）" "$sock_desc"
    [ -n "$cores_per" ]  && add_row "每路物理核心数" "$cores_per"
    if [[ "$sockets" =~ ^[0-9]+$ ]] && [[ "$cores_per" =~ ^[0-9]+$ ]]; then
        add_row "物理核心总数" "$((sockets * cores_per)) 核（${sockets} 路 × ${cores_per} 核）"
    fi
    [ -n "$threads_per" ] && add_row "每核线程数" "$threads_per"
    add_row "总逻辑核心数" "$cpus"
    if [ -n "$threads_per" ] && [ "$threads_per" -gt 1 ] 2>/dev/null; then
        add_row "并行技术" "超线程 / SMT 已启用（每核 ${threads_per} 线程）"
    else
        add_row "并行技术" "每核 1 线程（未启用超线程 / SMT）"
    fi
    [ -n "$numa" ] && add_row "NUMA 节点数" "$numa"
    [ -n "$mhz" ]  && add_row "主频（最大）" "${mhz} MHz" || add_row "主频（最大）" "未知"

    # 交叉核对：三源不一致时明确提示，避免双路被误报成单路。
    # /proc/cpuinfo 的 physical id 只有 x86 可靠，ARM 上常恒为 0，不参与差异判断。
    local x86=0 xcheck=""
    case "${arch:-}" in x86_64|i686|i386|i586|amd64) x86=1 ;; esac
    [ "$dmi_socks" -gt 0 ] && [ "$dmi_socks" -ne "$sockets" ] && xcheck="${xcheck}dmidecode=${dmi_socks} "
    [ "$x86" -eq 1 ] && [ "$phys_ids" -gt 0 ] && [ "$phys_ids" -ne "$sockets" ] \
        && xcheck="${xcheck}physical_id=${phys_ids} "
    if [ -n "$xcheck" ]; then
        local xnote="依据 ${sock_src}=${sockets}；其他来源不一致：${xcheck}"
        xnote="${xnote}（ARM 平台常无 physical id，属正常；若确为双路请核对 BIOS）"
        add_row "路数交叉核对" "$xnote"
    else
        local phys_note=""
        [ "$x86" -eq 1 ] && [ "$phys_ids" -gt 0 ] && phys_note="；physical id 去重 ${phys_ids}"
        # 只有 dmidecode 真跑了才提"dmidecode 有效插槽"；否则 TOOL_DMIDECODE=0
        # 时 dmi_socks 被初始化成 0，会出现"有效插槽 0"这种误导行（非 root
        # 虚拟机 ARM 平台实测复现）。
        local dmi_note=""
        # dmi_socks=0 时 "0" 仍是非空字符串，单靠 ${var:+...} 会照样展开，
        # 所以必须先显式判断 >0（与 L1771 的写法保持一致）。
        if [ "$TOOL_DMIDECODE" -eq 1 ] && [ "$dmi_socks" -gt 0 ]; then
            dmi_note="；dmidecode 有效插槽 ${dmi_socks}"
        fi
        add_row "路数判定依据" "${sock_src}${dmi_note}${phys_note}"
    fi

    # 每颗 CPU 明细：单路时型号/核心/线程/频率与上方汇总完全重复，省略；
    # 双路/多路才展开，便于确认两颗 CPU 是否同型号。
    if [ "$sockets" -gt 1 ] && [ -n "$dmi_rows" ]; then
        add_hdrN "CPU 插槽" "厂商" "型号 / 版本" "核心数" "线程数" "最大频率"
        local IFS_BAK="$IFS"
        while IFS=$'\t' read -r sl mf vr co th sp; do
            [ -z "$sl" ] && continue
            add_rowN "$sl" "${mf:-未知}" "${vr:-未知}" "${co:-未知}" "${th:-未知}" "${sp:-未知}"
        done <<< "$dmi_rows"
        IFS="$IFS_BAK"
    fi
}

# 内存厂商：只读 dmidecode -t memory 的 Manufacturer 原文，不做任何推断。
#
# 旧版内存品牌推断函数有一张「模组型号前缀 → 中文品牌」规则表（KVR→金士顿、
# M39→三星、JEDEC 厂商码映射…），与硬盘品牌规则表是同一类猜测。按
# 「只显示真实读出的信息、不编造」原则，v5.22.0 起整表删除：
#   DMI 报什么就写什么（含 0x802C 这类厂商码，保持原样不翻译）；
#   没填 / 占位值（mem_clean 已归一为「—」）就写「未提供（BIOS 未填）」。
# 型号前缀、JEDEC 码、中文品牌名一律不猜；以内存条物理标签为准。
mem_manu_raw() {
    local m="$1"
    case "$m" in
        ""|"—"|"-") echo "未提供（BIOS 未填）" ;;
        *)           echo "$m" ;;
    esac
}

# 国产 BIOS 常把 SMBIOS 字段填成占位垃圾，直接进报表很难看，统一归一成 —
mem_clean() {
    local v="$1"
    # 兼容管道式误用：无参数且 stdin 非终端时从管道取值。
    # 正常调用一律是 mem_clean "$v"，这里只是防再写错。
    [ "$#" -eq 0 ] && [ ! -t 0 ] && v=$(cat)
    case "$v" in
        ""|"-"|"Unknown"|"unknown"|"UNKNOWN"|"Not Specified"|"Not Set"|\
        "<BAD INDEX>"|"<BAD INDEX"|"BAD INDEX"|"N/A"|"None"|"none"|\
        "0x0000"|"0x00000000"|"To be filled by O.E.M."|"Default string")
            echo "—"; return ;;
    esac
    case "$v" in
        *[!0Ff]*) echo "$v" ;;      # 含非 0/F 字符 → 正常值
        *) echo "—" ;;              # 00000000 / FFFFFFFF → 占位
    esac
}

# 内存：dmidecode -t memory；厂商只读 DMI Manufacturer 原文、不按型号前缀推断；
# 同规格多条合并成一行标数量，坏值(<BAD INDEX>/00000000)归一为 —
# 产出 dmidecode -t memory 风格的文本，供 collect_memory_info 的循环复用。
# 优先用真正的 dmidecode；缺失时（精简系统常见）直接读内核导出的
# /sys/firmware/dmi/tables/DMI 原始表，用自带 python3 解析 SMBIOS Type 17。
# 关键事实：dmidecode 只是「解析器」，SMBIOS 表本身仍在 sysfs 里，内核
# root 可读；没有 dmidecode ≠ 没有内存条信息。旧版在此直接写「0 条」是漏采。
# 输出字段逐字对应 dmidecode：Locator / Manufacturer / Part Number /
# Serial Number / Size / Type / Speed / Configured Memory Speed / Rank，
# 不推断品牌、不翻译厂商码，读不到留空（由现有 mem_clean 归一）。
dmi_memory_dump() {
    if [ "$TOOL_DMIDECODE" -eq 1 ]; then
        dmidecode -t memory 2>/dev/null
        return
    fi
    [ ! -r /sys/firmware/dmi/tables/DMI ] && return 0
    local py=""
    for py in python3 python; do
        command -v "$py" &>/dev/null && break
        py=""
    done
    [ -z "$py" ] && return 0
    "$py" - <<'PYEOF' 2>/dev/null
import struct, sys
try:
    d = open('/sys/firmware/dmi/tables/DMI','rb').read()
except Exception:
    sys.exit(0)

def strings_at(pos):
    out=[]; i=pos
    while i < len(d):
        if d[i] == 0:
            return out
        j=i
        while j < len(d) and d[j] != 0:
            j += 1
        out.append(d[i:j].decode('latin-1','replace'))
        i=j+1
    return out

def sval(rec, st, off):
    k=rec[off]
    return st[k-1] if k and 1 <= k <= len(st) else ''

form_map={1:'Other',2:'SIP',3:'Chip',4:'DIP',5:'ZIP',6:'SOJ',7:'SIMM',8:'DIMM',
 9:'TSOP',10:'PGA',11:'RIMM',12:'SODIMM',13:'SRIMM',14:'SMD',15:'SSMP',16:'QFP',
 17:'TQFP',18:'SOIC',19:'LCC',20:'PLCC',21:'BGA',22:'FPBGA',23:'LGA'}
type_map={1:'Other',2:'DRAM',3:'DRAM (Sync)',4:'Cache DRAM',5:'EDO',6:'EDO Sync',
 7:'RAMBUS',8:'SDRAM',9:'SRAM',10:'RAM',11:'ROM',12:'FLASH',13:'EEPROM',14:'FEPROM',
 15:'EPROM',16:'CDRAM',17:'3DRAM',18:'SDRAM (Sync)',19:'SGRAM',20:'RDRAM',21:'DDR',
 22:'DDR2',23:'DDR2 FB-DIMM',24:'DDR3',25:'FBD2',26:'DDR4',27:'LPDDR',28:'LPDDR2',
 29:'LPDDR3',30:'LPDDR4',31:'Logical Non-Volatile Device',32:'HBM',33:'HBM2',
 34:'DDR5',35:'LPDDR5',36:'HBM3',37:'MRDIMM'}

i=0
while i+4 <= len(d):
    t=d[i]; ln=d[i+1]
    if ln < 4: break
    fe=i+ln
    j=fe
    while j+1 < len(d) and not (d[j]==0 and d[j+1]==0):
        j += 1
    ni=j+2
    if t == 17 and ln >= 0x1B:
        rec=d[i:fe]; st=strings_at(fe)
        size=struct.unpack_from('<H',rec,0x0C)[0]
        ext=struct.unpack_from('<I',rec,0x1C)[0] if ln >= 0x20 else 0
        speed=struct.unpack_from('<H',rec,0x15)[0]
        conf=struct.unpack_from('<H',rec,0x20)[0] if ln >= 0x22 else 0
        # 与 dmidecode 的 Size 行格式对齐，便于现有循环直接判定「No Module Installed」
        if size == 0:
            sz='No Module Installed'
        elif size == 0xFFFF:
            sz=('%d MB' % ext) if ext else 'Unknown'
        elif size & 0x8000:
            sz='%d KB' % (size & 0x7FFF)
        else:
            sz='%d MB' % size
        mtype=rec[0x12]; form=rec[0x0E]
        print('\tMemory Device')
        print('\t\tLocator: %s' % sval(rec,st,0x10))
        print('\t\tBank Locator: %s' % sval(rec,st,0x11))
        print('\t\tManufacturer: %s' % sval(rec,st,0x17))
        print('\t\tPart Number: %s' % sval(rec,st,0x1A))
        print('\t\tSerial Number: %s' % sval(rec,st,0x18))
        print('\t\tSize: %s' % sz)
        print('\t\tType: %s' % type_map.get(mtype,'Unknown'))
        print('\t\tForm Factor: %s' % form_map.get(form,'Unknown'))
        print('\t\tSpeed: %s' % ('%d MT/s' % speed if speed else 'Unknown'))
        print('\t\tConfigured Memory Speed: %s' % ('%d MT/s' % conf if conf else 'Unknown'))
    i=ni
PYEOF
}

# v5.26.0：从 DMI Type 原文归一出 DDR 代数，只做字符串归一、不按速率/容量猜。
# 输入 Type 文本（如 DDR4 / LPDDR4 / DDR5），输出 DDR3/DDR4/DDR5 等代数标签。
ddr_generation() {
    local t="$1"
    case "$t" in
        *LPDDR5*)  echo "LPDDR5" ;;
        *LPDDR4*)  echo "LPDDR4" ;;
        *LPDDR3*)  echo "LPDDR3" ;;
        *LPDDR2*)  echo "LPDDR2" ;;
        *LPDDR*)   echo "LPDDR" ;;
        *DDR5*)    echo "DDR5" ;;
        *DDR4*)    echo "DDR4" ;;
        *DDR3*)    echo "DDR3" ;;
        *DDR2*)    echo "DDR2" ;;
        *DDR*)     echo "DDR" ;;
        *)         echo "" ;;
    esac
}

collect_memory_info() {
    log_info "正在收集内存信息..."
    add_section "三、内存信息"

    if [ "$TOOL_FREE" -eq 1 ]; then
        # LC_ALL=C 已挡住标签被 gettext 翻译（Mem:→内存：）；
        # free -h 要求 procps-ng ≥3.3，老系统 -h 直接报错，依次回退 -k 与 /proc/meminfo
        local tm; tm=$(LC_ALL=C free -h 2>/dev/null | awk '/^Mem:/{print $2; exit}')
        if [ -z "$tm" ]; then
            local kb; kb=$(LC_ALL=C free -k 2>/dev/null | awk '/^Mem:/{print $2; exit}')
            [ -z "$kb" ] && kb=$(awk '/^MemTotal:/{print $2}' /proc/meminfo 2>/dev/null)
            [ -n "$kb" ] && [ "$kb" -gt 0 ] 2>/dev/null && tm="$((kb / 1024 / 1024))G"
        fi
        add_row "总内存大小" "${tm:-未知}"
    else
        local mkb; mkb=$(grep 'MemTotal' /proc/meminfo 2>/dev/null | awk '{print $2}')
        [ -n "$mkb" ] && add_row "总内存大小" "$((mkb / 1024 / 1024))G" || add_row "总内存大小" "未知"
    fi

    local dimm_count=0
    local -a dloc=() dbrand=() dsize=() dtype=() dspeed=() dpart=() dsn=() drank=() dkey=()
    # v5.24.9：dmidecode 缺失不再直接放弃。内核把 SMBIOS 表导出到 sysfs，
    # root 可读；有表就能解析出内存条明细，dmidecode 只是解析器之一。
    local _dmi_src=0
    [ "$TOOL_DMIDECODE" -eq 1 ] && _dmi_src=1
    [ "$_dmi_src" -eq 0 ] && [ -r /sys/firmware/dmi/tables/DMI ] && _dmi_src=1
    if [ "$_dmi_src" -eq 1 ]; then
        # 末尾补一个假的 "Memory Device" 头，让循环统一冲刷最后一根内存
        local slots; slots=$(dmi_memory_dump; printf '\nMemory Device\n')
        if [ -n "$slots" ]; then
            local in_slot=0 loc="" manu="" part="" sn="" size="" type="" speed="" conf="" rank=""
            while IFS= read -r line; do
                if echo "$line" | grep -q 'Memory Device$'; then
                    if [ "$in_slot" -eq 1 ] && [ -n "$size" ] \
                       && [ "$size" != "No Module Installed" ] && [ "$size" != "Unknown" ]; then
                        local idx=$(( ${#dloc[@]} + 1 ))
                        # 清洗占位垃圾（<BAD INDEX> / 00000000 / Unknown …）
                        local cmanu cpart csn crank ctype cspeed cconf
                        cmanu=$(mem_clean "$manu"); cpart=$(mem_clean "$part")
                        csn=$(mem_clean "$sn");     crank=$(mem_clean "$rank")
                        ctype=$(mem_clean "$type"); cspeed=$(mem_clean "$speed")
                        cconf=$(mem_clean "$conf")
                        dloc+=("${loc:-插槽${idx}}")
                        dbrand+=("$(mem_manu_raw "$cmanu")")
                        # Speed=Unknown 而 Configured Memory Speed 有效时直接用后者，
                        # 别显示成 "Unknown / 配置 2133 MT/s"
                        local sp="$cspeed"
                        if [ "$cspeed" = "—" ] && [ "$cconf" != "—" ]; then
                            sp="$cconf"
                        elif [ "$cspeed" != "—" ] && [ "$cconf" != "—" ] && [ "$cconf" != "$cspeed" ]; then
                            sp="${cspeed} / 配置 ${cconf}"
                        fi
                        dsize+=("$size"); dtype+=("$ctype"); dspeed+=("$sp")
                        dpart+=("$cpart"); dsn+=("$csn"); drank+=("$crank")
                        # SN 不参与去重：同规格多条合并成一行，SN 全部列出
                        dkey+=("${loc}|${cmanu}|${cpart}|${size}|${ctype}|${cspeed}|${crank}")
                    fi
                    in_slot=1; loc=""; manu=""; part=""; sn=""; size=""
                    type=""; speed=""; conf=""; rank=""
                    continue
                fi
                [ "$in_slot" -eq 0 ] && continue
                local k; k=$(echo "$line" | sed 's/^[[:space:]]*//' | cut -d':' -f1 | trim)
                local v; v=$(echo "$line" | sed 's/^[[:space:]]*//' | cut -d':' -f2- | trim)
                case "$k" in
                    Locator)                   loc="$v" ;;
                    Manufacturer)              manu="$v" ;;
                    "Part Number")             part="$v" ;;
                    "Serial Number")           sn="$v" ;;
                    Size)                      size="$v" ;;
                    Type)                      type="$v" ;;
                    Speed)                     speed="$v" ;;
                    "Configured Memory Speed") conf="$v" ;;
                    Rank)                      rank="$v" ;;
                esac
            done <<< "$slots"
        fi
    fi

    dimm_count=${#dloc[@]}
    add_row "内存条数量" "$dimm_count"
    if [ "$dimm_count" -gt 0 ]; then
        # 内存 SN 独立汇总行：明细表第 6 列是「模组型号 / SN / Rank」三合一，
        # 同规格合并行又用逗号拼接，资产盘点不方便直接复制。这里按插槽逐条
        # 列出有效 SN，不改变 6 列紧凑表格结构；BIOS 全填 00000000 时给明确
        # 说明，避免被误读成「脚本没采」。
        local mem_sn_list="" mem_sn_ok=0 mi
        for mi in "${!dloc[@]}"; do
            [ "${dsn[$mi]}" = "—" ] && continue
            mem_sn_ok=$((mem_sn_ok + 1))
            mem_sn_list="${mem_sn_list}${mem_sn_list:+; }${dloc[$mi]}=${dsn[$mi]}"
        done
        if [ "$mem_sn_ok" -gt 0 ]; then
            add_row "内存条序列号 (SN)" "${mem_sn_list}（${mem_sn_ok}/${dimm_count} 条有效，DMI 原文）"
        else
            add_row "内存条序列号 (SN)" "—（BIOS/SMBIOS 未提供模组 SN，以内存条标签为准）"
        fi
        local brands; brands=$(printf '%s\n' "${dbrand[@]}" | sort -u | grep -v '^$' \
                              | tr '\n' ',' | sed 's/,$//; s/,/, /g' | trim)
        local types;  types=$(printf '%s\n' "${dtype[@]}" | sort -u | grep -v '^$' \
                             | tr '\n' ',' | sed 's/,$//; s/,/, /g' | trim)
        local total_mb=0 n
        for n in "${dsize[@]}"; do
            # dmidecode 3.x 输出带单位（"16 GB"），2.x 老版本为 "8192 MB"；
            # 不换算单位会把 GB 当 MB，合计偏小 1024 倍
            local num unit
            num=$(echo "$n" | grep -oE '^[0-9]+' | head -1)
            [ -z "$num" ] && continue
            # 同上：BIOS 偶有 "08 GB" 之类零填充，直接进 $((...)) 会被当八进制
            num=$((10#$num))
            unit=$(echo "$n" | grep -oE '[KkMmGgTt][Bb]' | head -1 | tr '[:lower:]' '[:upper:]')
            case "$unit" in
                KB) total_mb=$((total_mb + (num + 1023) / 1024)) ;;
                GB) total_mb=$((total_mb + num * 1024)) ;;
                TB) total_mb=$((total_mb + num * 1024 * 1024)) ;;
                *)  total_mb=$((total_mb + num)) ;;  # MB 或无单位按 MB
            esac
        done
        add_row "内存厂商（DMI 原文）" "${brands:-未提供（BIOS 未填）}"
        printf '%s\n' "${dbrand[@]}" | grep -q '未提供' \
            && add_row "厂商说明" "BIOS/SMBIOS 未填 Manufacturer，按原文直出为「未提供」；不按型号推断，以内存条标签为准"
        # v5.26.1：DDR 代数并入「内存类型」一行，不再单独重复列出。
        # 同一 DMI Type 既决定「类型」也决定「代数」，只归一展示一次，不按速率/容量猜测。
        local gens="" t g dup
        for t in "${dtype[@]}"; do
            g=$(ddr_generation "$t")
            [ -z "$g" ] && continue
            dup=0
            local ge; for ge in $gens; do [ "$ge" = "$g" ] && dup=1; done
            [ "$dup" -eq 0 ] && gens="${gens}${gens:+, }${g}"
        done
        local memtype="${gens:-${types:-未知}}"
        [ -n "$gens" ] && memtype="${memtype}（DDR 代数按 SMBIOS Type 原文归一，未从速率/容量推断）"
        add_row "内存类型 / DDR 代数" "$memtype"
        [ "$total_mb" -gt 0 ] && add_row "插槽容量合计" "$((total_mb / 1024)) GiB（按 DMI 累加 ${total_mb} MB）"

        # 完全相同的内存条折叠成一行标「数量」，不再出现两行一模一样的内容
        local -a oloc=() obrand=() osize=() otype=() ospeed=() opart=() osn=() orank=() ocnt=() okey=()
        local i j k=-1
        for i in "${!dloc[@]}"; do
            k=-1
            for j in "${!oloc[@]}"; do
                [ "${dkey[$i]}" = "${okey[$j]}" ] && { k=$j; break; }
            done
            if [ "$k" -ge 0 ]; then
                ocnt[$k]=$(( ${ocnt[$k]} + 1 ))
                # 只追加有效 SN；BIOS 全填 00000000 时不出现 "SN —, —"
                if [ "${dsn[$i]}" != "—" ]; then
                    if [ -z "${osn[$k]}" ] || [ "${osn[$k]}" = "—" ]; then
                        osn[$k]="${dsn[$i]}"
                    else
                        osn[$k]="${osn[$k]}, ${dsn[$i]}"
                    fi
                fi
            else
                oloc+=("${dloc[$i]}");   obrand+=("${dbrand[$i]}")
                osize+=("${dsize[$i]}"); otype+=("${dtype[$i]}")
                ospeed+=("${dspeed[$i]}"); opart+=("${dpart[$i]}")
                osn+=("${dsn[$i]}");     orank+=("${drank[$i]}")
                okey+=("${dkey[$i]}");   ocnt+=(1)
            fi
        done
        add_hdrN "插槽" "数量" "厂商（DMI 原文）" "容量" "类型 / 速率" "模组型号 / SN / Rank"
        for j in "${!oloc[@]}"; do
            local label="${oloc[$j]}" dup=0
            for i in "${!oloc[@]}"; do
                [ "$i" -ne "$j" ] && [ "${oloc[$i]}" = "${oloc[$j]}" ] && dup=$((dup + 1))
            done
            [ "$dup" -gt 0 ] && label="${label} (#$((j + 1)))"
            add_rowN "$label" "${ocnt[$j]}" "${obrand[$j]}" "${osize[$j]}" \
                     "${otype[$j]} / ${ospeed[$j]}" \
                     "${opart[$j]} / SN ${osn[$j]} / Rank ${orank[$j]}"
        done
    else
        # v5.24.9：区分两种真实原因，不再笼统甩锅「虚拟机/非root/ARM」
        if [ -r /sys/firmware/dmi/tables/DMI ]; then
            add_row "内存插槽明细" "SMBIOS 表可读，但未报告已安装的内存条（Type 17 记录为空或 size=0，以物理标签为准）"
        else
            add_row "内存插槽明细" "无可用 SMBIOS 数据源（dmidecode 未安装且 sysfs 表不可读；非 root / 部分 ARM 平台如此），无法读取内存条明细"
        fi
    fi
}

# =============================================================================
# 硬盘厂商 / 系列：只显示设备自己报出来的英文原文，不做任何品牌推断。
#
# 旧版有一张「型号前缀 → 中文品牌」的规则表（ST*→希捷、HUA*→日立…），
# 遇到国产盘 / OEM 盘就会张冠李戴：例如标签上写着「华电通信 HUADIAN
# COMMUNICATION」、型号 DGD67T1S3C2Z 的 SATA SSD，规则表既可能把它判成
# 日立，也可能谁都不命中显示「未识别」。品牌是资产台账字段，猜错的危害
# 比留空更大，所以整张规则表已删除。
#
# 现在只取两处设备/工具原文：smartctl -i 的 Model Family / Vendor，
# 以及 sysfs 的 device/vendor（排除 ATA 这类传输层标识）。取不到就写「—」
# 并注明来源，用户以盘体标签为准。型号列本来就是 lsblk MODEL / smartctl
# Device Model 的原文，不再额外加工、不去前缀、不翻译成中文。
# 输出三段（| 分隔）：厂商原文 | 系列原文 | 来源。设备原文里的 | 统一换成 /。
# =============================================================================
get_disk_ident() {
    # $2 = lsblk MODEL，保留与旧 get_disk_brand 一致的调用签名，但不再用它
    # 做任何规则推断（型号原文由「型号 / 类型 / 接口」列直接显示）。
    local dev="/dev/${1}" sysv="$3"
    local vendor="" family="" src="" si="" sc=""

    # 与 SN 读取一样，不绑定 SMART 后端：后端走内嵌探针时也可以借用
    # 同目录/系统里的 smartctl 读标识信息，不改变通电数据的后端。
    if [ "${SMART_BACKEND:-none}" = "smartctl" ] && [ -n "${SMARTCTL_BIN:-}" ]; then
        sc="$SMARTCTL_BIN"
    elif command -v smartctl &>/dev/null; then
        sc=$(command -v smartctl)
    fi
    if [ -n "$sc" ] && [ -b "$dev" ]; then
        si=$("$sc" -i "$dev" 2>/dev/null)
        family=$(kv_get "$si" 'Model Family')
        vendor=$(kv_get "$si" 'Vendor')
        if [ -n "$family" ] || [ -n "$vendor" ]; then
            src="smartctl -i（原文）"
        fi
    fi
    if [ -z "$vendor" ] && [ -n "$sysv" ]; then
        case "$sysv" in
            ATA|VENDOR|Unknown|unknown|"0x0000"|"Not Specified"|"") ;;
            *) vendor="$sysv"; src="sysfs device/vendor（原文）" ;;
        esac
    fi
    # 传输层标识、占位串一律不当厂商
    case "$vendor" in
        ATA|VENDOR|Unknown|unknown|"0x0000"|"Not Specified"|"") vendor="" ;;
    esac
    case "$family" in
        Unknown|unknown|"Not Specified"|"") family="" ;;
    esac
    [ -z "$src" ] && src="设备未报告厂商 / 系列"
    # 显式写中文破折号，别用 ${var:--} 这种默认值语法——它给的是 ASCII
    # 连字符 "-"，和下游判断用的 "—" 不是一个字符，空值会漏成 "-"
    [ -z "$vendor" ] && vendor="—"
    [ -z "$family" ] && family="—"
    printf '%s|%s|%s\n' \
        "$(echo "$vendor" | tr '|' '/')" \
        "$(echo "$family" | tr '|' '/')" \
        "$src"
}

# =============================================================================
# 硬盘序列号（SN）读取
# 输出两行：第 1 行 SN，第 2 行来源。读不到时第 1 行为空、第 2 行给排查建议。
# 顺序按准确度排：smartctl -i（和盘体标签一致）→ lsblk → udev → sysfs。
# 不把 WWN 当 SN：vpd_pg80 是 Unit Serial Number，vpd_pg83 是设备标识（含 WWN），不用。
# =============================================================================
# NVMe namespace 节点（/dev/nvme0n1）的 device/serial 通常不存在，序列号在
# 控制器节点 /sys/class/nvme/nvme<N>/serial。$2 仅用于离线单测注入 sysfs 根，
# 生产调用不传（默认 /sys），不引入全局变量。
#
# 只取由 $name 推导出的那一个控制器，绝不 glob 遍历 nvme*/serial：双 NVMe
# 服务器上若 nvme0 的 serial 不可读而 nvme1 可读，通配兜底会把 nvme1 的 SN
# 安到 nvme0n1 头上。SN 是资产台账关键字段，串号比「未提供」危害更大，
# 宁可留空走 ⑤⑥ 兜底，也不拿别的控制器的值。
disk_serial_nvme_sysfs() {
    local name="$1" root="${2:-/sys}" ctrl="" f v
    case "$name" in nvme*) ;; *) return 1 ;; esac
    ctrl=$(echo "$name" | sed 's/^\(nvme[0-9][0-9]*\).*/\1/')
    # 双保险：即使将来有人改回通配，也用前缀断言挡住别的控制器
    local -a cand=()
    cand+=("${root}/class/nvme/${ctrl}/serial")
    cand+=("${root}/block/${name}/device/../serial")
    cand+=("${root}/block/${name}/device/serial")
    cand+=("${root}/class/block/${name}/device/serial")
    for f in "${cand[@]}"; do
        case "$f" in
            "${root}"/class/nvme/*/serial)
                [ "$(basename "$(dirname "$f")")" = "$ctrl" ] || continue ;;
        esac
        [ -r "$f" ] || continue
        v=$(cat "$f" 2>/dev/null | tr -d '\n\r' | trim)
        [ -n "$v" ] && { echo "$v"; return 0; }
    done
    return 1
}

get_disk_serial() {
    # 必须拆两条 local：同一 local 语句内 ${name} 在赋值生效前展开，
    # dev 会取到调用者作用域的旧 name（传 $d 时路径错，SN 源全废）
    local name="$1"
    local dev="/dev/${name}" sn="" src="" u f sc ctrl

    # ① smartctl -i（与 SMART 数据采集后端解耦）
    #    旧实现只在 SMART_BACKEND=smartctl 时才调 smartctl；若后端走内嵌
    #    ioctl 探针或不可用，即使同目录/系统里有 smartctl 也完全跳过。而
    #    NVMe / SATA SSD 的 SN 主要就靠 smartctl -i 提供，这是「固态盘读不到
    #    SN」的主因之一。这里优先用当前后端选中的二进制，否则回退 PATH 里的
    #    smartctl，仅用于读取标识信息，不改变 SMART 后端。
    sc=""
    if [ "${SMART_BACKEND:-none}" = "smartctl" ] && [ -n "${SMARTCTL_BIN:-}" ]; then
        sc="$SMARTCTL_BIN"
    elif command -v smartctl &>/dev/null; then
        sc=$(command -v smartctl)
    fi
    if [ -n "$sc" ] && [ -b "$dev" ]; then
        sn=$("$sc" -i "$dev" 2>/dev/null \
             | grep -iE '^[[:space:]]*Serial[[:space:]]*([Nn]umber|[Nn]o\.?)[[:space:]]*:' \
             | head -1 | cut -d: -f2- | trim)
        [ -n "$sn" ] && src="smartctl -i"
        # NVMe namespace 读不到时，退回控制器节点 /dev/nvme0
        if [ -z "$sn" ]; then
            case "$name" in
                nvme*)
                    ctrl=$(echo "$name" | sed 's/^\(nvme[0-9][0-9]*\).*/\1/')
                    if [ -b "/dev/${ctrl}" ]; then
                        sn=$("$sc" -i "/dev/${ctrl}" 2>/dev/null \
                             | grep -iE '^[[:space:]]*Serial[[:space:]]*[Nn]umber[[:space:]]*:' \
                             | head -1 | cut -d: -f2- | trim)
                        [ -n "$sn" ] && src="smartctl -i（NVMe 控制器 ${ctrl}）"
                    fi ;;
            esac
        fi
    fi

    # ② lsblk -o SERIAL（多数 Kylin / CentOS 7 上直接可用）
    if [ -z "$sn" ] && [ "${TOOL_LSBLK:-0}" -eq 1 ]; then
        sn=$(lsblk -d -n -o SERIAL "$dev" 2>/dev/null | head -1 | trim)
        [ -n "$sn" ] && src="lsblk"
        # 老 util-linux 上 -d 与 SERIAL 组合会整条失败，去掉 -d 再试一次
        if [ -z "$sn" ]; then
            sn=$(lsblk -n -o SERIAL "$dev" 2>/dev/null | head -1 | trim)
            [ -n "$sn" ] && src="lsblk（无 -d）"
        fi
    fi

    # ③ udev 属性（CentOS 6 等老 lsblk 没有 SERIAL 列时很管用）
    if [ -z "$sn" ] && command -v udevadm &>/dev/null; then
        u=$(udevadm info --query=property --name="$dev" 2>/dev/null)
        sn=$(echo "$u" | grep -iE '^(ID_SCSI_SERIAL|ID_SERIAL_SHORT|SCSI_IDENT_SERIAL)=' \
             | head -1 | cut -d= -f2- | trim)
        # ID_SERIAL 常是 "ATA_型号_SN"，取末段；仅在前面都没读到时用
        if [ -z "$sn" ]; then
            sn=$(echo "$u" | grep -iE '^ID_SERIAL=' | head -1 | cut -d= -f2- | trim)
            case "$sn" in *_*_*) sn="${sn##*_}" ;; esac
        fi
        [ -n "$sn" ] && src="udevadm"
    fi

    # ④ sysfs：SATA/USB 盘的 device/serial；NVMe 走控制器节点
    if [ -z "$sn" ]; then
        for f in "/sys/block/${name}/device/serial" \
                 "/sys/class/block/${name}/device/serial" \
                 "/sys/block/${name}/device/../serial"; do
            [ -r "$f" ] || continue
            sn=$(cat "$f" 2>/dev/null | tr -d '\n\r' | trim)
            [ -n "$sn" ] && { src="sysfs"; break; }
        done
        if [ -z "$sn" ] && [ "${name#nvme}" != "$name" ]; then
            sn=$(disk_serial_nvme_sysfs "$name" 2>/dev/null)
            [ -n "$sn" ] && src="sysfs（NVMe 控制器）"
        fi
    fi

    # ⑤ SCSI Unit Serial Number VPD page 0x80（SATA 盘经 libata 常在这里）
    #    前 6 字节是页头+描述符头，跳过后再取可打印字符
    if [ -z "$sn" ]; then
        for f in "/sys/block/${name}/device/vpd_pg80" \
                 "/sys/class/block/${name}/device/vpd_pg80"; do
            [ -r "$f" ] || continue
            sn=$(tail -c +7 "$f" 2>/dev/null | tr -cd '[:print:]' | trim)
            [ -n "$sn" ] && { src="sysfs VPD 0x80"; break; }
        done
    fi

    # ⑥ nvme-cli（装机自带时最准；离线机一般没有，放最后兜底）
    if [ -z "$sn" ] && [ "${name#nvme}" != "$name" ] && command -v nvme &>/dev/null; then
        ctrl=$(echo "$name" | sed 's/^\(nvme[0-9][0-9]*\).*/\1/')
        sn=$(nvme id-ctrl "/dev/${ctrl}" 2>/dev/null \
             | grep -iE '^sn[[:space:]]*:' | head -1 | cut -d: -f2- | trim)
        [ -n "$sn" ] && src="nvme id-ctrl"
    fi

    if [ -z "$sn" ]; then
        printf '%s\n%s\n' "" "未提供（虚拟盘/USB 桥/RAID 卡不透传、固件未导出 SN，或 SATA SSD 经桥接需 -d sat；以盘体标签为准，可试 sudo smartctl -i ${dev} 与 sudo smartctl -d sat -i ${dev}）"
    else
        printf '%s\n%s\n' "$sn" "$src"
    fi
}

# 硬盘接口 / 机械固态判定：只回显内核与 smartctl 报告的事实，不猜品牌。
# 输入：$1=盘名  $2=lsblk TRAN 原文  $3=lsblk ROTA(0/1)
# 输出三行：接口 | 机械/固态 | 判定依据（原文）
# 关键修正：旧版 rota 读不到就默认 SSD，是假设；这里改为「未提供」，不臆断。
disk_iface_media() {
    local name="$1" tran="${2:-}" rota="${3:-}"
    local iface="" media="" basis="" tl rr=""
    tl=$(echo "$tran" | tr '[:upper:]' '[:lower:]')
    case "$tl" in
        sata)   iface="SATA" ;;
        sas)    iface="SAS" ;;
        nvme)   iface="NVMe" ;;
        usb)    iface="USB" ;;
        fc)     iface="FC" ;;
        iscsi)  iface="iSCSI" ;;
        virtio) iface="VirtIO" ;;
        ""|-)   iface="未提供" ;;
        *)      iface="$tran" ;;
    esac
    if [ -n "$tran" ] && [ "$tran" != "-" ]; then
        basis="lsblk TRAN=${tran}"
    else
        basis="lsblk 未报 TRAN"
    fi
    # 介质优先级：smartctl Rotation Rate 原文 > 内核 ROTA > NVMe 协议 > 未提供。
    # "Solid State Device" / "N rpm" 都是设备自报原文，不是推断。
    if [ -n "${SMARTCTL_BIN:-}" ] && [ -b "/dev/${name}" ]; then
        rr=$("$SMARTCTL_BIN" -i "/dev/${name}" 2>/dev/null \
             | grep -i '^[[:space:]]*Rotation Rate:' | head -1 | cut -d: -f2- | trim)
    fi
    if echo "$rr" | grep -qi 'Solid State Device'; then
        media="固态硬盘 (SSD)"; basis="${basis}；smartctl Rotation Rate=${rr}"
    elif echo "$rr" | grep -qiE '[0-9]+[[:space:]]*rpm'; then
        media="机械硬盘 (HDD)"; basis="${basis}；smartctl Rotation Rate=${rr}"
    elif [ "$rota" = "1" ]; then
        media="机械硬盘 (HDD)"; basis="${basis}；lsblk ROTA=1"
    elif [ "$rota" = "0" ]; then
        media="固态硬盘 (SSD)"; basis="${basis}；lsblk ROTA=0"
    elif [ "$tl" = "nvme" ]; then
        media="固态硬盘 (SSD)"; basis="${basis}；TRAN=nvme（NVMe 为闪存协议）"
    else
        media="未提供"; basis="${basis}；内核未报 ROTA，设备未报转速"
    fi
    printf '%s|%s|%s\n' "$iface" "$media" "$basis"
}

# 硬盘：lsblk 枚举物理盘；厂商/系列取设备原文（不推断品牌）；SN 六级回退。
# v5.26.0 起：第四列补「接口（SATA/SAS/NVMe…）/ 机械或固态」，另单独成表列判定依据。
# 末尾「采集说明」一行汇总 SN 来源、厂商信息来源与存储控制器
collect_disk_info() {
    log_info "正在收集硬盘信息..."
    add_section "四、硬盘与 SMART 通电信息"
    add_hdrN "盘符" "大小" "厂商 / 系列（设备原文）" "型号 / 接口 / 机械·固态" "序列号 (SN)"

    local disk_found=0 sn_sources="" ident_sources=""
    if [ "$TOOL_LSBLK" -eq 1 ]; then
        # -P 键值对输出：空列也保留 KEY=""，MODEL 含空格、TRAN 为空都不会错位；
        # 老 util-linux 没有 -P/TRAN 时按能力分级降级（TRAN 列 2.23 才引入，
        # 老版 -o 遇到未知列会整体失败），全部不可用时退回空格分档解析
        local disks="" use_pairs=0 have_tran=0
        if lsblk -d -n -P -o NAME >/dev/null 2>&1; then
            use_pairs=1
            local cols="NAME,SIZE,MODEL,ROTA"
            if lsblk -d -n -o TRAN >/dev/null 2>&1; then
                have_tran=1
                cols="${cols},TRAN"
            fi
            disks=$(lsblk -d -n -P -o "$cols" 2>/dev/null)
        else
            if lsblk -d -n -o TRAN >/dev/null 2>&1; then
                have_tran=1
                disks=$(lsblk -d -n -o NAME,SIZE,MODEL,ROTA,TRAN 2>/dev/null)
            else
                disks=$(lsblk -d -n -o NAME,SIZE,MODEL,ROTA 2>/dev/null)
            fi
        fi
        if [ -n "$disks" ]; then
            while IFS= read -r line; do
                [ -z "${line// /}" ] && continue
                local name size model rota tran
                if [ "$use_pairs" -eq 1 ]; then
                    name=$(lsblk_pval "$line" NAME)
                    size=$(lsblk_pval "$line" SIZE)
                    model=$(lsblk_pval "$line" MODEL)
                    rota=$(lsblk_pval "$line" ROTA)
                    tran=$(lsblk_pval "$line" TRAN)
                else
                    local nf; nf=$(echo "$line" | awk '{print NF}')
                    name=$(echo "$line" | awk '{print $1}')
                    size=$(echo "$line" | awk '{print $2}')
                    if [ "$have_tran" -eq 1 ]; then
                        # ROTA 恒为 0/1、TRAN 永不取值 0/1，先看末列是谁：
                        # 末列是 rota → TRAN 为空（NVMe 等），否则末列是 tran。
                        # 靠这个区分才能处理「型号带空格且 TRAN 为空」的错位
                        local last_col; last_col=$(echo "$line" | awk '{print $NF}')
                        if [ "$last_col" = "0" ] || [ "$last_col" = "1" ]; then
                            rota="$last_col"
                            tran=""
                            model=""
                            [ "$nf" -ge 4 ] && model=$(echo "$line" | awk '{for(i=3;i<=NF-1;i++) printf "%s ",$i}' | trim)
                        else
                            tran="$last_col"
                            model=""
                            if [ "$nf" -ge 4 ]; then
                                rota=$(echo "$line" | awk '{print $(NF-1)}')
                                [ "$nf" -ge 5 ] && model=$(echo "$line" | awk '{for(i=3;i<=NF-2;i++) printf "%s ",$i}' | trim)
                            else
                                rota=""
                            fi
                        fi
                        # NF<3 的残缺行（如只有 name+size）会被上面误判，
                        # 统一清空：宁可留空也不能把 size 当成 model/rota/tran
                        if [ "$nf" -lt 3 ]; then
                            model=""; rota=""; tran=""
                        fi
                    else
                        # 无 TRAN 列：rota 是末列，model 占 3..NF-1
                        model=""; rota=""; tran=""
                        if [ "$nf" -ge 4 ]; then
                            model=$(echo "$line" | awk '{for(i=3;i<=NF-1;i++) printf "%s ",$i}' | trim)
                        fi
                        [ "$nf" -ge 3 ] && rota=$(echo "$line" | awk '{print $NF}')
                    fi
                fi
                # -d 把 nslaves==0 的设备全吐出来：loop 回环、ram 虚拟盘、zram 压缩盘、
                # sr 光驱、fd 软驱、dm/md 虚拟卷、nbd 网络盘、pmem 持久内存都不是
                # 要盘点的物理硬盘，按 0/1 转速强行标成 SSD/HDD 会误导资产盘点
                case "$name" in
                    ""|loop*|ram*|zram*|sr*|fd*|dm-*|md*|nbd*|pmem*) continue ;;
                esac
                disk_found=1
                # v5.26.0：接口 / 介质交给 disk_iface_media（原文判定，rota 缺失不再默认 SSD）
                local im iface_l media_l basis_l
                im=$(disk_iface_media "$name" "$tran" "$rota")
                IFS='|' read -r iface_l media_l basis_l <<< "$im"
                local parts_raw=""
                [ -f "/sys/block/${name}/device/vendor" ] && parts_raw=$(cat "/sys/block/${name}/device/vendor" 2>/dev/null | trim)
                local detail="${model:-未知} / ${iface_l} / ${media_l}"

                # 厂商 / 系列统一取设备报告原文，不做任何品牌规则推断
                local gi vtext ftext isrc vendor_col
                gi=$(get_disk_ident "$name" "${model:-}" "$parts_raw")
                vtext=$(echo "$gi" | cut -d'|' -f1)
                ftext=$(echo "$gi" | cut -d'|' -f2)
                isrc=$(echo "$gi" | cut -d'|' -f3)
                vendor_col="—"
                [ "$vtext" != "—" ] && [ -n "$vtext" ] && vendor_col="$vtext"
                if [ "$ftext" != "—" ] && [ -n "$ftext" ] && [ "$ftext" != "$vtext" ]; then
                    if [ "$vendor_col" = "—" ]; then vendor_col="$ftext"
                    else vendor_col="${vendor_col} · ${ftext}"; fi
                fi
                ident_sources="${ident_sources}${ident_sources:+; }${name}=${isrc}"

                local gs sn snsrc
                gs=$(get_disk_serial "$name")
                sn=$(echo "$gs" | sed -n '1p')
                snsrc=$(echo "$gs" | sed -n '2p')
                [ -z "$sn" ] && sn="未提供"
                sn_sources="${sn_sources}${sn_sources:+; }${name}=${snsrc}"
                add_rowN "$name" "$size" "$vendor_col" "$detail" "$sn"
            done <<< "$disks"
        fi
    else
        local parts; parts=$(awk 'NR>2 {print $4}' /proc/partitions 2>/dev/null \
                            | grep -E '^[[:alnum:]]+$' \
                            | grep -vE '^(loop|ram|zram|dm|md|sr|fd|nbd|pmem)' | head -20)
        if [ -n "$parts" ]; then
            for d in $parts; do
                # /proc/partitions 同时列出整盘和分区（sda 与 sda1），
                # 分区不建 /sys/block/<name> 条目，借此只留整盘
                [ -d "/sys/block/$d" ] || continue
                disk_found=1
                local sz="" gs sn snsrc gi2 v2 f2 h2 vendor2
                [ -f "/sys/block/$d/size" ] && sz="$(( $(cat "/sys/block/$d/size" 2>/dev/null) * 512 / 1024 / 1024 / 1024 ))G"
                gs=$(get_disk_serial "$d")
                sn=$(echo "$gs" | sed -n '1p')
                snsrc=$(echo "$gs" | sed -n '2p')
                [ -z "$sn" ] && sn="未提供"
                sn_sources="${sn_sources}${sn_sources:+; }${d}=${snsrc}"
                gi2=$(get_disk_ident "$d" "" "")
                v2=$(echo "$gi2" | cut -d'|' -f1)
                f2=$(echo "$gi2" | cut -d'|' -f2)
                h2=$(echo "$gi2" | cut -d'|' -f3)
                vendor2="—"
                [ "$v2" != "—" ] && [ -n "$v2" ] && vendor2="$v2"
                if [ "$f2" != "—" ] && [ -n "$f2" ] && [ "$f2" != "$v2" ]; then
                    [ "$vendor2" = "—" ] && vendor2="$f2" || vendor2="${vendor2} · ${f2}"
                fi
                ident_sources="${ident_sources}${ident_sources:+; }${d}=${h2}"
                local im2 i2 m2 b2
                im2=$(disk_iface_media "$d" "" "")
                IFS='|' read -r i2 m2 b2 <<< "$im2"
                add_rowN "$d" "${sz:-未知}" "$vendor2" "型号未提供（无 lsblk） / ${i2} / ${m2}" "$sn"
            done
        fi
    fi
    [ "$disk_found" -eq 0 ] && add_rowN "未检测到磁盘" "" "" "" ""

    # v5.26.1：接口 / 介质不再独立成表——主表第 4 列已是「型号 / 接口 / 机械·固态」，
    # 逐盘重复一遍既长又冗余。判定依据（内核 TRAN/ROTA 与 smartctl Rotation Rate
    # 原文）改并入下方「采集说明」一行，信息不丢、表格更短。

    # 来源注脚合并成一行；只有一块盘时去掉 "sda=" 这种多余前缀。
    local sn_note="${sn_sources:-未检测到磁盘}" id_note="${ident_sources:-未检测到磁盘}"
    if ! echo "$sn_sources" | grep -q ';'; then sn_note="${sn_note#*=}"; fi
    if ! echo "$ident_sources" | grep -q ';'; then id_note="${id_note#*=}"; fi
    local disk_notes="SN: ${sn_note}；厂商/系列: ${id_note}（设备报告英文原文，未做品牌推断；以盘体标签为准）"
    # v5.26.1：原「接口 / 介质」独立表已并入主表第 4 列，判定依据口径并入此说明行：
    # 只回显内核 TRAN/ROTA 与 smartctl Rotation Rate 原文，读不到写「未提供」，不按型号猜测。
    disk_notes="${disk_notes}；接口 / 介质: 接口取 lsblk TRAN 原文，机械/固态取 smartctl Rotation Rate 或内核 ROTA（0=固态、1=机械），未报告写「未提供」，不按型号猜测"
    if [ "$TOOL_LSPCI" -eq 1 ]; then
        local ctrls; ctrls=$(lspci 2>/dev/null | grep -iE 'SATA|AHCI|NVMe|SAS' | head -5 \
            | sed -e 's/^[0-9a-f:.]* //' \
                  -e 's/^SATA controller: //' -e 's/^AHCI controller: //' \
                  -e 's/^NVMe controller: //' -e 's/^SAS controller: //' \
                  -e 's/ Co\., Ltd\.//g' -e 's/ Technology//g' \
                  -e 's/ (rev [^)]*)//g' \
            | tr '\n' ';' | sed 's/;$//')
        [ -n "$ctrls" ] && disk_notes="${disk_notes}；控制器: ${ctrls}"
    fi
    add_row "采集说明" "$disk_notes"
}

# =============================================================================
# RAID 信息（并入「四、硬盘与 SMART 通电信息」，不新增章节、不新增列）
# 只回显内核 / PCI 自报原文：/proc/mdstat、sysfs 目录名、PCI class 文件、
# scsi_host proc_name。不推断阵列级别，也不把「未检测到」写成「没有 RAID」。
# 参数 1/2 仅用于离线单测注入（mdstat 文件 / sysfs 根），生产调用不传。
# =============================================================================
collect_raid_info() {
    local mdstat_file="${1:-/proc/mdstat}"
    local sysfs_root="${2:-/sys}"
    sysfs_root="${sysfs_root%/}"
    # 判据只取 PCI class 0x0104（事实计数），不按驱动名 / 型号推断。
    # 每次调用先重置，保证同一进程内重复调用幂等。
    HW_RAID_CTRL=0
    HW_RAID_CTRL_NOTE=""

    # ① /proc/mdstat 原文：Linux MD 软 RAID 的内核状态（Personalities、
    #    md127 : active raid1 sda1[0] sdb1[1]、unused devices 等）。
    #    只压掉首尾空白、把换行换成 " | "，内容一字不改。
    local mdstat_line=""
    if [ -r "$mdstat_file" ]; then
        mdstat_line=$(awk '
            { sub(/^[[:space:]]+/, ""); sub(/[[:space:]]+$/, "")
              if (length($0)) printf "%s%s", (n++ ? " | " : ""), $0 }
            END { print "" }
        ' "$mdstat_file" 2>/dev/null)
    fi

    # ② MD 阵列设备与成员盘：直接读 sysfs 目录名（内核导出的原文），
    #    不调用 mdadm，避免离线机缺工具时漏采。
    local f d m slaves md_count=0 md_devs="" md_members=""
    for f in "${sysfs_root}"/block/md*; do
        [ -e "$f" ] || continue
        d=$(basename -- "$f")
        md_count=$((md_count + 1))
        md_devs="${md_devs}${md_devs:+, }${d}"
        slaves=""
        for m in "$f"/slaves/*; do
            [ -e "$m" ] || continue
            slaves="${slaves}${slaves:+, }$(basename -- "$m")"
        done
        md_members="${md_members}${md_members:+; }${d}: ${slaves:-slaves 目录为空}"
    done

    # ③ PCI RAID bus controller：class 前 4 位 0104 是 PCI-SIG 定义的设备类
    #    （01 = mass storage, 04 = RAID），读 sysfs class 文件本身，不解析
    #    lspci 字符串、不按厂商名判断。lspci 可读名只作附加原文。
    local c addr cls ltxt pci_raid="" pci_count=0
    for c in "${sysfs_root}"/bus/pci/devices/*/class; do
        [ -r "$c" ] || continue
        cls=$(cat "$c" 2>/dev/null | tr -d '\r\n')
        case "$cls" in 0x0104*|0104*) ;; *) continue ;; esac
        addr=$(basename -- "$(dirname -- "$c")")
        pci_count=$((pci_count + 1))
        pci_raid="${pci_raid}${pci_raid:+; }${addr} class=${cls}"
        if [ "${TOOL_LSPCI:-0}" -eq 1 ]; then
            ltxt=$(lspci -nn -s "$addr" 2>/dev/null | head -1 | trim)
            [ -n "$ltxt" ] && pci_raid="${pci_raid} [${ltxt}]"
        fi
    done

    # ④ 存储控制器驱动名（scsi_host proc_name 原文）。只作线索原样列出，
    #    不判断「这个驱动是不是 RAID 卡」——那属于推断。最多 8 条避免长行。
    local h hn pn host_drivers="" host_count=0
    for h in "${sysfs_root}"/class/scsi_host/host*/proc_name; do
        [ -r "$h" ] || continue
        [ "$host_count" -ge 8 ] && break
        hn=$(basename -- "$(dirname -- "$h")")
        pn=$(cat "$h" 2>/dev/null | tr -d '\r\n')
        [ -z "$pn" ] && continue
        host_count=$((host_count + 1))
        host_drivers="${host_drivers}${host_drivers:+; }${hn}=${pn}"
    done

    # 总览只做「内核 / PCI 报了什么」的事实计数，不下「已组 / 未组」结论。
    local summary="内核 MD 阵列 (sysfs block/md*): ${md_count} 个"
    [ -n "$md_devs" ] && summary="${summary} (${md_devs})"
    [ -n "$md_members" ] && summary="${summary}；MD 成员盘: ${md_members}"
    summary="${summary}；PCI RAID 控制器 (class 0x0104): ${pci_count} 个"
    if [ "$md_count" -eq 0 ] && [ "$pci_count" -eq 0 ]; then
        summary="${summary}（内核 / PCI 均未报告 RAID 相关设备）"
    fi

    add_row "RAID 检测（内核 / PCI 原文）" "$summary"

    # 客观判定小结：基于上面的事实计数（MD 阵列数 / PCI 0x0104 控制器数）给出
    # 清晰结论，回应「到底做没做 RAID」；限定词是「内核/PCI 原文可见范围」，
    # 不替硬件 RAID 卡隐藏成员盘的情形下绝对结论，末尾留 BIOS/管理工具确认出口。
    local verdict="基于内核 / PCI 原文检测："
    if [ "$md_count" -eq 0 ] && [ "$pci_count" -eq 0 ]; then
        verdict="${verdict}未见软件 RAID（MD 阵列 0 个）或硬件 RAID 卡（PCI 0x0104 控制器 0 个）特征；操作系统可见范围内未检测到 RAID，判断为单盘直连。如需 100% 确认请查 BIOS / RAID 卡管理界面"
    elif [ "$md_count" -gt 0 ] && [ "$pci_count" -eq 0 ]; then
        verdict="${verdict}检测到 ${md_count} 个内核 MD 软件 RAID 阵列（成员见上）；未见 PCI 硬件 RAID 卡"
    elif [ "$md_count" -eq 0 ] && [ "$pci_count" -gt 0 ]; then
        verdict="${verdict}检测到 ${pci_count} 个 PCI 硬件 RAID 控制器（其后的逻辑盘可能看不到成员盘关系，见上）；未见内核 MD 软件 RAID"
    else
        verdict="${verdict}检测到 ${md_count} 个内核 MD 软件 RAID 阵列与 ${pci_count} 个 PCI 硬件 RAID 控制器（明细见上）"
    fi
    add_row "RAID 判定小结" "$verdict"

    if [ -n "$mdstat_line" ]; then
        add_row "RAID · /proc/mdstat 原文" "$mdstat_line"
    else
        add_row "RAID · /proc/mdstat 原文" "未提供（内核未导出 /proc/mdstat 或不可读）"
    fi
    [ -n "$pci_raid" ] && add_row "RAID · PCI 控制器原文 (class 0x0104)" "$pci_raid"
    [ -n "$host_drivers" ] && add_row "RAID · 存储控制器驱动原文 (sysfs proc_name)" "$host_drivers"
    add_row "RAID 检测口径" "只回显 /proc/mdstat、sysfs 目录名与 PCI class 原文，不推断阵列级别；未检测到仅表示内核 / PCI 未报告，硬件 RAID 卡把成员盘隐藏为逻辑盘时脚本看不到成员关系，请以 RAID 卡管理工具 / BIOS 为准；Btrfs / ZFS / LVM 软 RAID 不在本检测范围"

    # 把「检测到硬件 RAID 控制器」这条事实传给 collect_smart_info：
    # 卡后的逻辑盘不暴露物理盘 SMART 通电计数器，属已知预期行为，不应计警告。
    if [ "$pci_count" -gt 0 ]; then
        HW_RAID_CTRL=1
        HW_RAID_CTRL_NOTE="${pci_raid:-PCI class 0x0104 RAID 控制器 ${pci_count} 个}"
        [ -n "$host_drivers" ] && HW_RAID_CTRL_NOTE="${HW_RAID_CTRL_NOTE}；存储控制器驱动: ${host_drivers}"
    fi
}

# =============================================================================
# 硬盘 SMART 通电信息采集（默认对所有物理盘执行，无需 -d 参数）
# =============================================================================
collect_smart_info() {
    log_info "正在收集硬盘 SMART 通电信息（后端: ${SMART_BACKEND}）..."
    smart_detect_env
    # SMART 通电信息并入第四节，标题用「四、硬盘与 SMART 通电信息」点明合并范围，
    # 不再单独成章。后端程序 /
    # 后端能力两行仍是本节首部信息，通电表格行数与列定义完全不变；与上一组
    # 表格之间由 main 里的 add_blank 分隔。
    add_row "运行环境" "$SMART_ENV_DESC"
    [ "$SMART_ENV_IS_VM" -eq 1 ] && add_row "环境判定依据" "$SMART_ENV_REASON"
    add_row "SMART 后端" "$SMART_BACKEND"
    if [ "$SMART_BACKEND" = "smartctl" ]; then
        local sver="${SMARTCTL_VERSION:-未知}"
        add_row "SMART 后端程序" "${SMARTCTL_SOURCE:-未标注} | smartctl ${sver} | ${SMARTCTL_BIN}"
        if [ "$SMARTCTL_FARM_OK" -eq 0 ]; then
            add_row "后端能力" "smartctl ${sver} < 7.4，不支持 FARM 日志（希捷出厂装配日期）；通电/健康/SN/温度不受影响"
        fi
    fi
    [ "$SMART_BACKEND" = "native" ]   && add_row "SMART 后端程序" "内嵌原生 ioctl 探针 (${SMART_PY})"
    if [ "$SMART_BACKEND" = "none" ]; then
        add_row "采集状态" "无可用后端：${SMART_NATIVE_FAIL_REASON:-未检测到可用的 smartctl 或 python3 探针}"
        local static_hint="把静态编译的 smartctl 放脚本同目录，命名 ./smartctl、./smartctl.arm64、"
        static_hint="${static_hint}./smartctl.aarch64、./bin/arm64/smartctl 之一（按本机架构），"
        static_hint="${static_hint}或设置 SMARTCTL_BIN=/path/to/smartctl；静态文件不依赖 glibc 版本"
        add_row "解决方式（免 Python，推荐）" "$static_hint"
        local py_hint="安装/启用 python3，或设置 SMART_PY 指向可用解释器"
        case "$SMART_NATIVE_FAIL_REASON" in
            *未通过*)     py_hint="当前 python3 探针自检未通过：优先改用静态 smartctl，或更换/升级 python3 后重试" ;;
            *无法写入*)   py_hint="先修复临时目录写权限，或改用静态 smartctl" ;;
        esac
        add_row "解决方式（用 Python）" "$py_hint"
        add_row "离线说明" "本脚本不需要在目标机安装 smartmontools；以上两种方式任选其一，无网络也可完成采集"
        record_warn "无可用 SMART 后端，未采集硬盘通电时长/通电次数"
        return 0
    fi

    add_subheader "盘符" "通电时长 / 通电次数" "SMART 健康 / 温度 / 备注"

    local devs=""
    if [ "$TOOL_LSBLK" -eq 1 ]; then
        devs=$(lsblk -d -n -o NAME 2>/dev/null \
               | grep -vE '^(loop|ram|zram|dm-|md|sr|fd|nbd|pmem)')
    else
        local p bn
        for p in /sys/block/*; do
            [ -e "$p" ] || continue
            bn=$(basename "$p")
            case "$bn" in
                loop*|ram*|zram*|dm-*|md*|sr*|fd*|nbd*|pmem*) continue ;;
            esac
            devs="$devs $bn"
        done
    fi

    local found=0 readable=0
    local name disk_path line life extra mfg d s n
    for name in $devs; do
        [ -z "${name// /}" ] && continue
        found=1
        disk_path="/dev/${name}"
        if [ ! -b "$disk_path" ]; then
            add_table_row "$name" "设备节点不存在" "-"
            continue
        fi

        line=$(smart_query "$disk_path")
        smart_parse_line "$line"

        life=""
        [ -n "$Q_HOURS" ]  && life="${Q_HOURS} 小时"
        [ -n "$Q_CYCLES" ] && life="${life}${life:+ / }${Q_CYCLES} 次"
        [ -n "$life" ] && readable=$((readable + 1))
        [ -z "$life" ] && life="未获取到"

        extra=""
        [ -n "$Q_HEALTH" ] && extra="$Q_HEALTH"
        [ -n "$Q_TEMP" ]   && extra="${extra}${extra:+ / }${Q_TEMP}"
        if [ -z "$life" ] || [ "$life" = "未获取到" ]; then
            [ -n "$Q_NOTE" ] && extra="${extra}${extra:+ / }${Q_NOTE}"
        fi
        [ -z "$extra" ] && extra="未获取到（可能需要 root 权限）"

        # v5.24.8：固件版本 / 转速取 smartctl -i 原文（仅 smartctl 后端，
        # 且设备节点存在时），读不到写「—」，不推断。并入备注列，列数不变。
        if [ "$SMART_BACKEND" = "smartctl" ] && [ -n "${SMARTCTL_BIN:-}" ]; then
            local ident fw rot=""
            ident=$("$SMARTCTL_BIN" -i "$disk_path" 2>/dev/null)
            fw=$(echo "$ident" | grep -i 'Firmware Version' | head -1 | cut -d: -f2- | trim)
            rot=$(echo "$ident" | grep -i 'Rotation Rate' | head -1 | cut -d: -f2- | trim)
            if [ -n "$fw" ] || [ -n "${rot:-}" ]; then
                extra="${extra}｜固件 ${fw:-—} / 转速 ${rot:-—}"
            fi
        fi

        add_table_row "$name" "$life" "$extra"
    done

    # v5.26.0 第一档②：NVMe 寿命 / SATA UDMA CRC 计数独立成表。
    # 只在 smartctl 后端下采（原生 ioctl 探针不解析这些字段）；全部原文回显，
    # 不换算「剩余寿命百分比」、不下健康结论，读不到写「—」+ 原因。
    if [ "$SMART_BACKEND" = "smartctl" ] && [ -n "${SMARTCTL_BIN:-}" ]; then
        add_blank
        add_subheader "盘符（寿命计数）" "NVMe 寿命 / SATA CRC（设备原文）" "说明"
        for name in $devs; do
            [ -z "${name// /}" ] && continue
            disk_path="/dev/${name}"
            [ -b "$disk_path" ] || continue
            local life_a lc=""
            life_a=$("$SMARTCTL_BIN" -A "$disk_path" 2>/dev/null)
            lc=$(smart_life_counters "$life_a")
            if [ -n "$lc" ]; then
                add_table_row "$name" "$lc" "NVMe SMART/Health 日志与 ATA 属性原文，未做换算"
            else
                add_table_row "$name" "—" "设备未报告 NVMe 寿命字段 / ATA UDMA CRC 属性"
            fi
        done
    fi

    # ---- 出厂 / 装配日期（固件提供时才有，没有标准字段）----
    add_blank
    add_subheader "盘符（出厂信息）" "出厂 / 装配日期" "日期来源 / 说明（型号/SN 见本节上方硬盘信息表）"
    for name in $devs; do
        [ -z "${name// /}" ] && continue
        disk_path="/dev/${name}"
        [ -b "$disk_path" ] || continue
        mfg=$(smart_get_disk_mfg "$disk_path" "$SMART_BACKEND")
        # 函数输出三行：日期 / 来源 / 说明；逐行取，避免 read 只吃第一行
        d=$(echo "$mfg" | sed -n '1p')
        s=$(echo "$mfg" | sed -n '2p')
        n=$(echo "$mfg" | sed -n '3p')
        add_table_row "$name" "${d:-未提供}" "${s:-无标准字段} | ${n:-}"
    done

    [ "$found" -eq 0 ] && add_table_row "未检测到物理磁盘" "" ""
    if [ "$readable" -eq 0 ]; then
        local phy_hint="未读取到通电信息：① 确认以 root 运行；② 部分 USB 硬盘盒需 SAT 透传；"
        phy_hint="${phy_hint}③ 硬件 RAID 卡后的盘需 megaraid,N 等专用通道；④ 少数厂商用自定义属性布局"
        if [ "$SMART_ENV_IS_VM" -eq 1 ]; then
            # 虚拟盘 / 云块存储没有物理通电计数器，属预期行为，不计警告
            local vm_note="虚拟磁盘 / 云块存储不提供 SMART 通电属性；"
            vm_note="${vm_note}通电时长与通电次数属于宿主机物理盘，客户机无法读取。"
            vm_note="${vm_note}此为预期行为，非脚本或权限故障"
            add_row "环境说明" "$vm_note"
            [ -n "${Q_HEALTH:-}" ] && add_row "健康状态说明" "SMART 健康状态 ${Q_HEALTH} 仅为设备自评响应，不代表存在完整 SMART 属性表"
            add_row "如需物理盘通电信息" "请在宿主机或物理机上运行本脚本；虚拟机内无法获取"
            log_info "虚拟磁盘不提供 SMART 通电信息（预期行为），未计入警告"
        elif [ "${HW_RAID_CTRL:-0}" -eq 1 ]; then
            # 硬件 RAID 卡（PCI class 0x0104）把成员盘隐藏成逻辑盘，逻辑盘不向
            # 内核暴露物理盘 SMART 通电计数器，与虚拟盘同属已知预期行为。
            # 判据来自 collect_raid_info 的事实计数，不按驱动名 / 型号推断。
            local raid_note="检测到 PCI class 0x0104 RAID 控制器：${HW_RAID_CTRL_NOTE}。"
            raid_note="${raid_note}硬件 RAID 卡后的逻辑盘不提供物理盘 SMART 通电时长 / 通电次数；"
            raid_note="${raid_note}此为预期行为，未计入警告，非脚本或权限故障"
            add_row "环境说明" "$raid_note"
            [ -n "${Q_HEALTH:-}" ] && add_row "健康状态说明" "SMART 健康状态 ${Q_HEALTH} 仅为设备自评响应，不代表存在完整 SMART 属性表"
            add_row "提示" "$phy_hint"
            add_row "如需物理盘通电信息" "用 smartctl -d megaraid,N -i /dev/sdX（N 从 0 起逐个试，按 RAID 卡型号选通道）或在 RAID 卡管理工具 / BIOS 中查看；台账里逻辑盘的 SN / 厂商是卡报出的原文，不是背后物理盘"
            log_info "硬件 RAID 卡后逻辑盘不提供 SMART 通电信息（预期行为），未计入警告"
        else
            add_row "提示" "$phy_hint"
            record_warn "未能从任何磁盘读取 SMART 通电时长/通电次数"
        fi
    fi
    case "$SMART_BACKEND" in
        smartctl) add_footer "通电时长/次数来自 SMART 属性 ID 9 / ID 12；装配日期见本节出厂信息表" ;;
        native)   add_footer "SMART 数据来源: 内嵌原生 ioctl 探针 | 免安装·离线·跨 CPU 架构 | ATA 健康状态由关键属性(5/197/198)评估" ;;
    esac
}

# 隧道 / 容器 / 桥接等虚拟接口没有 MAC、没有 PCI 设备，进表全是「未知」垃圾行
is_virtual_iface() {
    case "${1%%@*}" in
        lo|sit*|ip6tnl*|gre*|tunl*|teql*|veth*|docker*|br-*|virbr*|\
        tap*|tun*|ifb*|dummy*|bonding_masters|nlmon*|hwsim*|        can[0-9]*|vcan*|slcan*) return 0 ;;   # SocketCAN 不是以太网口
        *) return 1 ;;
    esac
}

# lspci 的型号描述往往 100+ 字符且每行重复，剥掉设备类别前缀与公司后缀
short_pci_desc() {
    echo "$1" | sed \
        -e 's/^Ethernet controller: //' \
        -e 's/^Network controller: //' \
        -e 's/^Wireless controller: //' \
        -e 's/^InfiniBand controller: //' \
        -e 's/^Display controller: //' \
        -e 's/^VGA compatible controller: //' \
        -e 's/^3D controller: //' \
        -e 's/ Co\., Ltd\.//g' \
        -e 's/ Corporation//g' \
        -e 's/ Technology//g' \
        -e 's/ Semiconductor//g' \
        -e 's/ Inc\.//g' \
        -e 's/ (rev [^)]*)//g' \
        -e 's/Gigabit Ethernet Controller/GbE/g' \
        -e 's/Ethernet Controller/Ethernet/g' \
        -e 's/  */ /g' | trim
}

# v5.26.0 第一档①：ethtool 链路健康原文（Duplex / Link detected / Supported modes）。
# 隐性故障（半双工、协商速率降级、口 down）排查价值高；只读、按原文回显，不推断。
# v5.26.1：可选第二参 skip_speed——主表已有 sysfs 速率时省略 ethtool 速率，避免重复；
# sysfs 读不到速率（写「—」）时仍保留 ethtool 速率补位。
# 输出一行紧凑串；ethtool 缺失或不支持时返回空，由调用方写「未提供」。
nic_link_health() {
    local iface="$1" skip_speed="${2:-}" ei="" duplex link ports modes speed
    command -v ethtool &>/dev/null || return 0
    ei=$(ethtool "$iface" 2>/dev/null) || return 0
    [ -z "$ei" ] && return 0
    duplex=$(echo "$ei" | sed -n 's/^[[:space:]]*Duplex:[[:space:]]*//p' | head -1 | trim)
    link=$(echo "$ei"   | sed -n 's/^[[:space:]]*Link detected:[[:space:]]*//p' | head -1 | trim)
    ports=$(echo "$ei"  | sed -n 's/^[[:space:]]*Port:[[:space:]]*//p' | head -1 | trim)
    speed=$(echo "$ei"  | sed -n 's/^[[:space:]]*Speed:[[:space:]]*//p' | head -1 | trim)
    # Supported link modes 可能多行：只取该标题后的连续模式行（遇到下一处 "xxx:" 即停），
    # 再按 [0-9]+base.../... 提取并去重。旧版用 /Supported link modes:/,/Supported ports:/ 区间，
    # 而 ethtool 的 "Supported ports:" 在前面，区间不闭合 → 把整段输出都吞进来。
    modes=$(echo "$ei" | awk '
        /Supported link modes:/ { grab=1; next }
        grab && /:/ { exit }
        grab { print }
    ' | grep -oE '[0-9]+base[A-Za-z]*/[A-Za-z]+' | awk '!seen[$0]++' | tr '\n' ' ' | trim)
    local out=""
    [ -n "$link" ]   && out="链路 ${link}"
    [ -n "$duplex" ] && out="${out}${out:+, }双工 ${duplex}"
    [ -n "$speed" ]  && [ "$skip_speed" != "skip_speed" ] && out="${out}${out:+, }速率 ${speed}"
    [ -n "$ports" ]  && out="${out}${out:+, }端口 ${ports}"
    [ -n "$modes" ]  && out="${out}${out:+, }支持模式 ${modes}"
    echo "$out"
}

# 网卡：ip link/addr + lspci；过滤 sit/ip6tnl/veth/lo 等虚拟接口。
# DOWN 口速率写「—」而非「未知」（未插线本就读不到，不是采集失败）
collect_network_info() {
    log_info "正在收集网卡信息..."
    add_section "五、网卡信息"
    # v5.26.1：原「链路健康」独立表并入主表同一行——接口名、速率不再各写两遍。
    # 第三列跨 3~6 列（新列宽合计约 850pt），型号/状态/速率/IP + 链路健康原文同格呈现。
    add_subheader "接口名" "MAC 地址" "型号 / 状态 / 速率 / IP ｜ 链路健康（ethtool 原文）"

    local iface_found=0 lh_rows=0
    if [ "$TOOL_IP" -eq 1 ]; then
        local ifaces; ifaces=$(ip link show 2>/dev/null | grep -E '^[0-9]+:' | grep -v 'lo:' | awk -F': ' '{print $2}' | cut -d'@' -f1 | awk '{print $1}')
        if [ -n "$ifaces" ]; then
            while IFS= read -r iface; do
                [ -z "$iface" ] && continue
                is_virtual_iface "$iface" && continue
                iface_found=1
                local mac ip_addr state speed
                mac=$(ip link show "$iface" 2>/dev/null | grep -i 'link/ether' | awk '{print $2}')
                [ -z "$mac" ] && mac="无"
                ip_addr=$(ip -4 addr show "$iface" 2>/dev/null | grep 'inet ' | awk '{print $2}' | tr '\n' ' ' | trim)
                [ -z "$ip_addr" ] && ip_addr="未分配"
                state=$(ip link show "$iface" 2>/dev/null | sed -n 's/.*state \([^ ]*\).*/\1/p')
                # DOWN / 未插线时 sysfs speed 本就无效，写「未知」容易被误读成采集失败
                speed="—"
                if [ -f "/sys/class/net/${iface}/speed" ]; then
                    speed=$(cat "/sys/class/net/${iface}/speed" 2>/dev/null)
                    if [ -n "$speed" ] && [ "$speed" -gt 0 ] 2>/dev/null; then
                        speed="${speed}Mb/s"
                    else
                        speed="—"
                    fi
                fi

                local model=""
                local pci_path="/sys/class/net/${iface}/device"
                if [ -L "$pci_path" ] && [ "$TOOL_LSPCI" -eq 1 ]; then
                    local pci_addr; pci_addr=$(basename "$(readlink "${pci_path}" 2>/dev/null)" 2>/dev/null)
                    if [ -n "$pci_addr" ]; then
                        model=$(lspci -s "$pci_addr" 2>/dev/null | sed 's/^[0-9a-f:. ()]* //')
                    fi
                fi
                model=$(short_pci_desc "$model")
                # lspci 查不到名称时只给 "Device 8848:1000"，标明是 PCI ID 更易懂
                case "$model" in
                    *"Device "*":"*)
                        local pid; pid=$(echo "$model" \
                            | grep -oE '[0-9a-fA-F]{4}:[0-9a-fA-F]{4}' | head -1)
                        [ -n "$pid" ] && model="未识别 PCI 设备 (${pid})" ;;
                esac
                if [ -z "$model" ]; then
                    # 非标准 PCI / SoC 集成网卡（如飞腾板载 stmmaceth）：/sys/class/net/X/device
                    # 指向 platform 设备而非 PCI 地址，lspci 查不到型号。不推断型号，只把内核
                    # 导出的驱动名原文列出，并明确标注「型号未提供」，避免「未知」被误读成采集失败。
                    local drv=""
                    local drv_link="/sys/class/net/${iface}/device/driver"
                    if [ -e "$drv_link" ] || [ -L "$drv_link" ]; then
                        drv=$(basename "$(readlink -f "$drv_link" 2>/dev/null)" 2>/dev/null)
                    fi
                    [ -z "$drv" ] && drv=$(sed -n 's/^DRIVER=//p' "/sys/class/net/${iface}/device/uevent" 2>/dev/null | head -1 | tr -d '\r\n')
                    if [ -n "$drv" ]; then
                        model="型号未提供（SoC/板载，内核驱动原文: ${drv}）"
                    else
                        model="未知"
                    fi
                fi
                # v5.26.1：链路健康并入同一格；速率已在上方 sysfs 列给出，跳过 ethtool 速率避免重复
                local lh=""; lh=$(nic_link_health "$iface" skip_speed)
                [ -n "$lh" ] && lh_rows=$((lh_rows + 1))
                local detail="${model} / ${state:-未知} / ${speed} / ${ip_addr}"
                [ -n "$lh" ] && detail="${detail} ｜ ${lh}"
                add_table_row "$iface" "$mac" "$detail"
            done <<< "$ifaces"
        fi
    else
        local ifaces2; ifaces2=$(ls /sys/class/net/ 2>/dev/null | grep -v lo)
        if [ -n "$ifaces2" ]; then
            for iface in $ifaces2; do
                is_virtual_iface "$iface" && continue
                iface_found=1
                local mac2=""
                [ -f "/sys/class/net/${iface}/address" ] && mac2=$(cat "/sys/class/net/${iface}/address" 2>/dev/null)
                local lh2=""; lh2=$(nic_link_health "$iface" skip_speed)
                [ -n "$lh2" ] && lh_rows=$((lh_rows + 1))
                add_table_row "$iface" "${mac2:-无}" "- ｜ ${lh2:-链路健康未提供}"
            done
        fi
    fi
    [ "$iface_found" -eq 0 ] && add_table_row "未检测到网卡接口" "" ""

    # v5.26.1：链路健康无数据时给一行说明，替代原先逐口重复的「ethtool 原文」行。
    if [ "$iface_found" -gt 0 ] && [ "$lh_rows" -eq 0 ]; then
        if command -v ethtool &>/dev/null; then
            add_row "链路健康说明" "ethtool 存在但未返回链路字段（接口可能被管理口独占或驱动不支持），详情列未追加链路信息"
        else
            add_row "链路健康说明" "未安装 ethtool，无法读取链路 / 双工 / 端口 / 支持模式（只读采集，不联网安装）"
        fi
    fi
}

# GPU：lspci 显示控制器 + nvidia-smi。nvidia-smi 的英文错误文本不是数据行，
# 必须跳过，否则会被 cut 成 9 个相同字段写进表格（历史 bug）
collect_gpu_info() {
    log_info "正在收集 GPU 信息..."
    add_section "六、GPU、驱动与软件版本"

    local gpu_found=0
    local nvidia_pci_addrs=""

    # ---- NVIDIA GPU (通过 nvidia-smi，最详细) ----
    if command -v nvidia-smi &>/dev/null; then
        local nvidia_output
        nvidia_output=$(nvidia-smi \
            --query-gpu=index,name,driver_version,memory.total,memory.used,memory.free,temperature.gpu,utilization.gpu,utilization.memory \
            --format=csv,noheader,nounits 2>/dev/null)
        # 驱动未装 / 无 NVIDIA 卡时，nvidia-smi 会输出一行错误文本，例如
        # "NVIDIA-SMI has failed because it couldn't communicate with ..."
        # 该文本含单引号且没有逗号：旧逻辑下 cut 会把整行原样吐给每个字段，
        # 既污染报表又让 xargs 刷屏。这里只保留"首字段是数字、至少 9 列"的真数据行。
        local valid_csv
        valid_csv=$(echo "$nvidia_output" | awk -F',' 'NF>=9 && $1 ~ /^[[:space:]]*[0-9]+[[:space:]]*$/')
        if [ -z "$valid_csv" ]; then
            log_info "nvidia-smi 未返回有效 GPU 数据（无 NVIDIA 设备或驱动未加载），跳过 NVIDIA 明细"
        fi
        if [ -n "$valid_csv" ]; then
            while IFS= read -r line; do
                [ -z "$line" ] && continue
                gpu_found=1
                local idx name driver mem_total mem_used mem_free temp gpu_util mem_util
                idx=$(echo "$line" | cut -d',' -f1 | trim)
                name=$(echo "$line" | cut -d',' -f2 | trim)
                driver=$(echo "$line" | cut -d',' -f3 | trim)
                mem_total=$(echo "$line" | cut -d',' -f4 | trim)
                mem_used=$(echo "$line" | cut -d',' -f5 | trim)
                mem_free=$(echo "$line" | cut -d',' -f6 | trim)
                temp=$(echo "$line" | cut -d',' -f7 | trim)
                gpu_util=$(echo "$line" | cut -d',' -f8 | trim)
                mem_util=$(echo "$line" | cut -d',' -f9 | trim)

                add_row "GPU ${idx} 型号" "$name"
                add_row "GPU ${idx} 类型" "NVIDIA"
                add_row "GPU ${idx} 驱动版本" "$driver"
                add_row "GPU ${idx} 显存总量" "${mem_total} MiB"
                add_row "GPU ${idx} 显存已用" "${mem_used} MiB (${mem_util}%)"
                add_row "GPU ${idx} 显存可用" "${mem_free} MiB"
                add_row "GPU ${idx} GPU 利用率" "${gpu_util}%"
                add_row "GPU ${idx} 温度" "${temp}°C"
                add_blank
            done <<< "$valid_csv"

            # 记录 NVIDIA GPU 的 PCI 地址，避免 lspci 重复检测
            if [ "$TOOL_LSPCI" -eq 1 ]; then
                nvidia_pci_addrs=$(lspci 2>/dev/null | grep -i NVIDIA | awk '{print $1}')
            fi
        fi
    fi

    # ---- 通过 lspci 检测 GPU（排除已由 nvidia-smi 报告的设备） ----
    if [ "$TOOL_LSPCI" -eq 1 ]; then
        local gpus; gpus=$(lspci 2>/dev/null | grep -iE 'VGA|3D|Display')
        # v5.24.8：精简系统缺 PCI ID 数据库时，lspci 只输出
        # "00:02.0 Class 0300: Device 8086:5912 (rev 04)"，没有 VGA/3D/Display
        # 字样，旧版会误报「未检测到 GPU」。class 0300=VGA、0302=3D 控制器，
        # 按 class code 原文识别（不推断厂商 / 型号），描述保持 lspci 原文。
        if [ -z "$gpus" ]; then
            gpus=$(lspci 2>/dev/null | grep -iE 'Class 0(300|302)[^:]*:')
        fi
        if [ -n "$gpus" ]; then
            while IFS= read -r line; do
                [ -z "$line" ] && continue
                local pci_addr; pci_addr=$(echo "$line" | awk '{print $1}')
                # 跳过已被 nvidia-smi 报告的 NVIDIA GPU
                if [ -n "$nvidia_pci_addrs" ] && echo "$nvidia_pci_addrs" | grep -q "$pci_addr"; then
                    continue
                fi
                gpu_found=1
                local gpu_desc; gpu_desc=$(echo "$line" | sed 's/^[0-9a-f:. ]* //')

                local gpu_type="其他/未识别"
                echo "$gpu_desc" | grep -qiE "(^|[^A-Za-z0-9])(NVIDIA)([^A-Za-z0-9]|$)" && gpu_type="NVIDIA"
                # BusyBox grep 不支持 \b，改用字符类 (^|[^A-Za-z0-9]) 模拟词边界。
                # 旧版 `grep -qi "AMD\|ATI\|Radeon"` 会命中 "Corporati**on**" 里的
                # "ATI"，导致任何未装 nvidia-smi 的 NVIDIA 卡在 lspci 回退路径上
                # 被误判成 AMD（RTX 3090 实测复现）。这里 AMD/ATI 加边界保护；
                # Radeon 本身含字符，单独一项也避免误匹配。
                echo "$gpu_desc" | grep -qiE "(^|[^A-Za-z0-9])(AMD|ATI|Radeon)([^A-Za-z0-9]|$)" && gpu_type="AMD"
                echo "$gpu_desc" | grep -qiE "(^|[^A-Za-z0-9])(Intel)([^A-Za-z0-9]|$)" && gpu_type="Intel"
                echo "$gpu_desc" | grep -qiE "Phytium|飞腾|X100|DC Controller" && gpu_type="飞腾/国产显示控制器"
                echo "$gpu_desc" | grep -qiE "Loongson|兆芯|海光|景嘉微|JM9|摩尔|芯瞳|格兰菲" && gpu_type="国产 GPU"
                # ASPEED 是服务器 BMC 板载显示芯片，lspci 原文常为 "ASPEED Graphics Family"，
                # 不属上面任何一类，旧版归入「其他/未识别」。按厂商原文识别为 BMC 管理显示控制器。
                echo "$gpu_desc" | grep -qiE "(^|[^A-Za-z0-9])(ASPEED)([^A-Za-z0-9]|$)" && gpu_type="ASPEED / BMC 管理显示芯片"

                add_row "GPU (${pci_addr})" "${gpu_type} · $(short_pci_desc "$gpu_desc")"
            done <<< "$gpus"
        fi
    fi

    # ---- 兜底：通过 /sys 检测 ----
    if [ "$gpu_found" -eq 0 ]; then
        local sys_gpus; sys_gpus=$(ls -d /sys/class/drm/card[0-9]* 2>/dev/null | head -5)
        if [ -n "$sys_gpus" ]; then
            for card in $sys_gpus; do
                gpu_found=1
                add_row "GPU ($(basename "$card"))" "通过 /sys 检测到"
            done
        fi
    fi

    [ "$gpu_found" -eq 0 ] && add_row "GPU 信息" "未检测到 GPU 设备"
}

# =============================================================================
# 驱动与软件版本：并入第六节，标题用「六、GPU、驱动与软件版本」点明合并范围
# 网卡驱动：ethtool -i（driver / version / firmware-version）→ sysfs driver 链接
#           → modinfo -F version / /sys/module/<mod>/version。
# 其他 PCI 驱动：/sys/bus/pci/devices/*/driver + class 分类，不依赖 lspci -k
#           （CentOS 6 老 pciutils 可能没有 -k）。
# 软件版本：本节先只放 sshd；以后要加 nginx / openssl 等，在 sshd 那行下面
#           照样 add_rowN（六列对齐）即可，无需改表格结构；与 --help-full 第 3 节一致。
# 坑：sshd -V 只有较新 OpenSSH 才支持，老系统（CentOS 6 的 5.3p1、
#     Kylin V10 的 8.2p1）会报 illegal option -- V，必须多级回退。
# =============================================================================

# 版本值归一：空 / unknown / N/A / 占位串统一成「未提供」，避免报表出现假值
norm_version() {
    local v; v=$(echo "$1" | trim)
    case "$v" in
        ''|unknown|Unknown|UNKNOWN|N/A|n/a|none|None|'0'|'0.0'|'-'|'—') echo "未提供" ;;
        *) echo "$v" ;;
    esac
}

# 取模块版本：sysfs 优先，其次 modinfo -F version。
# 很多内核内置驱动不声明 version 字段，此时显示「未提供」而非留空。
module_version() {
    local mod="$1" v=""
    [ -z "$mod" ] && { echo "未提供"; return 0; }
    if [ -r "/sys/module/${mod}/version" ]; then
        v=$(cat "/sys/module/${mod}/version" 2>/dev/null | head -1 | trim)
    fi
    if [ -z "$v" ] && command -v modinfo &>/dev/null; then
        v=$(modinfo -F version "$mod" 2>/dev/null | head -1 | trim)
    fi
    # 产物里出现过 "name:           xhci_hcd" 这类 modinfo 字段行被写进
    # 版本列。来源尚未定案（可能是精简 modinfo 忽略 -F、sysfs version
    # 文件被写成字段行、或某层包装脚本拼了全量输出），但候选来源的共同
    # 形态都是「含空白或冒号的元数据文本」，一律判为未提供即可兜住，
    # 不必先定案根因。版本号必须是「无空白、含数字」的单串。
    if [ -n "$v" ]; then
        if echo "$v" | grep -qiE '^[[:alpha:]_.-]+[[:space:]]*:' \
           || ! echo "$v" | grep -qE '^[A-Za-z0-9_.+-]+$' \
           || ! echo "$v" | grep -q '[0-9]'; then
            v=""
        fi
    fi
    norm_version "$v"
}

# sshd 版本：四级回退，返回 "版本|路径|来源"
# ① sshd -V ② 服务端二进制版本串 ③ ssh -V（同包客户端）④ rpm/dpkg 查询
sshd_version_info() {
    local path="" p out="" src="" ver=""
    for p in "$(command -v sshd 2>/dev/null)" /usr/sbin/sshd \
             /usr/local/sbin/sshd /usr/bin/sshd; do
        if [ -n "$p" ] && [ -x "$p" ]; then path="$p"; break; fi
    done
    if [ -n "$path" ]; then
        out=$("$path" -V 2>&1 | head -1 | trim)
        echo "$out" | grep -q 'OpenSSH_' && { ver="$out"; src="sshd -V"; }
    fi
    # 老版 sshd 不支持 -V，但服务端二进制自身带版本串；用 grep -a 直接读，
    # 比退到客户端版本号更准，也不依赖 strings（精简系统常没装 binutils）
    if [ -z "$ver" ] && [ -n "$path" ] && [ -r "$path" ]; then
        out=$(grep -a -m1 -oE 'OpenSSH_[0-9][^ ,";]*' "$path" 2>/dev/null | head -1 | trim)
        [ -n "$out" ] && { ver="$out"; src="sshd 二进制版本串 (grep -a)"; }
    fi
    if [ -z "$ver" ] && command -v ssh &>/dev/null; then
        out=$(ssh -V 2>&1 | head -1 | trim)
        echo "$out" | grep -q 'OpenSSH_' && {
            ver="$out"; src="ssh -V（同包客户端；若服务端单独升级过会不一致）"
        }
    fi
    if [ -z "$ver" ]; then
        # rpm 与 dpkg-query 都试：有的系统装了 rpm 但包却不归它管
        if command -v rpm &>/dev/null; then
            out=$(rpm -q --qf '%{VERSION}-%{RELEASE}' openssh-server 2>/dev/null | head -1 | trim)
            out=$(echo "$out" | sed 's/^openssh-server-//')
            case "$out" in
                ''|*'not installed'*|*'未安装'*) ;;
                *) ver="openssh-server ${out}"; src="rpm -q openssh-server" ;;
            esac
        fi
        if [ -z "$ver" ] && command -v dpkg-query &>/dev/null; then
            out=$(dpkg-query -W -f='${Version}' openssh-server 2>/dev/null | head -1 | trim)
            [ -n "$out" ] && { ver="openssh-server ${out}"; src="dpkg-query openssh-server"; }
        fi
    fi
    [ -z "$ver" ] && ver="未提供"
    [ -z "$src" ] && src="未获取到"
    printf '%s|%s|%s\n' "$ver" "$path" "$src"
}

# 按相邻相同驱动合并成一行：10 个同型号网口只占一行，符合紧凑偏好
merge_nic_records() {
    # 按「类型+驱动+版本+固件+来源」分组，不要求接口在枚举顺序里相邻。
    # 飞腾机器上 txgbe 与 ngbe 常交错出现，按相邻合并会把同一驱动拆成多行，
    # 且 "enp9s0f1 ~ enp13s0f1" 这种区间标签会让人误以为接口名连续。
    printf '%b' "$1" | awk -F'|' '
        NF < 6 { next }
        {
            key = $2 "|" $3 "|" $4 "|" $5 "|" $6
            if (!(key in seen)) { order[++n] = key; seen[key] = 1
                                  first[key] = $1; kind[key] = $2
                                  drv[key] = $3; ver[key] = $4
                                  fw[key] = $5; src[key] = $6 }
            cnt[key]++
        }
        END {
            for (i = 1; i <= n; i++) {
                k = order[i]
                label = (cnt[k] == 1) ? first[k] \
                        : first[k] " 等 " cnt[k] " 口"
                printf "%s|%s|%s|%s|%s|%s\n", label, kind[k], drv[k], \
                       ver[k], fw[k], src[k]
            }
        }
    '
}

merge_pci_records() {
    # 与 merge_nic_records 同款：按「类型+驱动+版本」全量分组，不要求相邻。
    # Intel 常见布局 xhci(00:14) / AHCI(00:17) / xhci(00:1a) 会让同一 xhci
    # 驱动被 AHCI 隔开；相邻合并会把它拆成两行「×1 设备」。
    printf '%b' "$1" | awk -F'|' '
        NF < 4 { next }
        {
            key = $1 "|" $2 "|" $3
            if (!(key in seen)) { order[++n] = key; seen[key] = 1
                                  first[key] = $4; kind[key] = $1
                                  drv[key] = $2; ver[key] = $3 }
            cnt[key]++
        }
        END {
            for (i = 1; i <= n; i++) {
                k = order[i]
                label = (cnt[k] == 1) ? first[k] \
                        : kind[k] " ×" cnt[k] " 设备"
                printf "%s|%s|%s|%s|—|sysfs PCI class + modinfo\n", \
                       label, kind[k], drv[k], ver[k]
            }
        }
    '
}

# v5.26.0：常用软件探测（是否存在 + 版本），只读、不联网、不安装。
# 参数：$1 显示名；$2.. 候选命令名（取第一个 command -v 命中的）。
# 返回一行 "版本|路径|来源"：未安装写「未安装」，装了但版本读不到写「已安装（版本未获取到）」。
sw_probe() {
    local label="$1"; shift
    local bin path="" out="" line="" src="" flag
    for bin in "$@"; do
        path=$(command -v "$bin" 2>/dev/null | head -1)
        [ -n "$path" ] && break
    done
    if [ -z "$path" ]; then
        printf '未安装|—|command -v 未找到 %s\n' "$label"
        return 0
    fi
    for flag in '--version' '-version' '-v' 'version'; do
        out=$("$path" "$flag" 2>&1 | head -5)
        line=$(echo "$out" | grep -E '[0-9]' \
               | grep -viE 'illegal|invalid|unrecognized|unknown option|usage:|not found|cannot open|error:' \
               | head -1 | trim)
        [ -n "$line" ] && { src="$bin $flag"; break; }
    done
    # go version 需要子命令（go --version 无输出）
    if [ -z "$line" ] && [ "$label" = "go" ]; then
        out=$("$path" version 2>&1 | head -3)
        line=$(echo "$out" | grep -E '[0-9]' | head -1 | trim)
        src="$bin version"
    fi
    [ -n "$line" ] && line=$(echo "$line" | cut -c1-120)
    [ -z "$line" ] && line="已安装（版本未获取到）"
    printf '%s|%s|%s\n' "$line" "$path" "$src"
}

collect_driver_versions() {
    log_info "正在收集驱动与软件版本..."
    add_hdrN "设备 / 接口" "类型" "驱动模块" "驱动 / 软件版本" "固件版本" "来源"

    # ---- 网卡 ----
    local ifaces="" rec="" iface drv ver fw ei mod src="" bus kind=""
    if [ "$TOOL_IP" -eq 1 ]; then
        # 与「五、网卡信息」保持一致：ip link 里的 eth0@if5 之类别名要去掉
        # @后缀，否则 ethtool -i "$iface" 拿不到驱动，两节接口集合也会对不上
        ifaces=$(ip link show 2>/dev/null | grep -E '^[0-9]+:' | grep -v 'lo:' \
                 | awk -F': ' '{print $2}' | cut -d'@' -f1 | awk '{print $1}')
    else
        ifaces=$(ls /sys/class/net/ 2>/dev/null | grep -v '^lo$')
    fi
    while IFS= read -r iface; do
        [ -z "$iface" ] && continue
        # CAN 总线不是以太网：网卡表已过滤，但驱动信息有价值，保留并单列类型
        case "$iface" in
            can[0-9]*|vcan*|slcan*) kind="CAN 总线" ;;
            *) is_virtual_iface "$iface" && continue; kind="网卡" ;;
        esac
        drv=""; ver=""; fw=""; src=""
        if command -v ethtool &>/dev/null; then
            ei=$(ethtool -i "$iface" 2>/dev/null)
            if [ -n "$ei" ]; then
                drv=$(echo "$ei" | sed -n 's/^driver: //p' | head -1 | trim)
                ver=$(echo "$ei" | sed -n 's/^version: //p' | head -1 | trim)
                fw=$(echo "$ei"  | sed -n 's/^firmware-version: //p' | head -1 | trim)
                bus=$(echo "$ei" | sed -n 's/^bus-info: //p' | head -1 | trim)
                [ -n "$drv" ] && src="ethtool -i"
            fi
        fi
        # ethtool 缺失 / 不支持时，从 sysfs 的 driver 软链接拿模块名
        if [ -z "$drv" ] && [ -e "/sys/class/net/${iface}/device/driver" ]; then
            mod=$(basename "$(readlink -f "/sys/class/net/${iface}/device/driver" 2>/dev/null)" 2>/dev/null)
            [ -n "$mod" ] && { drv="$mod"; src="sysfs + modinfo"; }
        fi
        drv=$(norm_version "$drv"); ver=$(norm_version "$ver")
        # ethtool 常给空 / unknown 的 version：再用模块元数据补一次
        if [ "$ver" = "未提供" ] && [ "$drv" != "未提供" ]; then
            local mv; mv=$(module_version "$drv")
            if [ "$mv" != "未提供" ]; then
                ver="$mv"; src="${src:+${src}; }modinfo"
            fi
        fi
        fw=$(norm_version "$fw"); [ "$fw" = "未提供" ] && fw="—"
        [ -z "$src" ] && src="未提供"
        rec="${rec}${iface}|${kind}|${drv}|${ver}|${fw}|${src}\n"
    done <<< "$ifaces"

    local line rows=0
    while IFS='|' read -r c1 c2 c3 c4 c5 c6; do
        [ -z "$c1" ] && continue
        add_rowN "$c1" "$c2" "$c3" "$c4" "$c5" "$c6"
        rows=$((rows + 1))
    done <<< "$(merge_nic_records "$rec")"

    # ---- 其他 PCI 设备：显示 / 存储 / USB 控制器（网卡 class 0x02 跳过，避免重复） ----
    rec=""
    local p cls kind addr
    for p in /sys/bus/pci/devices/*; do
        [ -e "$p/driver" ] || continue
        cls=$(cat "$p/class" 2>/dev/null)
        case "$cls" in
            0x03*)                                  kind="显示控制器" ;;
            0x0100*|0x0101*|0x0104*|0x0106*|0x0108*) kind="存储控制器" ;;
            0x0c03*)                                kind="USB 控制器" ;;
            *) continue ;;
        esac
        mod=$(basename "$(readlink -f "$p/driver" 2>/dev/null)" 2>/dev/null)
        [ -z "$mod" ] && continue
        ver=$(module_version "$mod")
        addr=$(basename "$p")
        rec="${rec}${kind}|${mod}|${ver}|${addr}\n"
    done
    while IFS='|' read -r c1 c2 c3 c4 c5 c6; do
        [ -z "$c1" ] && continue
        add_rowN "$c1" "$c2" "$c3" "$c4" "$c5" "$c6"
        rows=$((rows + 1))
    done <<< "$(merge_pci_records "$rec")"

    [ "$rows" -eq 0 ] && add_rowN "未检测到驱动信息" "—" "—" "—" "—" "—"

    # ---- 软件版本（先只放 sshd） ----
    # 软件行必须和驱动行一样用 add_rowN 六列对齐。旧实现用两列 add_row 把
    # 「版本 | 路径 | 来源」整串塞进一个跨 2~6 列的单元格，在六列表格里
    # 看起来像全挤在「类型」列，且后续软件无法复用列位。
    # 要加 nginx / openssl 等，照下面这行继续 add_rowN 即可，表格结构不用改。
    local sshd_info sver spath ssrc sshd_src_cell
    sshd_info=$(sshd_version_info)
    IFS='|' read -r sver spath ssrc <<< "$sshd_info"
    # 旧版无条件拼 "${ssrc:-未提供}（${sloc}）"，当 sshd 未安装时 ssrc="未获取到"
    # 且 spath 为空，最终呈现为 "未获取到（未提供）"，既冗余也误导。
    # 改成：有路径才加括号；source 列若也为空则直接给 "未获取到"。
    if [ -n "${spath}" ]; then
        sshd_src_cell="${ssrc:-未获取到}（${spath}）"
    else
        sshd_src_cell="${ssrc:-未获取到}"
    fi
    add_rowN "sshd (SSH 服务端)" "软件" "—" "${sver:-未提供}" "—" "${sshd_src_cell}"
    rows=$((rows + 1))

    # ---- v5.26.0：常用软件是否存在 + 版本（全部只读原文，读不到写「未安装/未提供」） ----
    # 每行六列与驱动表对齐：软件名 | 类型=软件 | — | 版本 | — | 来源（路径 + 取版本的命令）
    local sw_info sw_ver sw_path sw_src swp
    # 常规工具：command -v 命中即视为已安装，版本取 --version/-version/-v 原文
    local sw_specs="
docker|docker
docker-compose|docker-compose
java|java
javac|javac
nginx|nginx
mysql|mysql mariadb
redis|redis-server
php|php
python3|python3
node|node nodejs
go|go
git|git
gcc|gcc
"
    while IFS='|' read -r sw_label sw_bins; do
        [ -z "$sw_label" ] && continue
        sw_info=$(sw_probe "$sw_label" $sw_bins)
        IFS='|' read -r sw_ver sw_path sw_src <<< "$sw_info"
        if [ "$sw_ver" = "未安装" ]; then
            add_rowN "$sw_label" "软件" "—" "未安装" "—" "$sw_src"
        else
            # 版本单元格只放版本串（含路径会过长）；来源列写明路径与取值命令
            add_rowN "$sw_label" "软件" "—" "$sw_ver" "—" "${sw_src}｜${sw_path}"
        fi
        rows=$((rows + 1))
    done <<< "$sw_specs"

    # Tomcat 常以 catalina.sh 形式装在固定目录、不在 PATH：单独按常见路径探测
    sw_info=""
    for swp in "${CATALINA_HOME:-}/bin/catalina.sh" /usr/local/tomcat/bin/catalina.sh \
               /usr/local/tomcat-*/bin/catalina.sh /opt/tomcat/bin/catalina.sh \
               /opt/tomcat-*/bin/catalina.sh /usr/share/tomcat/bin/catalina.sh; do
        [ -x "$swp" ] || continue
        local tv; tv=$("$swp" version 2>&1 | grep -i 'Server version' | head -1 | cut -d: -f2- | trim)
        [ -z "$tv" ] && tv=$("$swp" version 2>&1 | grep -iE 'Tomcat Version|Apache Tomcat' | head -1 | cut -d: -f2- | trim)
        [ -n "$tv" ] && { sw_info="${tv}|${swp}|catalina.sh version"; break; }
    done
    if [ -n "$sw_info" ]; then
        IFS='|' read -r sw_ver sw_path sw_src <<< "$sw_info"
        add_rowN "tomcat (catalina.sh)" "软件" "—" "$sw_ver" "—" "${sw_src}｜${sw_path}"
    else
        # sw_probe 已探过 PATH 里的 catalina/catalina.sh；这里只补「常见目录也没有」
        if ! command -v catalina.sh &>/dev/null && ! command -v catalina &>/dev/null; then
            add_rowN "tomcat (catalina.sh)" "软件" "—" "未安装" "—" "PATH 与常见安装目录均未找到 catalina.sh"
            rows=$((rows + 1))
        fi
    fi
}

# =============================================================================
# 硬盘详细信息与性能测试
# =============================================================================
parse_size_mb() {
    local size="$1"
    # 去除空格
    size=$(echo "$size" | tr -d '[:space:]')
    # 提取数字部分（整数）
    local num=$(echo "$size" | sed -E 's/^([0-9]+).*/\1/')
    local unit=$(echo "$size" | sed -E 's/[0-9]+//I' | tr '[:lower:]' '[:upper:]')
    case "$unit" in
        G) echo $((num * 1024)) ;;
        M) echo "$num" ;;
        K) echo $(((num + 1023) / 1024)) ;;
        *) echo "$num" ;;
    esac
}

parse_dd_speed() {
    local output="$1"
    # 提取最后一行中的速率值（MB/s 或 GB/s）
    local speed
    speed=$(echo "$output" | tail -1 | grep -oE '[0-9]+\.?[0-9]*\s*(MB|GB|MiB|GiB)/s' | tail -1)
    [ -z "$speed" ] && speed=$(echo "$output" | tail -1 | grep -oE '[0-9]+\.?[0-9]*\s*(MB|GB|MiB|GiB)/秒' | tail -1)
    [ -z "$speed" ] && {
        # fallback: 从多行输出中提取最后一个速率值
        speed=$(echo "$output" | grep -oE '[0-9]+\.?[0-9]*\s*(MB|GB|MiB|GiB)/s' | tail -1)
    }
    echo "${speed:-未知}"
}

parse_fio_val() {
    local output="$1" field="$2"
    echo "$output" | grep -i "${field}=" | tail -1 | sed -E "s/.*${field}=([^,]*).*/\1/"
}

# fio normal 输出的延迟摘要在 `clat (usec): min=..., avg=234.56` 这种行里；
# 用 `lat.*usec` 宽松匹配会先命中百分位行，-A1 取到的下一行并不是摘要。
# 按 clat→lat→slat 优先级找真正的摘要行，抽 avg 值和单位。
parse_fio_lat() {
    local output="$1" k line v u
    for k in clat lat slat; do
        line=$(echo "$output" | grep -E "^[[:space:]]*${k} \((nsec|usec|msec|sec)\):" | head -1)
        [ -z "$line" ] && continue
        v=$(echo "$line" | sed -n 's/.*avg=\([0-9][0-9.]*\).*/\1/p')
        u=$(echo "$line" | sed -n 's/^[[:space:]]*[a-z]* (\([a-z]*\)):.*/\1/p')
        if [ -n "$v" ]; then
            echo "${v} ${u} (avg)"
            return 0
        fi
    done
    return 1
}

# 测试结果落表：空值或「未知」说明测试/解析失败，必须上抛计数，
# 不能静默写成空白单元格让人误以为测过且正常
# 性能项缺值只记警告：文件已正常交付、缺值文案也进了表，批量巡检不该
# 整台判死。硬错误（采集失败、写盘/建备份/加锁失败）仍走 record_error，
# main 末尾据此 exit 1 的语义不被稀释。
row_or_fail() {  # $1=表行标签  $2=测试结果  $3=失败上下文
    if [ -z "$2" ] || [ "$2" = "未知" ]; then
        record_warn "性能项未测成: ${3}"
        add_row "$1" "未测成（详见日志）"
    else
        add_row "$1" "$2"
    fi
}

# =============================================================================
# 硬盘分区与挂载信息（报表最后一节）
# 紧凑 6 列：分区 / 设备 | 大小 | 文件系统 | 挂载点 | 用量 | 标签 / UUID
# 「用量」压成 13G/44G (23%)，「标签/UUID」只占一列，NAME 用 ├─/└─ 树形。
# 列宽由 make_worksheet_xml 统一收紧，全部 6 列一屏可见。
# 三级数据源：① lsblk -P  ② lsblk 原样文本  ③ /proc/partitions + /proc/mounts
# =============================================================================
lsblk_pval() {
    local line="$1" key="$2"
    printf ' %s\n' "$line" \
        | sed -n 's/.* '"${key}"'="\([^"]*\)".*/\1/p' | head -1
}

partition_pttype() {
    local dev="/dev/$1" pt="$2"
    if [ -z "$pt" ] && command -v blkid &>/dev/null; then
        pt=$(blkid -p -o value -s PTTYPE "$dev" 2>/dev/null | head -1 | trim)
    fi
    if [ -z "$pt" ] && command -v parted &>/dev/null; then
        pt=$(parted -s "$dev" print 2>/dev/null \
             | grep -i 'Partition Table' | head -1 | cut -d: -f2- | trim)
    fi
    echo "${pt:-未提供}"
}

# 老版本 lsblk 没有 PKNAME 列时，按分区名反推父盘名
guess_parent_disk() {
    local n="$1"
    case "$n" in
        nvme*n*p[0-9]*|mmcblk*p[0-9]*) echo "${n%p*}" ;;
        *) echo "$n" | sed 's/[0-9][0-9]*$//' ;;
    esac
}

# 把 lsblk -P 的结构化行还原成 lsblk 默认 7 列（TSV，NAME 带树形前缀）
lsblk_to_tree_rows() {
    local data="$1"
    local -a L=() P=() D=()
    local line
    while IFS= read -r line; do [ -n "$line" ] && L+=("$line"); done <<< "$data"
    local n=${#L[@]}
    [ "$n" -eq 0 ] && return 0
    local i j k pk nm tp depth last prefix mj rmv sz rov mnt
    for ((i=0;i<n;i++)); do
        nm=$(lsblk_pval "${L[$i]}" NAME)
        tp=$(lsblk_pval "${L[$i]}" TYPE)
        pk=$(lsblk_pval "${L[$i]}" PKNAME)
        if [ -z "$pk" ] && { [ "$tp" = "part" ] || [ "$tp" = "lvm" ]; }; then
            pk=$(guess_parent_disk "$nm")
        fi
        P[$i]="$pk"
    done
    for ((i=0;i<n;i++)); do
        line="${L[$i]}"
        nm=$(lsblk_pval "$line" NAME)
        mj=$(lsblk_pval "$line" "MAJ:MIN")
        rmv=$(lsblk_pval "$line" RM);   [ -z "$rmv" ] && rmv="0"
        sz=$(lsblk_pval "$line" SIZE);  [ -z "$sz" ]  && sz="未知"
        rov=$(lsblk_pval "$line" RO);   [ -z "$rov" ] && rov="0"
        tp=$(lsblk_pval "$line" TYPE);  [ -z "$tp" ]  && tp="—"
        mnt=$(lsblk_pval "$line" MOUNTPOINT); [ -z "$mnt" ] && mnt="—"
        pk="${P[$i]}"
        depth=0
        if [ -n "$pk" ]; then
            for ((j=i-1;j>=0;j--)); do
                if [ "$(lsblk_pval "${L[$j]}" NAME)" = "$pk" ]; then
                    depth=$(( ${D[$j]:-0} + 1 )); break
                fi
            done
            [ "$depth" -eq 0 ] && depth=1
        fi
        D[$i]=$depth
        last=1
        for ((j=i+1;j<n;j++)); do
            [ "${P[$j]}" = "$pk" ] && { last=0; break; }
        done
        prefix=""
        if [ "$depth" -gt 0 ]; then
            for ((k=1;k<depth;k++)); do prefix="${prefix}   "; done
            [ "$last" -eq 1 ] && prefix="${prefix}└─" || prefix="${prefix}├─"
        fi
        printf '%s\t%s\t%s\t%s\t%s\t%s\t%s\n' \
            "${prefix}${nm}" "$mj" "$rmv" "$sz" "$rov" "$tp" "$mnt"
    done
}

fmt_size_kb() {
    echo "$1" | awk '{
        if      ($1>=1073741824) printf "%.1fT\n", $1/1073741824;
        else if ($1>=1048576)    printf "%.1fG\n", $1/1048576;
        else if ($1>=1024)       printf "%.0fM\n", $1/1024;
        else                     printf "%dK\n", $1;
    }' | sed 's/\.0\([TGM]\)$/\1/'
}

# 用量压成一行：13G/44G (23%)；未挂载或读不到给 —
partition_usage_short() {
    local mnt="$1" dfo=""
    if [ -z "$mnt" ] || [ "$mnt" = "—" ]; then
        echo "—"
        return
    fi
    [ "$mnt" = "[SWAP]" ] && { echo "交换分区"; return; }
    dfo=$(df -P -h "$mnt" 2>/dev/null | tail -1)
    [ -z "$dfo" ] && dfo=$(df -h "$mnt" 2>/dev/null | tail -1)
    if [ -n "$dfo" ]; then
        echo "$dfo" | awk '{print $3 "/" $4 " (" $5 ")"}'
    else
        echo "已挂载"
    fi
}

# 老 lsblk / /proc 兜底路径用 blkid 补文件系统、UUID、标签（一次调用）
# 输出以 | 分隔：FSTYPE|UUID|LABEL（与三个调用点的 IFS='|' 一致）
blkid_fields() {
    local dev="/dev/$1" be=""
    [ -b "$dev" ] || { printf '||\n'; return; }
    be=$(blkid -o export "$dev" 2>/dev/null)
    local bl
    bl=$(echo "$be" | grep '^LABEL=' | head -1 | cut -d= -f2- | trim)
    # v5.24.8：LABEL 为空回退 PARTLABEL（GPT 分区名），均为设备原文
    [ -z "$bl" ] && bl=$(echo "$be" | grep '^PARTLABEL=' | head -1 | cut -d= -f2- | trim)
    # 用 | 分隔而非 tab：bash read 以 tab 为 IFS 时会折叠连续 / 前导空字段，
    # 曾导致 "\t\tbios_load" 被读成首字段（文件系统列误显示 bios_load）。
    # UUID / 文件系统 / 标签值都不会含 |，改分隔符后空字段位置不再错位。
    printf '%s|%s|%s\n' \
        "$(echo "$be" | grep '^TYPE='    | head -1 | cut -d= -f2- | trim)" \
        "$(echo "$be" | grep '^UUID='    | head -1 | cut -d= -f2- | trim)" \
        "$bl"
}

# 标签与 UUID 合并成一格，尽量短；UUID 保留完整以便资产盘点
compact_tag() {
    local lb="$1" uu="$2" s=""
    [ -n "$lb" ] && s="$lb"
    if [ -n "$uu" ]; then
        [ -n "$s" ] && s="${s} / "
        s="${s}${uu}"
    fi
    echo "${s:-—}"
}

# 分区与挂载：lsblk -P 结构化 → lsblk 原样文本 + blkid → /proc 兜底；
# 输出紧凑 6 列树形表，用量只对已挂载项用 df 计算
collect_partition_info() {
    local no="${1:-七}"
    log_info "正在收集硬盘分区与挂载信息..."
    add_section "${no}、硬盘分区与挂载信息"
    add_hdrN "分区 / 设备" "大小" "文件系统" "挂载点" "用量 (已用/可用/率)" "标签 / UUID"

    local total=0 mounted=0 pttypes="" src="" out="" cols="" fslist=""
    local -a PL=() TN=() TSV=()
    local mode="" line t nm sz fs mnt uuid label pttype typ clean usage tag
    local bfs buu blb i

    if [ "$TOOL_LSBLK" -eq 1 ]; then
        # ① 结构化 -P：按列分级回退（老 util-linux 可能没有 PTTYPE / UUID / PKNAME）
        # 注意：lsblk -P 即使输出为空（系统上只剩 pmem 虚拟设备）也返回 rc=0，
        # 因此不能用 rc 判 -P 是否"被支持"，必须单独记一个 _p_ok 标志。
        local _p_ok=0
        for cols in \
            "NAME,MAJ:MIN,RM,SIZE,RO,TYPE,MOUNTPOINT,PKNAME,FSTYPE,UUID,LABEL,PARTLABEL,PTTYPE" \
            "NAME,MAJ:MIN,RM,SIZE,RO,TYPE,MOUNTPOINT,PKNAME,FSTYPE,UUID,LABEL,PARTLABEL" \
            "NAME,MAJ:MIN,RM,SIZE,RO,TYPE,MOUNTPOINT,PKNAME,FSTYPE,UUID,LABEL,PTTYPE" \
            "NAME,MAJ:MIN,RM,SIZE,RO,TYPE,MOUNTPOINT,PKNAME,FSTYPE,UUID,LABEL" \
            "NAME,MAJ:MIN,RM,SIZE,RO,TYPE,MOUNTPOINT,PKNAME,FSTYPE" \
            "NAME,MAJ:MIN,RM,SIZE,RO,TYPE,MOUNTPOINT,PKNAME" \
            "NAME,SIZE,TYPE,MOUNTPOINT,PKNAME"; do
            local _p_rc=0
            out=$(lsblk -P -n -o "$cols" 2>/dev/null) || _p_rc=$?
            if [ "$_p_rc" -eq 0 ]; then _p_ok=1; fi
            [ -n "$out" ] && break
        done
        if [ -n "$out" ]; then
            # 过滤内核虚拟盘：引号内以 loop/ram/.../pmem 开头且后接
            # [0-9p-]* 才算虚拟盘（NAME="pmem0" / NAME="pmem0p1" 都命中）。
            # 边界同时避免误伤 NAME="loopback0" 这类真实盘名。
            out=$(echo "$out" \
                | grep -vE 'NAME="(loop|ram|zram|dm-|dm|md|sr|fd|nbd|pmem)[0-9p-]*"')
        fi

        # ② 只有 -P 完全不被支持（_p_ok=0）才回退 plain。若 -P 成功但设备
        # 全是 loop/pmem 等虚拟盘，过滤后为空是正确结果，不应再回退（否则
        # plain 里 └─pmem0p1 会重新漏出来）。
        if [ "$_p_ok" -eq 1 ]; then
            src="lsblk -P（结构化）"
        else
            # plain 自带树形 ├─/└─ 前缀：只做过滤、不剥前缀，否则真实分区的
            # 树形字符会被一起删掉（CentOS 6 老 util-linux 走这条路径）。
            # ^[^A-Za-z0-9]* 吃掉树形字符仅用于匹配判断，grep -v 对不匹配的行
            # 原样输出，所以 ├─sda1 保留；└─pmem0p1 被过滤。
            # [0-9p-]*([[:space:]]|$) 边界不可省：否则 loopback0 / ramdisk_data
            # 这类以虚拟盘前缀开头的真实盘名会被误过滤。
            out=$(lsblk -n -o NAME,MAJ:MIN,RM,SIZE,RO,TYPE,MOUNTPOINT 2>/dev/null \
                  | grep -vE '^[^A-Za-z0-9]*(loop|ram|zram|dm-|dm|md|sr|fd|nbd|pmem)[0-9p-]*([[:space:]]|$)')
            src="lsblk 原样文本 + blkid"
        fi
    fi

    if [ -n "$out" ]; then
        if echo "$out" | head -1 | grep -q 'NAME="'; then
            mode="pairs"
            while IFS= read -r line; do [ -n "$line" ] && PL+=("$line"); done <<< "$out"
            while IFS= read -r t; do TN+=("$t"); done < <(lsblk_to_tree_rows "$out" | cut -f1)
        else
            mode="plain"
            while IFS= read -r t; do TSV+=("$t"); done < <(echo "$out" | awk '{
                nm=$1; sz=$4; tp=$6;
                mnt=""; for(i=7;i<=NF;i++) mnt=mnt (i>7?" ":"") $i;
                printf "%s\t%s\t%s\t%s\n", nm, sz, tp, mnt
            }')
        fi
    fi

    # 三段数据源共用同一个落表函数，保证列数与格式一致
    emit_part_row() {
        local nm="$1" sz="$2" fs="$3" mnt="$4" uuid="$5" label="$6" \
              clean="$7" typ="$8" pt="$9"
        [ -z "$nm" ] && return
        [ -z "$sz" ]  && sz="—"
        [ -z "$mnt" ] && mnt="—"
        # 整盘行没有文件系统，blkid 兜底有时会误报成 ext4，统一留空
        if [ "$typ" = "disk" ]; then
            fs=""; uuid=""; label=""
        fi
        [ -z "$fs" ] && fs="—"
        [ "$fs" != "—" ]  && fslist="${fslist}${fslist:+, }${fs}"
        [ "$mnt" != "—" ] && mounted=$((mounted + 1))
        usage=$(partition_usage_short "$mnt")
        tag=$(compact_tag "$label" "$uuid")
        if [ "$typ" = "disk" ]; then
            pttypes="${pttypes}${pttypes:+; }${clean}=$(partition_pttype "$clean" "$pt")"
        fi
        total=$((total + 1))
        add_rowN "$nm" "$sz" "$fs" "$mnt" "$usage" "$tag"
    }

    if [ "$mode" = "pairs" ]; then
        for ((i=0;i<${#PL[@]};i++)); do
            line="${PL[$i]}"
            nm="${TN[$i]:-}"
            clean=$(lsblk_pval "$line" NAME)
            typ=$(lsblk_pval "$line" TYPE)
            fs=$(lsblk_pval "$line" FSTYPE)
            uuid=$(lsblk_pval "$line" UUID)
            label=$(lsblk_pval "$line" LABEL)
            # v5.24.8：文件系统 LABEL 为空时回退到 PARTLABEL（GPT 分区名，
            # 如 boot/com/data），仍是设备原文、不推断；两列都在的列集才取得到。
            [ -z "$label" ] && label=$(lsblk_pval "$line" PARTLABEL)
            # 老 lsblk 不支持 FSTYPE/UUID 列（分级降到最小列集）时用 blkid 补
            if [ -z "$fs" ] && [ -z "$uuid" ] && [ "$typ" != "disk" ]; then
                IFS='|' read -r bfs buu blb <<< "$(blkid_fields "$clean")"
                fs="$bfs"; uuid="$buu"
                [ -z "$label" ] && label="$blb"
            fi
            emit_part_row "$nm" \
                "$(lsblk_pval "$line" SIZE)" "$fs" \
                "$(lsblk_pval "$line" MOUNTPOINT)" "$uuid" "$label" \
                "$clean" "$typ" "$(lsblk_pval "$line" PTTYPE)"
        done
    elif [ "$mode" = "plain" ]; then
        for t in "${TSV[@]}"; do
            IFS=$'\t' read -r nm sz typ mnt <<< "$t"
            clean=$(echo "$nm" | sed 's/^[^A-Za-z0-9]*//')
            IFS='|' read -r bfs buu blb <<< "$(blkid_fields "$clean")"
            emit_part_row "$nm" "$sz" "$bfs" "$mnt" "$buu" "$blb" "$clean" "$typ" ""
        done
    fi

    # ③ lsblk 不可用（未安装，或 -P / plain 都没给出有效条目）时，
    # 用 /proc/partitions + /proc/mounts 兜底（列表格式，无树形）。
    # 必须同时看 _p_ok：lsblk 可用、只是条目被虚拟盘过滤光时 total 也是 0，
    # 此时不能重复兜底，也不能把来源写成"无 lsblk"（描述失实）。
    if [ "$total" -eq 0 ] && [ "${_p_ok:-0}" -eq 0 ]; then
        src="/proc/partitions + /proc/mounts（lsblk 不可用或无有效条目）"
        local raw mj minor blocks dname sz2 mntline mnt2 typ2
        raw=$(awk 'NR>2 {print $1, $2, $3, $4}' /proc/partitions 2>/dev/null \
              | grep -vE ' (loop|ram|zram|dm-|md|sr|fd|nbd|pmem)')
        while read -r mj minor blocks dname; do
            [ -z "$dname" ] && continue
            sz2=$(fmt_size_kb "$blocks")
            mntline=$(grep -E "^/dev/${dname}[[:space:]]" /proc/mounts 2>/dev/null | head -1)
            mnt2=$(echo "$mntline" | awk '{print $2}')
            typ2="part"; [ -d "/sys/block/${dname}" ] && typ2="disk"
            IFS='|' read -r bfs buu blb <<< "$(blkid_fields "$dname")"
            [ -z "$bfs" ] && bfs=$(echo "$mntline" | awk '{print $3}')
            emit_part_row "$dname" "$sz2" "$bfs" "$mnt2" "$buu" "$blb" "$dname" "$typ2" ""
        done <<< "$raw"
    fi

    [ "$total" -eq 0 ] && add_rowN "未检测到分区" "" "" "" "" ""
    local fs_uniq=""
    if [ -n "$fslist" ]; then
        fs_uniq=$(echo "$fslist" | tr ',' '\n' | sed 's/^[[:space:]]*//' \
                  | grep -v '^$' | sort -u | tr '\n' ',' \
                  | sed 's/,$//; s/,/, /g' | trim)
    fi
    # 汇总压成两行，不再堆一长串说明行
    add_row "分区汇总" "共 ${total} 条 / 已挂载 ${mounted} 个 / 文件系统 ${fs_uniq:-未识别} / 分区表 ${pttypes:-未提供}"
    add_row "数据来源" "${src}；用量取自 df -P -h（仅已挂载项）；已排除 loop/ram/zram 等虚拟设备"
}

# -d 详细段：sysfs 块设备参数 + SMART 摘要 + hdparm/dd/fio/ioping 性能测试。
# SMART 完整表格在「四、硬盘与 SMART 通电信息」，这里只给摘要与固件/扇区计数等独有项
# 中文章节序号：不带 -d 时分区表是「七」；带 N 块盘时性能测试从「七」
# 起顺延 N 个，分区表紧随其后。表外用阿拉伯数字兜底，避免超出数组越界。
cn_section_no() {
    local idx="${1:-0}"
    local -a cn=(七 八 九 十 十一 十二 十三 十四 十五 十六 十七 十八 十九 二十)
    [ "$idx" -lt 0 ] && idx=0
    if [ "$idx" -lt "${#cn[@]}" ]; then echo "${cn[$idx]}"
    else echo "$((7 + idx))"; fi
}

collect_disk_perf_info() {
    local disk="$1" sec_no="${2:-七}"
    local dn; dn=$(basename "$disk")
    log_info "正在收集硬盘详细信息并进行性能测试: ${disk}"

    # 检查磁盘设备
    if [ ! -b "$disk" ]; then
        record_error "磁盘设备不存在或不是块设备: ${disk}"
        add_section "${sec_no}、硬盘详细信息与性能测试"
        add_row "状态" "磁盘设备检查失败: ${disk}"
        return 1
    fi

    # 检查测试目录
    if [ ! -d "$TEST_FILE_DIR" ] || [ ! -w "$TEST_FILE_DIR" ]; then
        record_error "测试目录不存在或不可写: ${TEST_FILE_DIR}"
        add_section "${sec_no}、硬盘详细信息与性能测试"
        add_row "状态" "测试目录检查失败: ${TEST_FILE_DIR}"
        return 1
    fi

    add_section "${sec_no}、硬盘详细信息与性能测试 - ${disk}"
    add_row "测试开始时间" "$(date '+%Y-%m-%d %H:%M:%S')"
    add_blank

    local test_size_mb; test_size_mb=$(parse_size_mb "$DISK_TEST_SIZE")
    local dd_count=$test_size_mb
    local missing_tools=""
    local used_tools="sysfs + blockdev"
    local err0=$ERROR_COUNT warn0=$WARN_COUNT
    local write_ok=1

    # 空间校验：写测试要在 TEST_FILE_DIR 预留约 test_size_mb 的空间，
    # 空间不足还继续跑会把分区写满，撑爆系统；读测试只读被测盘，不受影响
    local avail_kb
    avail_kb=$(df -Pk "$TEST_FILE_DIR" 2>/dev/null | awk 'NR==2{print $4}')
    if [ -n "$avail_kb" ] && [ "$avail_kb" -lt $((test_size_mb * 1024)) ] 2>/dev/null; then
        write_ok=0
        record_warn "测试目录剩余空间不足: ${TEST_FILE_DIR} 可用 $((avail_kb / 1024))M < ${DISK_TEST_SIZE}，跳过全部写测试"
    fi

    # 落盘校验：-p 目录可能落在 tmpfs/根盘上，与 -d 被测盘不是同一块，
    # 测出的「写速度」是内存或另一块盘的速度，必须在结果里标出来
    if [ "$write_ok" -eq 1 ]; then
        local wsrc wname path_note=""
        wsrc=$(df -P "$TEST_FILE_DIR" 2>/dev/null | awk 'NR==2{print $1}')
        wname=$(basename "$wsrc" 2>/dev/null)
        case "$wsrc" in
            /dev/*)
                if [ ! -b "$wsrc" ]; then
                    path_note="落盘设备 ${wsrc} 不存在，写入速度仅供参考"
                else
                    # PKNAME 逐级回溯到整盘根（sda1→sda），与 -d 的设备名比对；
                    # 老 util-linux 无 PKNAME 列时 lsblk 失败，回溯不到就跳过比对
                    local cur="$wname" parent="" hops=0
                    while [ -n "$cur" ] && [ "$hops" -lt 5 ]; do
                        parent=$(lsblk -n -o PKNAME "/dev/$cur" 2>/dev/null | head -1 | trim)
                        hops=$((hops + 1))
                        [ -z "$parent" ] && break
                        cur="$parent"
                    done
                    if { [ -n "$parent" ] || [ -e "/sys/block/$cur" ]; } && [ "$cur" != "$dn" ]; then
                        path_note="目录落盘 ${wname} ≠ 被测 ${dn}，写速度不可比"
                    fi
                fi
                ;;
            *)
                [ -n "$wsrc" ] && path_note="测试目录不在块设备上（${wsrc}），写入速度可能是内存/网络盘，不代表 ${dn}"
                ;;
        esac
        # 三种落盘提示统一用 [INFO] 并各写一行 Excel：这是「写速度可比性
        # 说明」，不是采集失败。原先三处 log_warn 不计数、record_warn 才
        # 计数，会让 -d 场景出现 [WARN] 行数 > 汇总计数，破坏口径不变式。
        if [ -n "$path_note" ]; then
            log_info "写入测试路径提示: ${path_note}"
            add_row "写入测试路径提示" "$path_note"
        fi
    fi

    # ==========================================================================
    # A. 磁盘基础参数
    # ==========================================================================
    add_row "磁盘设备" "$disk"

    local size_bytes="" rotational="" scheduler="" sector_size="" read_ahead=""
    local nr_requests="" max_sectors_kb="" phys_block_size="" log_block_size="" discard=""
    local device_vendor="" device_model=""
    [ -f "/sys/block/${dn}/size" ]                     && size_bytes=$(( $(cat "/sys/block/${dn}/size" 2>/dev/null) * 512 ))
    [ -f "/sys/block/${dn}/queue/rotational" ]         && rotational=$(cat "/sys/block/${dn}/queue/rotational" 2>/dev/null)
    [ -f "/sys/block/${dn}/queue/scheduler" ]          && scheduler=$(cat "/sys/block/${dn}/queue/scheduler" 2>/dev/null | sed 's/.*\[\([^]]*\)\].*/\1/')
    [ -f "/sys/block/${dn}/queue/hw_sector_size" ]     && sector_size=$(cat "/sys/block/${dn}/queue/hw_sector_size" 2>/dev/null)
    [ -f "/sys/block/${dn}/queue/read_ahead_kb" ]      && read_ahead=$(cat "/sys/block/${dn}/queue/read_ahead_kb" 2>/dev/null)
    [ -f "/sys/block/${dn}/queue/nr_requests" ]        && nr_requests=$(cat "/sys/block/${dn}/queue/nr_requests" 2>/dev/null)
    [ -f "/sys/block/${dn}/queue/max_sectors_kb" ]     && max_sectors_kb=$(cat "/sys/block/${dn}/queue/max_sectors_kb" 2>/dev/null)
    [ -f "/sys/block/${dn}/queue/physical_block_size" ] && phys_block_size=$(cat "/sys/block/${dn}/queue/physical_block_size" 2>/dev/null)
    [ -f "/sys/block/${dn}/queue/logical_block_size" ]  && log_block_size=$(cat "/sys/block/${dn}/queue/logical_block_size" 2>/dev/null)
    [ -f "/sys/block/${dn}/queue/discard_max_bytes" ]   && discard=$(cat "/sys/block/${dn}/queue/discard_max_bytes" 2>/dev/null)
    [ -f "/sys/block/${dn}/device/vendor" ] && device_vendor=$(cat "/sys/block/${dn}/device/vendor" 2>/dev/null | trim)
    [ -f "/sys/block/${dn}/device/model" ]  && device_model=$(cat "/sys/block/${dn}/device/model" 2>/dev/null | trim)

    if command -v blockdev &>/dev/null; then
        [ -z "$sector_size" ] && sector_size=$(blockdev --getbsz "$disk" 2>/dev/null)
        if [ -z "$read_ahead" ]; then
            local ra_sectors; ra_sectors=$(blockdev --getra "$disk" 2>/dev/null)
            [ -n "$ra_sectors" ] && read_ahead=$(( ra_sectors * 512 / 1024 ))
        fi
    fi

    # 容量优先取 lsblk，与「四、硬盘与 SMART 通电信息」同口径：sysfs size*512 再 numfmt 会得到
    # 932G，而 lsblk 给 931.5G，同一块盘在两节里数字不一致会让人以为换过盘。
    local size_hr=""
    if [ "$TOOL_LSBLK" -eq 1 ]; then
        size_hr=$(lsblk -n -d -o SIZE "$disk" 2>/dev/null | head -1 | trim)
    fi
    if [ -z "$size_hr" ] && [ -n "$size_bytes" ] && [ "$size_bytes" -gt 0 ] 2>/dev/null; then
        if command -v numfmt &>/dev/null; then
            size_hr=$(numfmt --to=iec "$size_bytes" 2>/dev/null)
        else
            size_hr="$(( size_bytes / 1024 / 1024 / 1024 ))G"
        fi
    fi
    [ -n "$size_hr" ] && add_row "磁盘容量" "$size_hr"

    local dtype="SSD"; [ "$rotational" = "1" ] && dtype="HDD (机械)"
    add_row "磁盘类型" "$dtype"

    # sysfs device/vendor 常是 "ATA"（传输层标识，不是品牌）；device/model 还会被
    # 截断（真机出现过 "HGST HUS722T1TAL" 少了尾部 A604）。优先用 smartctl -i 的
    # 型号一律显示设备报告原文（lsblk MODEL / smartctl Device Model / sysfs），
    # 不再拼任何按型号前缀推断出来的中文品牌，避免国产盘被张冠李戴。
    local full_model="$device_model" si_m sm lm
    # lsblk MODEL 多数系统给完整型号（无 smartctl 时用它兜底，避免 sysfs 截断值）
    if [ "$TOOL_LSBLK" -eq 1 ]; then
        lm=$(lsblk -n -d -o MODEL "$disk" 2>/dev/null | head -1 | trim)
        [ -n "$lm" ] && full_model="$lm"
    fi
    if [ "$SMART_BACKEND" = "smartctl" ] && [ -n "${SMARTCTL_BIN:-}" ]; then
        si_m=$("$SMARTCTL_BIN" -i "$disk" 2>/dev/null)
        sm=$(echo "$si_m" | grep -iE '^(Device Model|Model Number|Product):' \
             | head -1 | cut -d: -f2- | trim)
        [ -n "$sm" ] && full_model="$sm"
    fi
    if [ -n "$full_model" ] && [ "$full_model" != "MODEL" ]; then
        add_row "型号（设备原文）" "$full_model"
    fi
    # 7 个 sysfs 参数原来是 7 行，全是短值，占了大半屏。按语义并成 3 行，
    # 值列横跨 5 列，一行放得下，字段一个不少。
    local io_line="调度器 ${scheduler:-未知} / 队列 ${nr_requests:-未知}"
    [ -n "$max_sectors_kb" ] && io_line="${io_line} / 最大 IO ${max_sectors_kb} KB"
    add_row "IO 参数" "$io_line"
    add_row "扇区大小" "物理 ${phys_block_size:-${sector_size:-未知}} / 逻辑 ${log_block_size:-${sector_size:-未知}} 字节"
    local discard_str="不支持"
    [ -n "$discard" ] && [ "$discard" != "0" ] && discard_str="支持"
    add_row "预读 / TRIM" "${read_ahead:-未知} KB / ${discard_str}"
    add_blank

    # ==========================================================================
    # B. SMART / 设备信息（统一后端，支持免安装原生 ioctl 探针）
    # ==========================================================================
    add_smart_detail_rows "$disk"
    case "$SMART_BACKEND" in
        smartctl) used_tools="${used_tools} + smartctl" ;;
        native)   used_tools="${used_tools} + 原生ioctl探针(免安装)" ;;
        none)     missing_tools="$missing_tools smartmontools" ;;
    esac

    # udevadm 设备路径信息
    if command -v udevadm &>/dev/null; then
        local udev_info; udev_info=$(udevadm info --query=all --name="$disk" 2>/dev/null)
        if [ -n "$udev_info" ]; then
            local id_type wwn dev_id=""
            id_type=$(echo "$udev_info" | grep "ID_ATA_ROTATION_RATE_RPM=" | cut -d= -f2- | head -1)
            wwn=$(echo "$udev_info"     | grep "ID_WWN=" | cut -d= -f2- | head -1)
            [ -n "$id_type" ] && [ "$id_type" != "0" ] && dev_id="转速 ${id_type} RPM"
            [ -n "$wwn" ] && dev_id="${dev_id}${dev_id:+ / }WWN ${wwn}"
            [ -n "$dev_id" ] && add_row "设备标识" "$dev_id"
        fi
    fi

    # ==========================================================================
    # C. hdparm 缓存/缓冲读取测试
    # ==========================================================================
    if command -v hdparm &>/dev/null; then
        log_info "  [hdparm] 正在测试 ${disk} 读取速度..."
        local hdparm_out; hdparm_out=$(hdparm -tT "$disk" 2>/dev/null)
        if [ -n "$hdparm_out" ]; then
            local cached_read buffered_read
            cached_read=$(echo "$hdparm_out"  | grep "Timing cached reads" | sed 's/^[[:space:]]*Timing cached reads:[[:space:]]*//')
            buffered_read=$(echo "$hdparm_out" | grep "Timing buffered disk reads" | sed 's/^[[:space:]]*Timing buffered disk reads:[[:space:]]*//')
            [ -n "$cached_read" ]   && add_row "hdparm 缓存读取" "$cached_read"
            [ -n "$buffered_read" ] && add_row "hdparm 缓冲读取" "$buffered_read"
            used_tools="${used_tools} + hdparm"
        else
            add_row "hdparm 测试" "无输出（可能需要 root 权限）"
        fi
        add_blank
    fi

    # ==========================================================================
    # D. dd 顺序读取测试
    # ==========================================================================
    log_info "  [dd] 读取测试中..."
    # coreutils <8.24 的 dd 不认识 status= 会直接报错退出，先探测能力
    local dd_status_args=""
    dd --help 2>&1 | grep -q 'status=' && dd_status_args="status=progress"
    local dd_read_out dd_read_speed
    # 不加引号是故意的：0 或 2 个词都必须原样展开为 0/2 个参数
    dd_read_out=$(dd if="$disk" of=/dev/null bs=1M count="$dd_count" iflag=direct $dd_status_args 2>&1)
    dd_read_speed=$(parse_dd_speed "$dd_read_out")
    row_or_fail "dd 顺序读取 (bs=1M)" "$dd_read_speed" "dd 读取 ${disk}: $(echo "$dd_read_out" | tail -1)"
    used_tools="${used_tools} + dd"
    add_blank

    # ==========================================================================
    # E. dd 顺序写入测试
    # ==========================================================================
    log_info "  [dd] 写入测试中..."
    # mktemp O_EXCL：固定名 + $$ 存在被同目录低权用户预埋符号链接劫持的窗口
    local test_file=""
    if [ "$write_ok" -eq 1 ]; then
        test_file=$(mktemp "${TEST_FILE_DIR}/.disk_write_test_XXXXXX" 2>/dev/null)
        if [ -z "$test_file" ]; then
            write_ok=0
            record_error "无法在 ${TEST_FILE_DIR} 创建写测试文件，跳过后续写测试"
        else
            # 注册到全局 trap 变量，让 EXIT/INT/TERM 时 cleanup_smart_runtime
            # 可以把大文件清掉（默认 DISK_TEST_SIZE 可达 10G+，Ctrl-C 会残留）
            PERF_TEST_FILE="$test_file"
        fi
    fi
    if [ -z "$test_file" ]; then
        add_row "dd 顺序写入 (bs=1M)" "跳过（写入测试不可用）"
    else
        local dd_write_out dd_write_speed
        dd_write_out=$(dd if=/dev/zero of="$test_file" bs=1M count="$dd_count" oflag=direct conv=fdatasync $dd_status_args 2>&1)
        dd_write_speed=$(parse_dd_speed "$dd_write_out")
        row_or_fail "dd 顺序写入 (bs=1M)" "$dd_write_speed" "dd 写入 ${test_file}: $(echo "$dd_write_out" | tail -1)"
        rm -f "$test_file" 2>/dev/null
        # 清理后立刻 unset，避免 trap 里重复尝试删除已不存在的路径
        unset PERF_TEST_FILE
    fi
    add_blank

    # ==========================================================================
    # F. fio 综合基准测试
    # ==========================================================================
    if command -v fio &>/dev/null; then
        local fio_out
        used_tools="${used_tools} + fio"

        log_info "  [fio] 正在测试顺序读取 (seq read, ${DISK_TEST_SIZE})..."
        fio_out=$(fio --name=seq_read --filename="$disk" --direct=1 \
            --rw=read --bs=1M --size="$DISK_TEST_SIZE" --runtime=30 \
            --time_based --output-format=normal 2>&1)
        local fio_ctx; fio_ctx=$(echo "$fio_out" | grep -iE 'error|fail' | tail -1)
        row_or_fail "fio 顺序读取带宽"  "$(parse_fio_val "$fio_out" 'BW')" "fio seq_read: ${fio_ctx:-带宽值为空}"
        row_or_fail "fio 顺序读取 IOPS" "$(parse_fio_val "$fio_out" 'IOPS')" "fio seq_read: ${fio_ctx:-IOPS 值为空}"
        add_blank

        # mktemp O_EXCL 防同目录预埋符号链接；写测试统一受 write_ok 开关控制
        local test_file2=""
        if [ "$write_ok" -eq 1 ]; then
            test_file2=$(mktemp "${TEST_FILE_DIR}/.fio_seq_write_XXXXXX" 2>/dev/null)
            [ -z "$test_file2" ] && record_error "无法在 ${TEST_FILE_DIR} 创建 fio 顺序写测试文件"
        fi
        if [ -z "$test_file2" ]; then
            add_row "fio 顺序写入" "跳过（写入测试不可用）"
            add_blank
        else
            # 注册到 trap，Ctrl-C/TERM 时清理 fio 写入文件（同样可达 10G+）
            PERF_TEST_FILE="$test_file2"
            log_info "  [fio] 正在测试顺序写入 (seq write, ${DISK_TEST_SIZE})..."
            fio_out=$(fio --name=seq_write --filename="$test_file2" --direct=1 \
                --size="$DISK_TEST_SIZE" --rw=write --bs=1M --runtime=30 \
                --time_based --output-format=normal --fallocate=none 2>&1)
            fio_ctx=$(echo "$fio_out" | grep -iE 'error|fail' | tail -1)
            row_or_fail "fio 顺序写入带宽"  "$(parse_fio_val "$fio_out" 'BW')" "fio seq_write: ${fio_ctx:-带宽值为空}"
            row_or_fail "fio 顺序写入 IOPS" "$(parse_fio_val "$fio_out" 'IOPS')" "fio seq_write: ${fio_ctx:-IOPS 值为空}"
            rm -f "$test_file2" 2>/dev/null
            unset PERF_TEST_FILE
            add_blank
        fi

        log_info "  [fio] 正在测试 4K 随机读取 (randread, ${DISK_TEST_SIZE})..."
        fio_out=$(fio --name=rand_read --filename="$disk" --direct=1 \
            --rw=randread --bs=4k --size="$DISK_TEST_SIZE" --iodepth=64 \
            --runtime=20 --time_based --output-format=normal 2>&1)
        fio_ctx=$(echo "$fio_out" | grep -iE 'error|fail' | tail -1)
        row_or_fail "fio 4K 随机读取带宽"  "$(parse_fio_val "$fio_out" 'BW')" "fio rand_read: ${fio_ctx:-带宽值为空}"
        row_or_fail "fio 4K 随机读取 IOPS" "$(parse_fio_val "$fio_out" 'IOPS')" "fio rand_read: ${fio_ctx:-IOPS 值为空}"
        local lat; lat=$(parse_fio_lat "$fio_out")
        row_or_fail "fio 4K 随机读取延迟" "$lat" "fio rand_read: ${fio_ctx:-延迟行缺失}"
        add_blank

        local test_file3=""
        if [ "$write_ok" -eq 1 ]; then
            test_file3=$(mktemp "${TEST_FILE_DIR}/.fio_rand_write_XXXXXX" 2>/dev/null)
            [ -z "$test_file3" ] && record_error "无法在 ${TEST_FILE_DIR} 创建 fio 随机写测试文件"
        fi
        if [ -z "$test_file3" ]; then
            add_row "fio 4K 随机写入" "跳过（写入测试不可用）"
            add_blank
        else
            # 注册到 trap，Ctrl-C/TERM 时清理 fio 随机写文件
            PERF_TEST_FILE="$test_file3"
            log_info "  [fio] 正在测试 4K 随机写入 (randwrite, ${DISK_TEST_SIZE})..."
            fio_out=$(fio --name=rand_write --filename="$test_file3" \
                --size="$DISK_TEST_SIZE" --rw=randwrite --bs=4k --direct=1 --iodepth=64 \
                --runtime=20 --time_based --output-format=normal --fallocate=none 2>&1)
            fio_ctx=$(echo "$fio_out" | grep -iE 'error|fail' | tail -1)
            row_or_fail "fio 4K 随机写入带宽"  "$(parse_fio_val "$fio_out" 'BW')" "fio rand_write: ${fio_ctx:-带宽值为空}"
            row_or_fail "fio 4K 随机写入 IOPS" "$(parse_fio_val "$fio_out" 'IOPS')" "fio rand_write: ${fio_ctx:-IOPS 值为空}"
            lat=$(parse_fio_lat "$fio_out")
            row_or_fail "fio 4K 随机写入延迟" "$lat" "fio rand_write: ${fio_ctx:-延迟行缺失}"
            rm -f "$test_file3" 2>/dev/null
            unset PERF_TEST_FILE
            add_blank
        fi
    else
        add_row "fio 基准测试" "fio 未安装 — 无法测试 IOPS/延迟/随机读写性能"
        missing_tools="$missing_tools fio"
        add_blank
    fi

    # ==========================================================================
    # G. ioping 延迟测试
    # ==========================================================================
    if command -v ioping &>/dev/null; then
        log_info "  [ioping] 正在测试 ${disk} IO 延迟..."
        local ioping_out ioping_res
        ioping_out=$(ioping -c 10 "$disk" 2>&1)
        ioping_res=$(echo "$ioping_out" | grep "avg" | sed 's/.*avg=\([^ ]*\).*/\1/')
        row_or_fail "ioping 读取延迟" "$ioping_res" "ioping 读取 ${disk}: $(echo "$ioping_out" | tail -1)"

        # mktemp O_EXCL 防预埋符号链接；写测试受 write_ok 开关控制
        local ioping_w_file=""
        if [ "$write_ok" -eq 1 ]; then
            ioping_w_file=$(mktemp "${TEST_FILE_DIR}/.ioping_write_XXXXXX" 2>/dev/null)
            [ -z "$ioping_w_file" ] && record_error "无法在 ${TEST_FILE_DIR} 创建 ioping 写测试文件"
        fi
        if [ -z "$ioping_w_file" ]; then
            add_row "ioping 写入延迟" "跳过（写入测试不可用）"
        else
            # 注册到 trap，Ctrl-C/TERM 时清理 ioping 写入文件
            PERF_TEST_FILE="$ioping_w_file"
            ioping_out=$(ioping -c 10 -W "$ioping_w_file" 2>&1)
            ioping_res=$(echo "$ioping_out" | grep "avg" | sed 's/.*avg=\([^ ]*\).*/\1/')
            row_or_fail "ioping 写入延迟" "$ioping_res" "ioping 写入: $(echo "$ioping_out" | tail -1)"
            rm -f "$ioping_w_file" 2>/dev/null
            unset PERF_TEST_FILE
        fi
        used_tools="${used_tools} + ioping"
        add_blank
    else
        add_row "ioping 延迟测试" "ioping 未安装 — 无法测试 IO 延迟"
        missing_tools="$missing_tools ioping"
        add_blank
    fi

    if [ "$ERROR_COUNT" -gt "$err0" ]; then
        add_footer "测试结束（有硬错误，见日志） | 测试数据大小: ${DISK_TEST_SIZE} | 工具: ${used_tools}"
    elif [ "$WARN_COUNT" -gt "$warn0" ]; then
        add_footer "测试完成（部分项目未测成，见上方「未测成/跳过」行） | 测试数据大小: ${DISK_TEST_SIZE} | 工具: ${used_tools}"
    else
        add_footer "测试完成 | 测试数据大小: ${DISK_TEST_SIZE} | 工具: ${used_tools}"
    fi

    # 缺失工具提示：离线机器上 apt/yum 根本装不了，给「可忽略」的明确结论，
    # 不要打印一串在气隙环境里无法执行的安装命令。
    if [ -n "$missing_tools" ]; then
        local mt; mt=$(echo "$missing_tools" | tr ' ' '\n' | grep -v '^$' | tr '\n' ' ' | trim)
        echo ""
        log_info "可选性能测试工具未安装（不影响导出与 SMART 采集）: ${mt}"
        log_info "离线批量场景可忽略；如需 IOPS/延迟，请在有软件源的机器补齐或随包携带"
        echo ""
    fi
}

# =============================================================================
# XLS 文件生成
# =============================================================================
make_xls_styles() {
    cat << 'XLSSTYLE'
  <Styles>
    <Style ss:ID="Default" ss:Name="Normal">
      <Font ss:Size="10" ss:FontName="Calibri"/>
    </Style>
    <Style ss:ID="title">
      <Font ss:Bold="1" ss:Size="14" ss:Color="#1F4E79"/>
    </Style>
    <Style ss:ID="section">
      <Font ss:Bold="1" ss:Size="10"/>
      <Interior ss:Color="#D6E4F0" ss:Pattern="Solid"/>
      <Borders>
        <Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/>
      </Borders>
    </Style>
    <Style ss:ID="label">
      <Font ss:Bold="1" ss:Size="10"/>
      <Alignment ss:Vertical="Top" ss:WrapText="1"/>
      <Borders>
        <Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/>
        <Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/>
        <Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/>
        <Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/>
      </Borders>
    </Style>
    <Style ss:ID="value">
      <Font ss:Size="10"/>
      <Alignment ss:Vertical="Top" ss:WrapText="1"/>
      <Borders>
        <Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/>
        <Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/>
        <Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/>
        <Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/>
      </Borders>
    </Style>
  </Styles>
XLSSTYLE
}


# 追加前确保目标文件含脚本依赖的 4 个 Style 定义：外部工具（Excel/WPS 另存
# XML 2003）会把 <Style ss:ID="title"> 之类改名为 s62/s63 或整块删除，而本
# 脚本追加的页签仍引用 title/section/label/value，导致悬空引用、新页签无格式。
# 这里只补缺失的定义，绝不改动任何既有页签或既有 Style。
_xls_missing_style_frag() {
    local f="$1" id s prefix=""
    grep -qE '<ss:Styles([[:space:]>])' "$f" && prefix="ss:"
    for id in title section label value; do
        grep -qE "<(ss:)?Style (ss:)?ID=.${id}." "$f" && continue
        s=$(printf '%s\n' "$(make_xls_styles)" | awk -v id="$id" '
            $0 ~ "<Style ss:ID=\"" id "\"" {on=1}
            on {print}
            on && /<\/Style>/ {exit}
        ')
        [ -z "$s" ] && continue
        if [ -n "$prefix" ]; then
            printf '%s\n' "$s" | sed -e 's#<Style #<ss:Style #' -e 's#</Style>#</ss:Style>#'
        else
            printf '%s\n' "$s"
        fi
    done
}
ensure_append_styles() {
    local f="$1" fragfile fullfile
    fragfile=$(mktemp "${f}.sty_XXXXXX" 2>/dev/null) || return 1
    _xls_missing_style_frag "$f" > "$fragfile"
    [ -s "$fragfile" ] || { rm -f "$fragfile"; return 0; }
    # 一律用「行内插入」而非「匹配行之前打印」：外部把 XML 压成单行时整份
    # 文件只有一行，在行之前打印会把补齐片段插到 <?xml 之前写坏文件，且
    # 脚本仍返回成功。这里按 RSTART 把片段拼进原行内部，行首始终保持不变。
    # END 里 !done 退出 1：目标行没命中就报错回滚，不留静默失败。
    if grep -qE '<(ss:)?Styles([[:space:]>])' "$f"; then
        awk -v ff="$fragfile" '
            BEGIN{ while((getline l < ff)>0) frag=frag l ORS }
            !done && match($0, /<\/(ss:)?Styles[[:space:]]*>/) {
                $0 = substr($0,1,RSTART-1) frag substr($0,RSTART); done=1
            }
            {print}
            END{ if(!done) exit 1 }
        ' "$f" > "${f}.tmp" 2>/dev/null || { rm -f "$fragfile" "${f}.tmp"; return 1; }
    else
        fullfile=$(mktemp "${f}.full_XXXXXX" 2>/dev/null) || { rm -f "$fragfile"; return 1; }
        { printf '  <Styles>\n'; cat "$fragfile"; printf '  </Styles>\n'; } > "$fullfile"
        awk -v ff="$fullfile" '
            BEGIN{ while((getline l < ff)>0) frag=frag l ORS }
            !done && match($0, /<(ss:)?Worksheet[^>]*Name=/) {
                $0 = substr($0,1,RSTART-1) frag substr($0,RSTART); done=1
            }
            {print}
            END{ if(!done) exit 1 }
        ' "$f" > "${f}.tmp" 2>/dev/null || { rm -f "$fragfile" "$fullfile" "${f}.tmp"; return 1; }
        rm -f "$fullfile"
    fi
    mv -f "${f}.tmp" "$f" 2>/dev/null || { rm -f "$fragfile" "${f}.tmp"; return 1; }
    rm -f "$fragfile"
    return 0
}

make_worksheet_xml() {
    local sheet_name="$1" data_rows="$2"
    cat << XLSWORKSHEET
  <Worksheet ss:Name="${sheet_name}">
    <Table>
      <Column ss:AutoFitWidth="0" ss:Width="170"/>
      <Column ss:AutoFitWidth="0" ss:Width="200"/>
      <Column ss:AutoFitWidth="0" ss:Width="150"/>
      <Column ss:AutoFitWidth="0" ss:Width="185"/>
      <Column ss:AutoFitWidth="0" ss:Width="215"/>
      <Column ss:AutoFitWidth="0" ss:Width="300"/>
${data_rows}
    </Table>
  </Worksheet>
XLSWORKSHEET
}

# =============================================================================
# 页签序号管理
# =============================================================================
# 统计文件里的页签个数（按 <Worksheet ... Name= 起始标签出现次数，不按行数），
# 同时用于 255 上限判断与「新页签编号 = 个数 + 1」。外部把 XML 压成单行
# 时也不会漏计；用 awk 累加 gsub 的替换次数，不依赖 grep（grep -c 只数
# 行，WPS 把内容压成超长行时会严重少算）；替换回匹配原文（"&"）不改文件
# 内容，一次扫描线性计数。10# 归一避免输出被当八进制。
# 兼容 <ss:Worksheet> 元素前缀、Name=（无 ss: 前缀）与单引号属性，
# 避免外部工具另存后出现「能追加但上限数不到」的静默失效。
count_sheets() {
    local file="$1" n
    [ ! -f "$file" ] && { echo "0"; return 0; }
    n=$(awk '
        { n += gsub(/<(ss:)?Worksheet[^>]*Name=/, "&") }
        END { print n + 0 }
    ' "$file" 2>/dev/null)
    n=$(printf '%s' "${n:-0}" | tr -cd '0-9')
    [ -z "$n" ] && n=0
    echo "$((10#$n))"
}

# =============================================================================
# 主流程
# =============================================================================
main() {
    echo ""
    echo "=============================================="
    echo "  Linux 硬件配置信息导出工具 v${SCRIPT_VERSION}"
    echo "  交付: Excel XML Spreadsheet (.xls) · 6 列紧凑表格 · 单文件最多 ${MAX_SHEETS} 页签"
    echo "  采集: 七节 · 基本信息与系统版本 / CPU / 内存 / 硬盘与SMART通电 / 网卡 / GPU·驱动·软件版本 / 分区挂载"
    echo "  离线: 单文件免安装，SMART 四级后端回退；-d 可附硬盘性能测试"
    echo "=============================================="
    echo ""

    check_tools
    detect_smart_backend
    case "$SMART_BACKEND" in
        smartctl)
            local sv="${SMARTCTL_VERSION:-未知}"
            log_info "SMART 后端: ${SMARTCTL_SOURCE:-未标注} | smartctl ${sv} | ${SMARTCTL_BIN}"
            [ "$SMARTCTL_FARM_OK" -eq 0 ] \
                && log_info "  该版本 < 7.4，不支持 FARM 日志（希捷出厂装配日期）；通电/健康/SN 不受影响"
            ;;
        native)   log_info "SMART 后端: 内嵌原生 ioctl 探针 (${SMART_PY}) — 免安装、离线可用" ;;
        none)     log_info "SMART 后端: 不可用（${SMART_NATIVE_FAIL_REASON:-未检测到可用后端}），通电信息将留空" ;;
    esac

    echo ""
    log_info "开始收集系统配置数据..."

    resolve_device_sn
    local sys_sn="$DEVICE_SN"
    local hostname_str; hostname_str=$(hostname 2>/dev/null)
    [ -z "$hostname_str" ] && hostname_str="未知"

    # 页签名计算移到写锁之后（锁内读页签号），此处只留不依赖文件状态的标题
    local title_text="硬件配置信息 - ${hostname_str} (SN: ${sys_sn})"

    reset_rows

    # v5.21.x 及以前是十节编号（含两个补充章节、系统版本单独成章），
    # v5.22 起是七节。往旧文件追加页签会让同一个 .xls 里并存两套章节号，
    # 不能静默混编：日志给一行 INFO，并在新页签顶部写明建议另起文件。
    # 判据只用旧版独有的标题串，不会误判本版带 -d 时出现的「八、…」。
    local legacy_hint=""
    if [ -f "$OUTPUT_FILE" ] \
       && { grep -q '（补充）' "$OUTPUT_FILE" 2>/dev/null \
            || grep -q '二、系统版本信息' "$OUTPUT_FILE" 2>/dev/null; }; then
        legacy_hint="检测到本文件已有旧版（v5.21.x 十节编号）页签；本页签为 v${SCRIPT_VERSION} 七节结构，同文件内章节号会不一致。建议删除本 .xls 后重新生成，或用 -o 另存新文件"
        log_info "检测到旧版章节编号页签：建议删除 ${OUTPUT_FILE} 后重新生成，或用 -o 另存新文件（避免同文件混用两套编号）"
    fi

    add_title "$title_text"
    add_blank
    if [ -n "$legacy_hint" ]; then
        add_row "版本提示" "$legacy_hint"
    fi

    collect_os_info;      add_blank
    collect_cpu_info;     add_blank
    collect_memory_info;  add_blank
    collect_disk_info; collect_raid_info; add_blank
    collect_smart_info;   add_blank
    collect_network_info; add_blank
    collect_gpu_info;     add_blank
    collect_driver_versions; add_blank

    # 多盘时每块盘单独成章，章节号从「七」顺延；分区表排在最后一块之后
    local _perf_disk _perf_idx=0 _perf_no part_no
    for _perf_disk in "${DISK_DEVICES[@]}"; do
        _perf_no=$(cn_section_no "$_perf_idx")
        collect_disk_perf_info "$_perf_disk" "$_perf_no"
        _perf_idx=$((_perf_idx + 1))
        add_blank
    done
    # 分区表是用户要的"最后底下那一份"：放在可选性能测试段之后、页脚之前
    part_no=$(cn_section_no "$_perf_idx")
    collect_partition_info "$part_no"
    add_blank

    add_footer "导出时间: $(date '+%Y-%m-%d %H:%M:%S')  |  导出工具: ${SCRIPT_NAME} v${SCRIPT_VERSION}"

    local sheet_data="$DATA_ROWS"

    # 可写性必须在加锁之前验证：输出目录不可写时 `exec 200>...lock` 也会
    # 失败，若放在锁之后会被误报成「正被其他实例写入」，把排错方向带偏
    check_file_writable "$OUTPUT_FILE"
    local cfw_rc=$?
    if [ "$cfw_rc" -ne 0 ]; then
        summary_errors
        # 透传 1/2：目录/特殊文件是参数/路径类型错误（2），其余是 IO 错误（1）
        return "$cfw_rc"
    fi

    # 并发写同一 .xls 会互相踩，flock 可用时上互斥锁；缺失则降级为无锁
    # （老系统/精简环境可能没 flock，不能因此拦住导出）
    if command -v flock &>/dev/null; then
        LOCK_FILE="${OUTPUT_FILE}.lock"
        # P1 安全：拒绝符号链接和非普通文件，避免 root 被预埋 symlink 顺着链
        # 覆盖任意目标；>> 打开代替 > 打开，防止已有锁文件被截断。
        if [ -L "$LOCK_FILE" ]; then
            record_error "锁文件路径是符号链接，拒绝创建: ${LOCK_FILE}"
            summary_errors
            return 1
        fi
        if [ -e "$LOCK_FILE" ] && [ ! -f "$LOCK_FILE" ]; then
            record_error "锁文件路径被非普通文件占用，拒绝创建: ${LOCK_FILE}"
            summary_errors
            return 1
        fi
        if ! { exec 200>>"$LOCK_FILE"; } 2>/dev/null; then
            record_error "无法创建写锁文件（检查输出目录写权限）: ${LOCK_FILE}"
            summary_errors
            return 1
        fi
        # -n 非阻塞：两个实例同时启动会有一个抢不到锁直接 exit 1，批量并发
        # 巡检就白白丢掉一台机器。改成有限等待（最多约 60 秒），让先持锁者
        # 写完、后者接着写；util-linux 老版本没有 flock -w，故用「-n +
        # sleep 1」轮询，仍失败才按原语义报错，不会无限挂住。
        local _lock_ok=0 _try=0
        while [ "$_try" -lt 60 ]; do
            if flock -n 200; then _lock_ok=1; break; fi
            _try=$((_try + 1))
            sleep 1
        done
        if [ "$_lock_ok" -ne 1 ]; then
            # 抢锁超时：关闭本进程打开的 fd 200 后报错。锁文件本身不删除
            # （EXIT trap 只关 fd，不 rm），由内核在持有者退出时释放。
            exec 200>&-
            record_error "无法获取写锁: ${OUTPUT_FILE} 长时间被其他实例占用，或锁文件不可访问"
            summary_errors
            return 1
        fi
    fi

    # ---- 锁内：单文件页签上限 ----
    # 只认 <输出目录>/collect_hw_info.xls（或 -o 指定的那一个文件），不再分卷。
    # 达到 255 个页签后拒绝追加：不新建 collect_hw_info1.xls，避免同目录出现
    # 多套编号；提示备份删除后重试，新文件从 001 开始。放在取号之前、结构
    # 校验之前，两个并发实例都会看到满并各自报错，不会有一个偷偷写进去。
    if [ -f "$OUTPUT_FILE" ]; then
        local sheet_count; sheet_count=$(count_sheets "$OUTPUT_FILE")
        sheet_count=$(printf '%s' "$sheet_count" | tr -cd '0-9')
        [ -z "$sheet_count" ] && sheet_count=0
        sheet_count=$((10#$sheet_count))
        if [ "$sheet_count" -ge "$MAX_SHEETS" ]; then
            record_error "输出文件页签数已达上限 ${MAX_SHEETS}（当前 ${sheet_count} 个），拒绝继续追加: ${OUTPUT_FILE}"
            log_info "处理办法：先备份 ${OUTPUT_FILE}，再删除 ${OUTPUT_FILE} 文件并重试（新文件从 001 开始编号）"
            summary_errors
            return 1
        fi
    fi

    # 页签名（Excel 上限 31 字符）：必须在锁内读页签个数，否则两个并发实例
    # 都读到同一个 N、都写 N+1，后写的覆盖先写的；N>999 时 printf 自然输出
    # 4 位数，配合 max_sn_len 截断仍不会超 31 字符，不做回绕（回绕会撞重名）
    # 按「第几个页签」取号（个数 +1）：页签名改成汉字 / 别名后仍能续编，
    # 不依赖 NNN- 前缀；删中间页签可能重复编号，页签名带 SN 不会同名。
    local curr_num; curr_num=$(count_sheets "$OUTPUT_FILE")
    # 纵深防御：即便函数被替换或旧文件里混入怪值，也先清洗成纯数字，
    # 再用 10# 显式指定十进制，杜绝前导零被当八进制（008/009/010…）
    curr_num=$(printf '%s' "$curr_num" | tr -cd '0-9')
    [ -z "$curr_num" ] && curr_num=0
    local new_num=$((10#${curr_num} + 1))
    local sheet_prefix; sheet_prefix=$(printf "%03d" "$new_num")
    local safe_sn; safe_sn=$(echo "$sys_sn" | sed 's/[^a-zA-Z0-9_-]/_/g')
    local max_sn_len=$((27 - ${#sheet_prefix}))
    [ ${#safe_sn} -gt "$max_sn_len" ] && safe_sn="${safe_sn:0:$max_sn_len}"
    local sheet_name="${sheet_prefix}-${safe_sn}"
    log_info "页签名称: ${sheet_name}"

    echo ""
    log_info "正在生成 Excel 文件..."

    local ws_xml; ws_xml=$(make_worksheet_xml "$sheet_name" "$sheet_data")

    local out_dir; out_dir=$(dirname -- "$OUTPUT_FILE")

    if [ ! -f "$OUTPUT_FILE" ]; then
        # mktemp 同目录临时文件 + mv 原子落位：直接 cat > 目标路径时中途失败
        # （磁盘满等）会留下半截文件，下次运行又把它当「已有文件」去追加，
        # 损坏被固化
        local tmp_out
        tmp_out=$(mktemp "${out_dir}/.$(basename -- "$OUTPUT_FILE").new_XXXXXX" 2>/dev/null)
        if [ -z "$tmp_out" ]; then
            record_error "无法在 ${out_dir} 创建临时文件"
            summary_errors
            return 1
        fi
        # 与普通重定向一致：最终权限按当前 umask 计算（0666 & ~umask）
        chmod "$(printf '%o' "$((0666 & ~0$(umask)))")" "$tmp_out" 2>/dev/null
        cat > "$tmp_out" << XLSHEAD
<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
          xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
$(make_xls_styles)
${ws_xml}
</Workbook>
XLSHEAD
        if [ $? -ne 0 ] || ! mv -f "$tmp_out" "$OUTPUT_FILE"; then
            rm -f "$tmp_out" 2>/dev/null
            record_error "创建文件失败: ${OUTPUT_FILE}"
            summary_errors
            return 1
        fi
        log_info "文件已创建: ${OUTPUT_FILE}"
    else
        # 追加前校验（v5.24.4 起，v5.24.5 加固）：只要求「文本形式的
        # SpreadsheetML + 完整的 Workbook 开闭标签」。v5.24.3 要求「最后一个
        # 非空行逐字节等于 </Workbook>」，而 Excel/WPS 删除页签后另存会整体
        # 重排 XML（缩进、尾随空格、ss: 前缀、CRLF、BOM，甚至压成单行），这些
        # 合法文件会被一律拒收。追加按闭合标签截断（见下），不依赖物理行号。
        # 闭合标签正则带 [[:space:]]*：XML 允许 ETag 的 > 前有空白（</Workbook >），
        # 这是合法 XML，旧版会误拒。二进制 .xls 与缺闭合标签的半截文件仍拒收。
        local struct_ok=1 close_tag raw_n ok_n first_line
        [ -s "$OUTPUT_FILE" ] || struct_ok=0
        grep -qE '<(ss:)?Workbook([[:space:]>]|$)' "$OUTPUT_FILE" 2>/dev/null || struct_ok=0
        close_tag=$(grep -oE '</(ss:)?Workbook[[:space:]]*>' "$OUTPUT_FILE" 2>/dev/null | tail -1)
        [ -n "$close_tag" ] || struct_ok=0
        # 文本性检查（不依赖 od，v5.24.5）：XML 1.0 不接受 0x00-0x08 / 0x0B-0x0C
        # / 0x0E-0x1F；前 512 字节里含这些控制字符即判二进制。OLE2 头后紧跟
        # 大量 NUL，会被这一条挡住。tab/LF/CR 保留，CRLF 文件不误伤。
        raw_n=$(head -c 512 "$OUTPUT_FILE" 2>/dev/null | wc -c)
        ok_n=$(head -c 512 "$OUTPUT_FILE" 2>/dev/null \
               | LC_ALL=C tr -d '\000-\010\013-\014\016-\037' | wc -c)
        [ "$raw_n" -eq "$ok_n" ] || struct_ok=0
        # 首行（允许 UTF-8 BOM）必须以 '<' 开头：挡住无 NUL 但首字节非 '<'
        # 的伪装文件。v5.24.4 的 od 检查在 od 缺失时会整段跳过、把这类文件
        # 写坏；现在无条件执行，不再有隐式兜底。
        first_line=$(LC_ALL=C sed -n '1p' "$OUTPUT_FILE" 2>/dev/null)
        case "$first_line" in
            '<'*|$'\357\273\277''<'*) ;;
            *) struct_ok=0 ;;
        esac
        if [ "$struct_ok" -ne 1 ]; then
            record_error "输出文件不是可追加的文本 SpreadsheetML（二进制 .xls / 缺 Workbook 开闭标签 / 已损坏），拒绝追加: ${OUTPUT_FILE}"
            log_info "处理办法：用 -o 另存新文件，或把该文件恢复成 Excel XML Spreadsheet 2003（纯文本 XML）格式"
            summary_errors
            return 1
        fi

        local backup_file
        backup_file=$(mktemp "${out_dir}/.$(basename -- "$OUTPUT_FILE").bak_XXXXXX" 2>/dev/null)
        if [ -z "$backup_file" ] || ! cp "$OUTPUT_FILE" "$backup_file" 2>/dev/null; then
            record_error "无法创建备份，拒绝追加: ${OUTPUT_FILE}"
            rm -f "$backup_file" 2>/dev/null
            summary_errors
            return 1
        fi

        local append_tmp ws_to_append append_err=""
        append_tmp=$(mktemp "${out_dir}/.$(basename -- "$OUTPUT_FILE").app_XXXXXX" 2>/dev/null)
        if [ -z "$append_tmp" ]; then
            rm -f "$backup_file" 2>/dev/null
            record_error "无法创建临时文件，拒绝追加: ${OUTPUT_FILE}"
            summary_errors
            return 1
        fi

        # 新页签与原文件保持同一元素写法：原文件若用 <ss:Worksheet>（根元素
        # 也可能只声明 xmlns:ss 而无默认命名空间），追加无前缀的 <Worksheet>
        # 会落进空命名空间、Excel 读不到；这里把开/闭标签一并转成带前缀。
        # 另一种情况：根元素只声明默认命名空间（无 xmlns:ss），直接追加带
        # ss: 前缀的属性会 unbound prefix，此时给新页签自身补一份声明。
        ws_to_append="$ws_xml"
        if grep -q '<ss:Worksheet' "$OUTPUT_FILE" 2>/dev/null; then
            ws_to_append=$(printf '%s' "$ws_xml" | sed \
                -e 's#<Worksheet #<ss:Worksheet #' \
                -e 's#</Worksheet>#</ss:Worksheet>#')
        elif ! grep -q 'xmlns:ss=' "$OUTPUT_FILE" 2>/dev/null; then
            ws_to_append=$(printf '%s' "$ws_xml" | sed \
                '1s#<Worksheet ss:Name="#<Worksheet xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" ss:Name="#')
        fi

        # awk 只剥掉闭合标签及其之后的文本，前面所有页签原样保留：按物理行号
        # 删尾行时，单行压缩 XML 会被整个删光（生成缺 XML 头的坏文件）。
        # 闭合标签独占一行时剥完只剩空白，跳过该行；单行 XML 时剥完是整份
        # 前半段（含全部页签），照常输出。[[:space:]]* 兼容 </Workbook >。
        if ! awk '
            {
                if ($0 ~ /<\/(ss:)?Workbook[[:space:]]*>/) {
                    line = $0
                    sub(/<\/(ss:)?Workbook[[:space:]]*>.*$/, "", line)
                    if (line ~ /[^[:space:]]/) print line
                    exit
                }
                print
            }
        ' "$OUTPUT_FILE" > "$append_tmp" 2>/dev/null; then
            append_err="重建文件失败: ${OUTPUT_FILE}"
        fi

        # 追加页签前补齐缺失的 Style 定义（外部工具改写 <Styles> 后恢复格式）
        if [ -z "$append_err" ] && ! ensure_append_styles "$append_tmp"; then
            append_err="补齐样式定义失败: ${OUTPUT_FILE}"
        fi

        # 用捕获到的同名闭合标签收尾（外部工具可能写成 </ss:Workbook>），
        # 保证开闭标签匹配；printf 而非 echo，避免反斜杠被解释。
        if [ -z "$append_err" ] \
           && ! { printf '%s\n' "$ws_to_append"; printf '%s\n' "$close_tag"; } >> "$append_tmp"; then
            append_err="追加页签失败: ${OUTPUT_FILE}（磁盘满 / 配额 / IO 错误？）"
        fi

        # 整体写临时文件后原子 mv：与创建分支一致按 umask 定权限，所有写入都
        # 落在 append_tmp，替换失败时目标文件通常未被触碰。drvfs/9p 上覆盖正被
        # Excel/WPS/OneDrive 占用的文件会 Permission denied，瞬时占用常在 1~2 秒
        # 内释放，故有限重试；常驻占用则快速失败，不空等、不给含糊报错。
        if [ -z "$append_err" ]; then
            chmod "$(printf '%o' "$((0666 & ~0$(umask)))")" "$append_tmp" 2>/dev/null
            local _mv_ok=0 _mv_try=0 _mv_err=""
            while [ "$_mv_try" -lt 3 ]; do
                if _mv_err=$(mv -f "$append_tmp" "$OUTPUT_FILE" 2>&1); then _mv_ok=1; break; fi
                _mv_try=$((_mv_try + 1))
                [ "$_mv_try" -lt 3 ] && sleep 1
            done
            if [ "$_mv_ok" -ne 1 ]; then
                append_err="替换文件失败: ${OUTPUT_FILE}（目标文件正被其他程序占用或不可替换，常见于 Excel/WPS 打开、OneDrive / 杀毒软件同步；请关闭后重试，或用 -o 另存新文件。原文件未改动）"
                [ -n "$_mv_err" ] && log_info "底层错误: ${_mv_err}"
            fi
        fi

        if [ -n "$append_err" ]; then
            # 兜底回滚并检查结果，不再静默吞掉失败；占用场景下 cp 同样会失败，
            # 仅作提示、不另计错误（替换失败前所有写入都在临时文件）。
            if ! cp "$backup_file" "$OUTPUT_FILE" 2>/dev/null; then
                log_info "回滚备份未成功（目标可能正被占用）：原文件应仍保持原样，如不放心可在关闭占用程序后核对"
            fi
            rm -f "$append_tmp" "$backup_file" 2>/dev/null
            record_error "$append_err"
            summary_errors
            return 1
        fi

        rm -f "$backup_file" "$append_tmp" 2>/dev/null
        log_info "文件已更新，页签已追加: ${OUTPUT_FILE}"
    fi

    echo ""
    log_info "导出完成！页签: ${sheet_name}"
    echo ""

    # 纯提示：列出所有页签 SN 重复组，不计警告/错误、不改退出码、不写文件
    report_duplicate_sn "$OUTPUT_FILE"

    summary_errors
    # 有错误就不算成功：批量脚本按退出码判断成败（与 --help 的承诺一致）
    [ "$ERROR_COUNT" -gt 0 ] && return 1
    return 0
}

# =============================================================================
# 执行入口
# 参数已在全局解析完毕，main 不接收位置参数
main
exit $?
