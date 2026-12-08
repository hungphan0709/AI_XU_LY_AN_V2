#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ROOT_DIR="$(cd "$SCRIPT_DIR/../.." && pwd)"
cd "$ROOT_DIR"

DRY_RUN=0
for arg in "$@"; do
    case "$arg" in
        --dry-run) DRY_RUN=1 ;;
        --no-pause) ;;
        *) ;;
    esac
done

echo "========================================================================"
echo "  SAP XEP & DANH SO THU TU HO SO DAU VAO (02_Ho_so)"
echo "  (Ngay tao gan nhat xep tren dau: 01_, 02_, 03_...)"
if [ "$DRY_RUN" -eq 1 ]; then
    echo "  [CHE DO XEM TRUOC --dry-run: Khong doi ten thu muc/file that]"
fi
echo "========================================================================"
echo

TARGET_DIR="$ROOT_DIR/02_Ho_so"
if [ ! -d "$TARGET_DIR" ]; then
    echo "[LOI] Khong tim thay thu muc 02_Ho_so"
    exit 1
fi

shopt -s nullglob
RAW_ITEMS=("$TARGET_DIR"/*)
shopt -u nullglob

if [ "${#RAW_ITEMS[@]}" -eq 0 ]; then
    echo "Thu muc 02_Ho_so dang trong."
    exit 0
fi

# Lay moc thoi gian tao (birth time %W); fallback sang mtime (%Y) neu FS khong ho tro birth time
ENTRIES=()
for item in "${RAW_ITEMS[@]}"; do
    base="$(basename "$item")"
    case "$base" in
        .__tmp_*) continue ;;
    esac
    birth="$(stat -c '%W' "$item" 2>/dev/null || echo 0)"
    mtime="$(stat -c '%Y' "$item" 2>/dev/null || echo 0)"
    if [ "$birth" -gt 0 ] 2>/dev/null; then
        ts="$birth"
    else
        ts="$mtime"
    fi
    ENTRIES+=("${ts}"$'\t'"${base}")
done

if [ "${#ENTRIES[@]}" -eq 0 ]; then
    echo "Thu muc 02_Ho_so dang trong."
    exit 0
fi

mapfile -t SORTED < <(printf '%s\n' "${ENTRIES[@]}" | sort -t $'\t' -k1,1nr -k2,2)

COUNT="${#SORTED[@]}"
if [ "$COUNT" -ge 100 ]; then
    PAD=3
else
    PAD=2
fi

RUN_ID="$$_$(date +%s)"
ORIG_NAMES=()
TMP_NAMES=()
DESIRED_NAMES=()
TIMESTAMPS=()

idx=1
for line in "${SORTED[@]}"; do
    ts="${line%%$'\t'*}"
    name="${line#*$'\t'}"
    clean="$(printf '%s' "$name" | sed -E 's/^[0-9]+_//')"
    printf -v num "%0${PAD}d" "$idx"
    desired="${num}_${clean}"
    tmp=".__tmp_${RUN_ID}_${idx}_${clean}"

    ORIG_NAMES+=("$name")
    TMP_NAMES+=("$tmp")
    DESIRED_NAMES+=("$desired")
    TIMESTAMPS+=("$ts")
    idx=$((idx + 1))
done

if [ "$DRY_RUN" -eq 0 ]; then
    # Pha 1: Doi sang ten tam de tranh trung ten khi hoan vi so thu tu
    for i in "${!ORIG_NAMES[@]}"; do
        if [ "${ORIG_NAMES[$i]}" != "${DESIRED_NAMES[$i]}" ]; then
            mv -- "$TARGET_DIR/${ORIG_NAMES[$i]}" "$TARGET_DIR/${TMP_NAMES[$i]}"
        fi
    done

    # Pha 2: Doi tu ten tam sang ten chuan moi
    for i in "${!ORIG_NAMES[@]}"; do
        if [ "${ORIG_NAMES[$i]}" != "${DESIRED_NAMES[$i]}" ]; then
            mv -- "$TARGET_DIR/${TMP_NAMES[$i]}" "$TARGET_DIR/${DESIRED_NAMES[$i]}"
        fi
    done
fi

echo "Danh sach ho so sau khi sap xep:"
for i in "${!DESIRED_NAMES[@]}"; do
    dname="${DESIRED_NAMES[$i]}"
    num="${dname%%_*}"
    dt="$(date -d "@${TIMESTAMPS[$i]}" '+%d/%m/%Y %H:%M:%S' 2>/dev/null || echo 'N/A')"
    if [ "$DRY_RUN" -eq 1 ] && [ "${ORIG_NAMES[$i]}" != "$dname" ]; then
        echo "  [${num}] ${ORIG_NAMES[$i]}  ->  ${dname} (Ngay tao: ${dt})"
    else
        echo "  [${num}] ${dname} (Ngay tao: ${dt})"
    fi
done

echo
echo "========================================================================"
if [ "$DRY_RUN" -eq 1 ]; then
    echo "  [XEM TRUOC XONG] Chay khong co --dry-run de ap dung doi ten."
else
    echo "  [HOAN TAT] Da sap xep va danh so thu tu xong thu muc 02_Ho_so!"
fi
echo "========================================================================"
