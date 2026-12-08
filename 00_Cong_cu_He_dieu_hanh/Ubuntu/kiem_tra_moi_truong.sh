#!/usr/bin/env bash
set -u

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ROOT_DIR="$(cd "$SCRIPT_DIR/../.." && pwd)"
cd "$ROOT_DIR" || exit 1

HAS_ERROR=0
PYTHON_BIN=""

echo "========================================================================"
echo "  CAI DAT & KIEM TRA MOI TRUONG TU DONG - HE THONG XU LY AN TANDTC"
echo "  (Phien ban Ubuntu / Linux - Song song voi kiem_tra_moi_truong.bat)"
echo "========================================================================"
echo

# ========================================================================
# BUOC 1/4: KIEM TRA GIT (DE DONG BO DU AN GIUA CAC MAY)
# ========================================================================
echo "[BUOC 1/4] Kiem tra Git..."
if command -v git >/dev/null 2>&1; then
    echo "  [OK] Da co san: $(git --version)"
else
    echo "  [THIEU] May chua cai Git."
    if command -v apt-get >/dev/null 2>&1 && [ -t 0 ]; then
        echo "  -> Dang cai dat Git qua apt (co the yeu cau mat khau sudo)..."
        if sudo apt-get update && sudo apt-get install -y git; then
            echo "  [THANH CONG] Da cai xong: $(git --version)"
        else
            echo "  [CANH BAO] Khong the tu cai Git. Chay thu cong: sudo apt install -y git"
        fi
    else
        echo "  [CANH BAO] Hay cai thu cong: sudo apt update && sudo apt install -y git"
    fi
fi

# ========================================================================
# BUOC 2/4: KIEM TRA PYTHON 3 & LENH 'python'
# ========================================================================
echo
echo "[BUOC 2/4] Kiem tra Python 3..."
if command -v python >/dev/null 2>&1; then
    PYTHON_BIN="$(command -v python)"
    echo "  [OK] Da co lenh python: $("$PYTHON_BIN" --version 2>&1) ($PYTHON_BIN)"
elif command -v python3 >/dev/null 2>&1; then
    PYTHON_BIN="$(command -v python3)"
    echo "  [OK] Da co python3: $("$PYTHON_BIN" --version 2>&1) ($PYTHON_BIN)"
    echo "  [LUU Y] Chua co alias 'python'. Nen cai 'python-is-python3' de dong bo lenh voi Windows."
else
    echo "  [LOI] May chua cai Python 3."
    echo "        Chay: sudo apt update && sudo apt install -y python3 python-is-python3 python3-pip python3-venv"
    HAS_ERROR=1
fi

# ========================================================================
# BUOC 3/4: KIEM TRA & CAI DAT THU VIEN PYTHON COT LOI
# ========================================================================
if [ "$HAS_ERROR" -eq 0 ]; then
    echo
    echo "[BUOC 3/4] Kiem tra thu vien Python (python-docx, pymupdf, openpyxl)..."
    if "$PYTHON_BIN" -c "import docx, pymupdf, openpyxl" >/dev/null 2>&1; then
        echo "  [OK] Du 3 thu vien cot loi: python-docx, pymupdf, openpyxl"
    else
        echo "  [THIEU] Chua du 3 thu vien cot loi (python-docx, pymupdf, openpyxl)."
        INSTALLED=0

        if [ -n "${VIRTUAL_ENV:-}" ] && "$PYTHON_BIN" -m pip --version >/dev/null 2>&1; then
            echo "  -> Dang cai dat vao virtualenv ($VIRTUAL_ENV) tu requirements.txt..."
            if [ -f "requirements.txt" ]; then
                "$PYTHON_BIN" -m pip install -r requirements.txt && INSTALLED=1
            else
                "$PYTHON_BIN" -m pip install "python-docx>=1.1.0" "pymupdf>=1.24.0" "openpyxl>=3.1.0" && INSTALLED=1
            fi
        elif command -v apt-get >/dev/null 2>&1; then
            if [ -t 0 ]; then
                echo "  -> Dang cai dat goi chinh thuc tu kho Ubuntu/Debian (yeu cau mat khau sudo)..."
                if sudo apt-get update && sudo apt-get install -y \
                    python-is-python3 python3-pip python3-venv \
                    python3-docx python3-pymupdf python3-openpyxl; then
                    INSTALLED=1
                    if command -v python >/dev/null 2>&1; then
                        PYTHON_BIN="$(command -v python)"
                    fi
                fi
            else
                echo "  [LOI] Can chay trong Terminal co tuong tac de cai goi qua sudo:"
                echo "        sudo apt update && sudo apt install -y python-is-python3 python3-pip python3-venv python3-docx python3-pymupdf python3-openpyxl"
            fi
        elif "$PYTHON_BIN" -m pip --version >/dev/null 2>&1; then
            echo "  -> Dang cai dat thu vien bang pip (--user)..."
            if [ -f "requirements.txt" ]; then
                "$PYTHON_BIN" -m pip install --user -r requirements.txt && INSTALLED=1
            else
                "$PYTHON_BIN" -m pip install --user "python-docx>=1.1.0" "pymupdf>=1.24.0" "openpyxl>=3.1.0" && INSTALLED=1
            fi
        fi

        if [ "$INSTALLED" -eq 1 ] && "$PYTHON_BIN" -c "import docx, pymupdf, openpyxl" >/dev/null 2>&1; then
            echo "  [THANH CONG] Da cai du: python-docx, pymupdf, openpyxl"
        else
            echo "  [LOI] Van chua nap duoc du 3 thu vien cot loi."
            HAS_ERROR=1
        fi
    fi
fi

# ========================================================================
# BUOC 4/4: TAO THU MUC LAM VIEC & KIEM DINH TOAN VEN HE THONG
# ========================================================================
if [ "$HAS_ERROR" -eq 0 ]; then
    echo
    echo "[BUOC 4/4] Khoi tao thu muc lam viec & chay kiem dinh he thong (verify_system.py)..."
    mkdir -p "02_Ho_so" "03_Ket_qua_Xu_ly" "01_Flow_Xu_Ly_Don/scripts/.temp"

    if [ -f "01_Flow_Xu_Ly_Don/scripts/verify_system.py" ]; then
        if ! "$PYTHON_BIN" "01_Flow_Xu_Ly_Don/scripts/verify_system.py"; then
            echo "  [CANH BAO] verify_system.py bao co muc can kiem tra o tren."
            HAS_ERROR=1
        fi
    else
        echo "  [CANH BAO] Khong tim thay 01_Flow_Xu_Ly_Don/scripts/verify_system.py"
        HAS_ERROR=1
    fi
fi

echo
echo "========================================================================"
if [ "$HAS_ERROR" -eq 0 ]; then
    echo "  [HOAN TAT 100%] MOI TRUONG UBUNTU DA SAN SANG PHAN TICH HO SO & XUAT FILE."
else
    echo "  [CO LOI] Vui long xem dong bao [LOI] o tren de khac phuc."
fi
echo "========================================================================"
exit "$HAS_ERROR"
