from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent
INPUT_DIR = ROOT_DIR / "input"
OUTPUT_DIR = ROOT_DIR / "output"
EXTRACTOR_DIR = ROOT_DIR / "extractors"

PRIMARY_KEY_FIELDS = ["姓名"]

FIELD_ALIASES = {
    "姓名": ["姓名", "名字", "客户姓名", "户主", "联系人", "员工姓名", "name", "fullname"],
    "手机号": ["手机号", "手机", "手机号码", "电话", "联系电话", "联系方式", "tel", "phone", "mobile"],
    "年龄": ["年龄", "age"],
    "城市": ["城市", "所在城市", "地区", "所在地", "居住地", "city"],
    "部门": ["部门", "所在部门", "所属部门", "department", "dept"],
    "职位": ["职位", "职务", "岗位", "title", "position", "job"],
    "邮箱": ["邮箱", "电子邮箱", "邮件", "电子邮件", "email", "e-mail", "mail"],
}

ENABLE_OCR = False


def zhaoZiti():
    candidates = [
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\simsun.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/Supplemental/Songti.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    ]
    for path in candidates:
        if Path(path).exists():
            return path
    return None
