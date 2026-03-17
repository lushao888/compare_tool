import os
import re
import json

# 配置文件：脚本在 tool/ 下，使用项目根目录的 config.json
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.normpath(os.path.join(_SCRIPT_DIR, "..", "config.json"))


def rename_in_dir(dir_path: str):
    if not os.path.isdir(dir_path):
        print(f"目录不存在，跳过: {dir_path}")
        return

    print(f"\n处理目录: {dir_path}")
    for name in os.listdir(dir_path):
        old_path = os.path.join(dir_path, name)
        if not os.path.isfile(old_path):
            continue

        # 只处理文件名里有 & 的
        if "&" not in name:
            continue

        base, ext = os.path.splitext(name)

        parts = base.split("&")
        if len(parts) < 2:
            continue

        first = parts[0]
        last_part = parts[-1]

        # 从第一个片段里抽出前缀字母部分，如 "case1" -> "case"
        m = re.match(r"[A-Za-z_]+", first)
        prefix = m.group(0) if m else ""

        new_base = prefix + last_part
        new_name = new_base + ext
        new_path = os.path.join(dir_path, new_name)

        # 直接重命名（如果已存在同名文件，会被覆盖）
        print(f"{name}  ->  {new_name}")
        os.rename(old_path, new_path)


def main():
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    image_dir = cfg["image_dir"]
    rename_in_dir(image_dir)

    compare_dir = cfg.get("compare_dir")
    if compare_dir:
        rename_in_dir(compare_dir)
    else:
        print("未配置 compare_dir，仅处理 image_dir。")


if __name__ == "__main__":
    main()