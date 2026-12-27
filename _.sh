#!/bin/bash
temp=_current_cv_profile.txt
dir="$(realpath -e "$(dirname "$0")")"

print_cv() {
    echo -n "$1" > "$temp"
    python3 - "$dir" "$dir/$1.pdf" "$1" <<'PY'
import os
import shutil
import sys
from urllib.parse import quote
from playwright.sync_api import sync_playwright

base, out, profile = sys.argv[1], sys.argv[2], sys.argv[3]
args = ["--allow-file-access-from-files"]
if os.geteuid() == 0:
    args.append("--no-sandbox")
system_chromium = next(
    (path for name in ("chromium", "chromium-browser", "google-chrome")
     if (path := shutil.which(name))), None)

with sync_playwright() as p:
    launch_options = {"args": args}
    if system_chromium:
        launch_options["executable_path"] = system_chromium
    try:
        browser = p.chromium.launch(**launch_options)
    except Exception:
        if not system_chromium:
            raise
        launch_options.pop("executable_path")
        browser = p.chromium.launch(**launch_options)
    page = browser.new_page()
    page.goto("file://" + base + "/index.html?cvProfile=" + quote(profile), wait_until="networkidle")
    page.wait_for_function("document.fonts.status === 'loaded'")
    page.pdf(path=out, prefer_css_page_size=True, print_background=True)
    browser.close()
PY
    rm -f "$temp"
}

case "$1" in
    gen)
        cv_name="__cv_$(uuidgen)"
        read -r -d '`' \
        -p 'Enter job description; stops at "`": ' \
        job_desc
        cp -r "cv" "$cv_name"
        echo "$job_desc" > "$cv_name/_job_desc.txt"
        print_cv "$cv_name"
        rm -r -f "$cv_name"
        ;;
    all)
        for cv_name in */; do
            cv_name="${cv_name%/}"
            [ "$cv_name" = "old" ] && continue
            [ -d "$cv_name" ] || continue
            print_cv "$cv_name"
        done
        ;;
    "")
        print_cv "cv"
        ;;
    *)
        print_cv "$1"
        ;;
esac
