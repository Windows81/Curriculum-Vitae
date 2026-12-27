#!/bin/bash
temp=_current_cv_profile.txt
dir="$(realpath -e "$(dirname "$0")")"
exe="$(python3 -m get_chrome_paths 2>/dev/null | head -n 1)"
[ -z "$exe" ] && exe="$(command -v chromium || command -v chromium-browser || command -v google-chrome || true)"

print_cv() {
    echo -n "$1" > "$temp"
    if [ -n "$exe" ]; then
        sandbox_flag=""
        [ "$(id -u)" = "0" ] && sandbox_flag="--no-sandbox"
        "$exe" --headless $sandbox_flag --allow-chrome-scheme-url \
            --print-to-pdf="$dir/$1.pdf" --disable-web-security \
            --allow-file-access-from-files --timeout=5000 \
            "file://$dir/index.html?cvProfile=$1"

    # Uses Playwright if we can't get an installed Chromium browser to help us directly.
    else
        python3 - "$dir" "$dir/$1.pdf" "$1" <<'PY'
    import sys
    from playwright.sync_api import sync_playwright
    
    base, out, profile = sys.argv[1], sys.argv[2], sys.argv[3]
    with sync_playwright() as p:
        browser = p.chromium.launch(args=["--allow-file-access-from-files"])
        page = browser.new_page()
        page.goto("file://" + base + "/index.html?cvProfile=" + profile)
        page.wait_for_timeout(800)
        page.pdf(path=out, prefer_css_page_size=True, print_background=True)
        browser.close()
PY
    fi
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
