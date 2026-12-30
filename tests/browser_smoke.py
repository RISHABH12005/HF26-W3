"""Actual browser regression checks using only synthetic academic content."""
from __future__ import annotations

import os
import sys
import threading
import time
from pathlib import Path
from urllib.request import urlopen

import uvicorn
from docx import Document
from playwright.sync_api import sync_playwright
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from app import app  # noqa: E402

BASE = "http://127.0.0.1:8062"
PROFILES = ("internship", "minor1", "minor2", "major1", "major2", "major_ppt", "minor_ppt", "internship_ppt")
ARTIFACTS = Path(os.environ.get("SLOW_STEADY_QA_OUTPUT", "browser-test-results"))


def verify_viewport(playwright, width, height):
    opts = {"headless": True}
    # The optional binary is convenient on restricted local QA machines; hosted CI
    # uses the Chromium binary provided by the official Playwright install command.
    if executable := os.environ.get("PLAYWRIGHT_CHROMIUM_EXECUTABLE"):
        opts.update(executable_path=executable,
                    args=["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu", "--single-process", "--no-zygote"])
    browser = playwright.chromium.launch(**opts)
    try:
        context = browser.new_context(viewport={"width": width, "height": height}, accept_downloads=True)
        page = context.new_page()
        errors = []
        page.on("pageerror", lambda error: errors.append(str(error)))
        page.goto(BASE)
        page.wait_for_load_state("networkidle")
        assert page.locator("[data-profile]").count() == len(PROFILES)
        page.screenshot(path=ARTIFACTS / f"dashboard-{width}.png", full_page=True)
        for profile in PROFILES:
            title = f"Synthetic QA {profile}"
            marker = f"Distinct QA content {profile}"
            page.locator(f'[data-profile="{profile}"]').click()
            page.locator("#page-counter").get_by_text("1 of", exact=False).wait_for(state="attached")
            page.locator('[name="project_title"]').fill(title)
            page.locator('[name="student_name"]').fill("Synthetic Tester")
            page.locator("#next-section").click()
            page.locator("#section-text").fill(marker)
            if width < 700:
                page.locator("#tab-preview").click()
            page.locator("#preview-area").get_by_text(marker, exact=False).wait_for(timeout=6000)
            assert page.evaluate("document.documentElement.scrollWidth <= innerWidth"), profile
            # Exercise actual PDF preview, paging and download on both document formats.
            if profile in ("internship", "major_ppt"):
                page.locator("#render-pdf").click()
                page.locator("#preview-area img").wait_for(timeout=60000)
                assert page.locator("#page-counter").inner_text().startswith("PDF page 1 of ")
                with page.expect_download() as pending:
                    page.locator("#download-pdf").click()
                assert Path(pending.value.path()).read_bytes().startswith(b"%PDF-")
                page.locator("#next-page").click()
                assert page.locator("#page-counter").inner_text().startswith("PDF page 2 of ")
                page.screenshot(path=ARTIFACTS / f"{profile}-{width}.png", full_page=True)
            if width < 700:
                page.locator("#tab-edit").click()
            with page.expect_download() as pending:
                page.locator("#download-editable").click()
            download = pending.value
            if download.suggested_filename.endswith(".docx"):
                text = "\n".join(paragraph.text for paragraph in Document(download.path()).paragraphs)
            else:
                text = "\n".join(shape.text for slide in Presentation(download.path()).slides
                                 for shape in slide.shapes if shape.has_text_frame)
            assert marker in text, profile
            page.locator("#back").click()
        page.locator('[data-profile="major_ppt"]').click()
        assert page.locator('[name="project_title"]').input_value() == "Synthetic QA major_ppt"
        page.on("dialog", lambda dialog: dialog.accept())
        page.locator("#reset").click()
        assert page.locator('[name="project_title"]').input_value() == ""
        assert not errors, errors
        print(f"PASS {width}×{height}: all eight editable exports, preview render, page controls and draft states", flush=True)
        context.close()
    finally:
        browser.close()


def main():
    ARTIFACTS.mkdir(parents=True, exist_ok=True)
    server = uvicorn.Server(uvicorn.Config(app, host="127.0.0.1", port=8062, log_level="error"))
    thread = threading.Thread(target=server.run, daemon=True)
    thread.start()
    try:
        for _ in range(100):
            try:
                with urlopen(BASE + "/health", timeout=0.2) as response:
                    if response.status == 200:
                        break
            except OSError:
                time.sleep(0.1)
        else:
            raise RuntimeError("Local test server did not start")
        with sync_playwright() as playwright:
            verify_viewport(playwright, 1440, 900)
            verify_viewport(playwright, 390, 844)
    finally:
        server.should_exit = True
        thread.join(timeout=5)


if __name__ == "__main__":
    main()
