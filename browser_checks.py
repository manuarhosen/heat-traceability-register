from playwright.sync_api import sync_playwright
from pathlib import Path
from shutil import which

with sync_playwright() as pw:
    b=pw.chromium.launch(executable_path=which('google-chrome'))
    p=b.new_page()
    p.set_default_timeout(5000)
    p.goto(Path('index.html').resolve().as_uri())
    for i in range(2):
        p.click('#demo')
    p.reload()
    for text in ['Repeated heat','HTR-00002','Overdue','Open NCR','Missing MTC']:
        assert text in p.inner_text('#list'),text
    p.locator('#list button').first.click()
    p.fill('input[name=mtc]','M-1')
    p.select_option('select[name=state]','Closed')
    p.click('text=Save record')
    p.fill('#find','M-1')
    assert p.locator('#list tr').count()==1 and 'Closed' in p.inner_text('#list')
    with p.expect_download() as out:
        p.click('#exp')
    assert 'HTR-00002' in out.value.path().read_text(encoding='utf-8')
    b.close()
