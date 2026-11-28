"""Mac: the game must never keep running once its window is no longer the one in front in Excel.

Each scenario starts a game in Excel, does what a person might do (switch to another Excel
window, close the game's workbook, turn the start dialog down) and checks what the game did.

    python tests/leavetest.py [close] [dialog] [key]      (no names: all of them)

"close" runs in the background. "dialog" and "key" bring Excel to the front, for about ten and
twenty seconds, because a window switch only counts when Excel is the application in front (a
window raised from outside changes the order of the windows but not the active workbook); the
switch is Excel's own key for it, Cmd+`, and is only sent while Excel is in front.

Excel for Mac leaves two things until a macro has finished: opening a file, and the window's
close button. So "another workbook is opened during a game" cannot happen here (it can on
Windows), and the close is asked for by the game's own test macro, Host.PlayClose, which
raises the same Workbook_BeforeClose event a person's click does on Windows.
"""
import os, subprocess, sys, time, zipfile
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import xl

BOOK = 'out/doom.xlsm'
NAME = os.path.basename(BOOK)
OTHER = 'out/other.xlsx'

def make_other():
    """A plain one-sheet workbook, no macros."""
    z = zipfile.ZipFile(OTHER, 'w', zipfile.ZIP_DEFLATED)
    z.writestr('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
               '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
               '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
               '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
    z.writestr('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
               '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
    z.writestr('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Work" sheetId="1" r:id="rId1"/></sheets></workbook>')
    z.writestr('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
               '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
    z.writestr('xl/worksheets/sheet1.xml', '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
               '<row r="1"><c r="A1" t="inlineStr"><is><t>somebody\'s real work</t></is></c></row></sheetData></worksheet>')
    z.close()

def ui(body, timeout=20):
    """System Events script against the test copy's process. Works while a macro is running."""
    s = 'tell application "System Events"\ntell (first process whose unix id is %d)\n%s\nend tell\nend tell' % (xl.pid(), body)
    r = subprocess.run(['osascript', '-e', s], capture_output=True, text=True, timeout=timeout)
    return r.stdout.strip() if r.returncode == 0 else '!ERR ' + r.stderr.strip()

def windows():
    return ui('get name of every window')

def front_window():
    return ui('get name of window 1')

class Game:
    """One macro call in the background."""
    def __init__(self, macro):
        s = 'with timeout of 900 seconds\ntell application "%s" to run VB macro "%s!%s"\nend timeout' % (xl.APP, NAME, macro)
        self.t0 = time.time()
        self.p = subprocess.Popen(['osascript', '-e', s], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    def ended(self, within):
        """The macro's result if it returns within that many seconds, else None."""
        try:
            out, err = self.p.communicate(timeout=within)
            return (out.strip() or 'returned') + (' !ERR ' + err.strip() if self.p.returncode else '')
        except subprocess.TimeoutExpired:
            return None
    def kill(self):
        if self.p.poll() is None:
            self.p.kill(); self.p.communicate()

def why(result):
    r = result or ''
    return r.split('|')[0][:60] + (' / left=' + r.split('|left=')[1].split('|')[0] if '|left=' in r else '')

def fresh(with_other=False):
    """Test copy with just the workbooks wanted. Restarted only if it does not answer, which
    is what a game that would not stop looks like."""
    try:
        names = xl.osa('tell application "%s" to get name of every workbook' % xl.APP, timeout=8)
        for n in ([] if 'missing value' in names or '!ERR' in names else [x.strip() for x in names.split(',')]):
            xl.close_wb(n)
    except subprocess.TimeoutExpired:
        xl.restart()
        subprocess.run(['pkill', '-f', 'Microsoft Error Reporting'])
    if with_other:
        xl.open_wb(OTHER)
    xl.open_wb(BOOK, wait=300)

def status_bar():
    try:
        return xl.osa('tell application "%s" to get status bar' % xl.APP, timeout=10)
    except subprocess.TimeoutExpired:
        return 'busy'

def after(g, label, expect_end, results):
    r = g.ended(8)
    ok = (r is not None) == expect_end
    extra = ''
    if r is not None:
        sb = status_bar()
        extra = ' status bar=%r' % sb
        ok = ok and 'DOOM' not in sb
        if '|holds=' in r:
            extra += ' switches undone=' + r.split('|holds=')[1].split('|')[0]
    print('%-34s %s  %s%s' % (label, 'PASS' if ok else 'FAIL', 'game ended: ' + why(r) if r is not None else 'GAME STILL RUNNING', extra), flush=True)
    results.append(ok)
    g.kill()

HOLD = 5        # HOLDSECS in hostvba.py

def front_app():
    r = subprocess.run(['osascript', '-e', 'tell application "System Events" to get name of first process whose frontmost is true'], capture_output=True, text=True)
    return r.stdout.strip()

def switch_window():
    """Excel's next-window key, sent only if Excel is the application in front."""
    if front_app() == 'Microsoft Excel':
        subprocess.run(['osascript', '-e', 'tell application "System Events" to keystroke "`" using command down'])
        return True
    return False

class ExcelInFront:
    """Excel in front for the length of the block, then whatever was in front before."""
    def __enter__(self):
        self.was = front_app()
        subprocess.run(['open', '-a', xl.APP]); time.sleep(2.5)
    def __exit__(self, *a):
        subprocess.run(['osascript', '-e', 'tell application "System Events" to set frontmost of process "%s" to true' % self.was])

def game_holds(g):
    return NAME.split('.')[0] in front_window() and g.ended(0.1) is None

def t_key(results):
    """Switch to another Excel window: undone once, undone again later, and twice in a row ends the game."""
    fresh(with_other=True)
    g = Game('Host.PlayKeys'); time.sleep(12)
    assert g.ended(0.1) is None, 'game did not start'
    with ExcelInFront():
        sent = switch_window(); time.sleep(1.5)
        ok = sent and game_holds(g)
        print('%-34s %s  front window: %s' % ('a switch is undone', 'PASS' if ok else 'FAIL', front_window()), flush=True)
        results.append(ok)
        time.sleep(HOLD + 1)          # past the "they mean it" window: the next switch is a first one again
        sent = switch_window(); time.sleep(1.5)
        ok = sent and game_holds(g)
        print('%-34s %s  front window: %s' % ('and again later', 'PASS' if ok else 'FAIL', front_window()), flush=True)
        results.append(ok)
        time.sleep(HOLD + 1)
        switch_window(); time.sleep(1.5)          # nothing slow between these two: they must fall within HOLD seconds
        switch_window(); time.sleep(0.5)
        after(g, 'twice in a row ends the game', True, results)
        print('   front window after:', front_window())

def t_close(results):
    """A close is asked for during a game: the game stops and lets go, the workbook stays; the next close closes it."""
    fresh()
    p0 = xl.pid()
    g = Game('Host.PlayClose')
    r = g.ended(40)
    time.sleep(1)
    books = xl.workbooks() if r is not None else 'GAME STILL RUNNING'
    ok = r is not None and 'left=window closed' in r and xl.pid() == p0 and NAME in books and 'DOOM' not in status_bar()
    print('%-34s %s  %s | workbooks: %s | status bar: %s' % ('close during a game stops it', 'PASS' if ok else 'FAIL', why(r), books, status_bar() if r else ''), flush=True)
    results.append(ok); g.kill()
    if r is not None:
        xl.close_wb(NAME); time.sleep(1)
        ok = NAME not in xl.workbooks()
        print('%-34s %s' % ('the next close closes the workbook', 'PASS' if ok else 'FAIL'), flush=True)
        results.append(ok)

def dialog_text():
    return ui('repeat with w in windows\nif (subrole of w) is "AXDialog" then return (get value of every static text of w) as text\nend repeat\nreturn ""')

def press(button):
    return ui('repeat with w in windows\nif (subrole of w) is "AXDialog" then click (first button of w whose name is "%s")\nend repeat' % button)

def t_dialog(results):
    """The click-to-start path asks first: Cancel starts nothing, OK starts a game."""
    fresh(with_other=True)
    g = Game('Host.PlayDoom'); time.sleep(4)
    d = dialog_text()
    shown = 'Play DOOM' in d and 'press Q' in d and g.ended(0.1) is None
    print('%-34s %s  %r' % ('start dialog is shown', 'PASS' if shown else 'FAIL', d[:60]), flush=True)
    results.append(shown)
    press('Cancel')
    r = g.ended(5)
    ok = r is not None and 'DOOM' not in status_bar()
    print('%-34s %s' % ('Cancel starts nothing', 'PASS' if ok else 'FAIL'), flush=True)
    results.append(ok); g.kill()
    if not ok:
        return
    time.sleep(2)
    g = Game('Host.PlayDoom'); time.sleep(4)
    press('OK'); time.sleep(10)
    running = g.ended(0.1) is None
    print('%-34s %s' % ('OK starts a game', 'PASS' if running else 'FAIL'), flush=True)
    results.append(running)
    with ExcelInFront():
        switch_window(); time.sleep(1.5)
        switch_window(); time.sleep(0.5)
        after(g, 'and it can be left like any other', True, results)

if __name__ == '__main__':
    make_other()
    want = sys.argv[1:] or ['close', 'dialog', 'key']
    results = []
    for name in want:
        print('--', name, flush=True)
        try:
            {'key': t_key, 'close': t_close, 'dialog': t_dialog}[name](results)
        except Exception as e:
            print('%-34s FAIL  %s: %s' % (name, type(e).__name__, e), flush=True); results.append(False)
    fresh()
    print('%d of %d passed' % (sum(results), len(results)))
    sys.exit(0 if all(results) else 1)
