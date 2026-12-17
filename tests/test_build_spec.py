"""빌드 설정 검사 — PyInstaller 를 실제로 돌리지 않고(Windows 전용) 다음을 확인한다.
  · 만들어지는 exe 구성 (전체 / 앱 하나)
  · 앱마다: 넣겠다고 적은 우리 모듈이 실제로 있는지
  · 앱마다: 빼겠다고 적은 라이브러리·모듈을 그 앱의 코드가 실제로는 쓰고 있지 않은지
  · 앱마다: 이름으로만 불러오는 모듈(문자열)이 빠지지 않게 명시돼 있는지
"""
import ast
import os
import sys
import types

import pytest

NO_COM = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "no_com")

import build_onedir


class _Rec:
    def __init__(self, kind, args, kw):
        self.kind, self.args, self.kw = kind, args, kw
        self.pure, self.scripts, self.binaries, self.datas = [], [], [], []


def _run_spec(only=""):
    """spec 을 가짜 PyInstaller 로 실행해 Analysis/EXE/COLLECT 호출을 받아 낸다."""
    calls = []

    def fake(kind):
        def f(*a, **k):
            r = _Rec(kind, a, k)
            calls.append(r)
            return r
        return f

    hooks = types.ModuleType("PyInstaller.utils.hooks")
    hooks.collect_all = lambda name: ([("d:" + name, ".")], [("b:" + name, ".")], ["h:" + name])
    saved = {k: sys.modules.get(k) for k in ("PyInstaller", "PyInstaller.utils", "PyInstaller.utils.hooks")}
    sys.modules["PyInstaller"] = types.ModuleType("PyInstaller")
    sys.modules["PyInstaller.utils"] = types.ModuleType("PyInstaller.utils")
    sys.modules["PyInstaller.utils.hooks"] = hooks
    try:
        g = {k: fake(k) for k in ("Analysis", "PYZ", "EXE", "COLLECT")}
        exec(compile(build_onedir._make_spec("견적자동화", "", only), "<spec>", "exec"), g)
    finally:
        for k, v in saved.items():
            if v is None:
                sys.modules.pop(k, None)
            else:
                sys.modules[k] = v
    return calls, g["_PROFILES"]


def test_default_build_is_one_exe_and_internal_only():
    """기본 빌드: 폴더에 <이름>.exe 와 _internal 만 — exe 하나가 런처와 앱 전부를 품는다."""
    calls, profiles = _run_spec()
    assert [c.kw["name"] for c in calls if c.kind == "EXE"] == ["견적자동화"]
    assert [c.kw["name"] for c in calls if c.kind == "COLLECT"] == ["견적자동화"]
    a = next(c for c in calls if c.kind == "Analysis")
    assert a.args[0][0].endswith("app_main.py")
    assert build_onedir.output_names("견적자동화") == ("견적자동화", ["견적자동화.exe"])

    # exe 하나가 모든 앱을 돌려야 한다: 어느 앱이든 쓰는 것은 들어 있고, 제외돼 있지 않다
    hidden, excludes = set(a.kw["hiddenimports"]), a.kw["excludes"]
    seen, third, by_string = _closure("app_main")
    assert {"main", "run_quote", "run_esign"} <= hidden
    assert not sorted(m for m in by_string if m not in hidden)
    used = {m.split(".")[0] for m in seen} | third
    assert not sorted(u for u in used if any(u == e or u.startswith(e + ".") for e in excludes))
    for lib in ("openpyxl", "fitz"):                       # 견적서작성은 openpyxl, 전자서명은 fitz
        assert ("b:" + lib, ".") in a.kw["binaries"]


def test_split_build_makes_three_exes_in_one_folder():
    calls, profiles = _run_spec("split")
    exes = [c.kw["name"] for c in calls if c.kind == "EXE"]
    assert exes == ["견적자동화", "견적자동화_quote", "견적자동화_esign"]
    assert [c.kw["name"] for c in calls if c.kind == "COLLECT"] == ["견적자동화"]
    assert [p["key"] for p in profiles] == list(build_onedir.APP_KEYS)
    assert build_onedir.output_names("견적자동화", "split") == ("견적자동화", [e + ".exe" for e in exes])


@pytest.mark.parametrize("key", ["launcher", "quote", "esign"])
def test_single_app_build_is_a_folder_of_its_own(key):
    calls, profiles = _run_spec(key)
    exes = [c.kw["name"] for c in calls if c.kind == "EXE"]
    want = "견적자동화" if key == "launcher" else f"견적자동화_{key}"
    assert exes == [want] and [c.kw["name"] for c in calls if c.kind == "COLLECT"] == [want]
    assert build_onedir.output_names("견적자동화", key) == (want, [want + ".exe"])


def test_command_line_parsing(monkeypatch):
    assert build_onedir._split_args(["이름", "icon.ico", "--app", "Quote"]) == (["이름", "icon.ico"], "quote")
    assert build_onedir._split_args(["이름", "--app=esign"]) == (["이름"], "esign")
    assert build_onedir._split_args(["이름", "--single"]) == (["이름"], "")       # 이제 기본이라 적어도 같다
    assert build_onedir._split_args(["이름", "--split"]) == (["이름"], "split")
    with pytest.raises(SystemExit):
        build_onedir._split_args(["이름", "--app", "없는앱"])
    for retired in ("search", "csp"):                       # 쓰지 않아 _archive 로 옮긴 앱
        with pytest.raises(SystemExit):
            build_onedir._split_args(["이름", "--app", retired])


RETIRED = ("run_search", "run_csp", "content_search", "csp_order_maker", "csp_core")


@pytest.mark.parametrize("only", ["", "split", "launcher", "quote", "esign"])
def test_retired_apps_are_not_built(only):
    """키워드 검색기·CSP UPLOAD 는 빌드에 들어가지 않는다 — 소스도 no_com 에 없다."""
    calls, profiles = _run_spec(only)
    for p in profiles:
        assert p["key"] not in ("search", "csp")
    for c in calls:
        if c.kind == "Analysis":
            assert not [h for h in c.kw["hiddenimports"] if h.split(".")[0] in RETIRED]
            assert not [s for s in c.args[0] if os.path.basename(s)[:-3] in RETIRED]
        if c.kind == "EXE":
            assert not c.kw["name"].endswith(("_search", "_csp"))
    for mod in RETIRED:
        assert _module_path(mod) is None, mod


# ── 앱의 코드가 실제로 불러오는 것 ───────────────────────────────
def _local_modules():
    mods = {f[:-3] for f in os.listdir(NO_COM) if f.endswith(".py")}
    mods |= {d for d in os.listdir(NO_COM) if os.path.isfile(os.path.join(NO_COM, d, "__init__.py"))}
    return mods


def _module_path(name):
    parts = name.split(".")
    p = os.path.join(NO_COM, *parts)
    if os.path.isfile(p + ".py"):
        return p + ".py"
    if os.path.isfile(os.path.join(p, "__init__.py")):
        return os.path.join(p, "__init__.py")
    return None


def _scan_one(mod):
    """mod 한 개를 훑는다: (불러오는 우리 모듈, 바깥 라이브러리, 문자열로만 적힌 우리 모듈).

    함수 안의 import 도 본다. 다만 try 안에서 불러오는 것은 '있으면 쓰는 것'이라 세지 않는다
    (예: app_boot 의 오류 창 — Qt 앱은 Qt 로, Tk 앱은 tkinter 로 띄우며 실패하면 그냥 넘어간다).
    """
    local = _local_modules()
    path = _module_path(mod)
    direct, third, by_string = set(), set(), set()
    if path is None:
        return direct, third, by_string
    with open(path, encoding="utf-8") as f:
        tree = ast.parse(f.read())
    guarded = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Try):
            for stmt in node.body:
                guarded.update(id(n) for n in ast.walk(stmt))
    is_pkg = os.path.basename(path) == "__init__.py"
    base = mod if is_pkg else (mod.rsplit(".", 1)[0] if "." in mod else None)
    for node in ast.walk(tree):
        names = []
        if isinstance(node, ast.Import):
            names = [a.name for a in node.names]
        elif isinstance(node, ast.ImportFrom):
            if node.level and base:                                # 패키지 안의 상대 import
                names = [f"{base}.{node.module}"] if node.module else [f"{base}.{a.name}" for a in node.names]
            elif node.module:
                names = [node.module]
        elif (isinstance(node, ast.Constant) and isinstance(node.value, str)
              and node.value in local and node.value != mod):
            by_string.add(node.value); direct.add(node.value)
        for n in names:
            top = n.split(".")[0]
            if top in local:
                direct.add(n if _module_path(n) else top)
            elif id(node) not in guarded:
                third.add(top)
    return direct, third, by_string


def _closure(entry, stop=()):
    """entry 에서 닿는 우리 모듈 전부와, 그 코드가 불러오는 바깥 라이브러리."""
    seen, third, by_string, todo = set(), set(), set(), [entry]
    while todo:
        m = todo.pop()
        if m in seen or m in stop or _module_path(m) is None:
            continue
        seen.add(m)
        d, t3, bs = _scan_one(m)
        third |= t3; by_string |= bs - set(stop)
        todo.extend(d)
    return seen, third, by_string


@pytest.mark.parametrize("key", ["launcher", "quote", "esign"])
def test_profile_matches_what_the_app_really_imports(key):
    _calls, profiles = _run_spec("split")
    prof = next(p for p in profiles if p["key"] == key)
    local = _local_modules()
    entry = prof["script"][:-3]
    assert _module_path(entry), prof["script"]
    # 런처는 다른 앱을 '파일 이름'으로 실행할 뿐 불러오지 않는다 → 그 스크립트는 따라가지 않는다
    stop = ("run_quote", "run_esign") if key == "launcher" else ()
    seen, third, by_string = _closure(entry, stop)

    hidden = set(prof["hidden"])
    excludes = list(prof["excludes"])

    # 1) 넣겠다고 적은 우리 모듈은 실제로 있다
    for h in hidden:
        if h.split(".")[0] in local:
            assert _module_path(h), f"{key}: hidden 에 적힌 모듈이 없습니다 — {h}"

    # 2) 빼겠다고 적은 것을 실제로는 쓰고 있지 않다
    def excluded(name):
        return any(name == e or name.startswith(e + ".") for e in excludes)
    used_local = {m.split(".")[0] for m in seen}
    assert not [m for m in used_local if excluded(m)], f"{key}: 쓰는 모듈을 제외했습니다"
    bad = sorted(t for t in third if excluded(t))
    assert not bad, f"{key}: 쓰는 라이브러리를 제외했습니다 — {bad}"

    # 3) 이름(문자열)으로만 불러오는 우리 모듈은 PyInstaller 가 스스로 못 찾는다 → hidden 에 있어야 한다
    missing = sorted(m for m in by_string if m not in hidden)
    assert not missing, f"{key}: 이름으로 불러오는 모듈이 hidden 에 없습니다 — {missing}"

    # 4) 이 앱이 쓰는 우리 모듈과 바깥 라이브러리 (기록용 — 실패 시 원인 파악에 쓴다)
    assert entry in seen


# 우리 코드가 직접 부르지 않아 위의 검사로는 안 보이는 것 — 라이브러리가 안에서 필요로 한다.
#   우리 모듈 → 그 모듈이 든 빌드에 반드시 들어가야 하는 라이브러리
# excel_io 는 openpyxl 로 엑셀을 '다시 저장'한다. openpyxl 은 PIL 이 없으면 그림을 전부 버린다.
INDIRECT_NEEDS = {"excel_io": ["PIL"]}


@pytest.mark.parametrize("only", ["", "quote"])
def test_builds_that_rewrite_excel_files_ship_the_image_library(only):
    """Pillow 를 '안 쓰는 것'으로 보고 뺐다가 로고 없는 견적서가 나갔다 — 다시는 빠지지 않게 한다."""
    calls, _profiles = _run_spec(only)
    a = next(c for c in calls if c.kind == "Analysis")
    entry = "app_main" if not only else "run_quote"
    seen, _third, _by = _closure(entry)
    for mod, libs in INDIRECT_NEEDS.items():
        assert mod in seen
        for lib in libs:
            assert not any(lib == e or lib.startswith(e + ".") for e in a.kw["excludes"]), lib
            assert ("b:" + lib, ".") in a.kw["binaries"] and ("d:" + lib, ".") in a.kw["datas"], lib
            assert "h:" + lib in a.kw["hiddenimports"], lib


def test_quote_app_does_not_ship_browser_automation_or_pdf():
    """견적서작성이 정말로 쓰지 않는 것만 뺀다 (브라우저 자동화, PDF)."""
    calls, _profiles = _run_spec("quote")
    a = next(c for c in calls if c.kind == "Analysis")
    for lib in ("fitz", "selenium", "webdriver_manager", "pyautogui"):
        assert lib in a.kw["excludes"], lib
        assert not any(("b:" + lib) == b[0] for b in a.kw["binaries"]), lib
    assert ("b:openpyxl", ".") in a.kw["binaries"]


def test_launcher_finds_apps_next_to_it_or_in_a_sibling_folder(tmp_path, monkeypatch):
    pytest.importorskip("PySide6.QtWidgets")
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    import main as launcher
    root = tmp_path / "dist"
    (root / "견적자동화").mkdir(parents=True)
    exe = root / "견적자동화" / "견적자동화.exe"
    exe.write_bytes(b"")
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", str(exe))

    same = root / "견적자동화" / "견적자동화_quote.exe"
    same.write_bytes(b"")
    assert launcher._app_command("quote") == ([str(same)], str(same))          # 같은 폴더(전체 빌드)

    apart = root / "견적자동화_esign" / "견적자동화_esign.exe"
    apart.parent.mkdir(); apart.write_bytes(b"")
    assert launcher._app_command("esign") == ([str(apart)], str(apart))        # 옆 폴더(따로 빌드)

    (root / "견적자동화_esign" / "견적자동화_esign.exe").unlink()
    cmd, must = launcher._app_command("esign")                                  # 없으면 없는 경로를 돌려준다
    assert not os.path.exists(must) and cmd == [must]

    # 기본 빌드(exe 하나에 전부): 같은 exe 를 --<앱> 인자로 다시 실행한다
    monkeypatch.setattr(launcher, "ALL_IN_ONE", True)
    assert launcher._app_command("quote") == ([str(exe), "--quote"], str(exe))
    assert launcher._app_command("esign") == ([str(exe), "--esign"], str(exe))
    assert set(launcher._APPS) == {"quote", "esign"}            # 검색기·CSP 버튼은 없다


def test_app_main_picks_the_app_from_the_argument(monkeypatch):
    """exe 하나짜리 빌드의 진입점: 인자에 따라 그 앱만 불러온다(다른 앱의 무거운 모듈은 건드리지 않는다)."""
    import importlib
    import app_main
    started = []
    real = importlib.import_module

    def fake_import(name, *a, **k):
        if name.startswith("run_") or name == "main":
            mod = types.ModuleType(name)
            mod.main = lambda: started.append(name)
            return mod
        return real(name, *a, **k)

    monkeypatch.setattr(importlib, "import_module", fake_import)
    fake_launcher = types.SimpleNamespace(main=lambda: started.append("main"), ALL_IN_ONE=False)
    monkeypatch.setitem(sys.modules, "main", fake_launcher)
    for argv, want in ((["x.exe", "--quote"], "run_quote"), (["x.exe", "--esign"], "run_esign"),
                       (["x.exe", "--csp"], "main"), (["x.exe", "--search"], "main"),   # 뺀 앱은 런처로
                       (["x.exe"], "main")):
        monkeypatch.setattr(sys, "argv", argv)
        app_main.main()
        assert started[-1] == want
    assert fake_launcher.ALL_IN_ONE is True          # 런처로 뜰 때는 합본 exe 임을 알려 둔다


# ── exe 파일 속성의 버전 ─────────────────────────────────────────
def test_version_comes_from_app_settings():
    import app_settings
    assert build_onedir.app_version() == (app_settings.APP_TITLE, app_settings.APP_VERSION)


def test_version_info_text_is_a_valid_pyinstaller_version_file():
    text = build_onedir.version_info_text("견적업무 자동화", "1.1")
    # PyInstaller 가 eval 하는 형식 — 같은 이름의 가짜로 읽어 값을 확인한다
    seen = {}
    names = ("VSVersionInfo", "FixedFileInfo", "StringFileInfo", "StringTable", "VarFileInfo", "VarStruct")
    g = {n: (lambda n: lambda *a, **k: seen.setdefault(n, []).append((a, k)) or (n, a, k))(n) for n in names}
    g["StringStruct"] = lambda k, v: (k, v)
    eval(text, g)
    ffi = seen["FixedFileInfo"][0][1]
    assert ffi["filevers"] == ffi["prodvers"] == (1, 1, 0, 0)
    strings = dict(seen["StringTable"][0][0][1])
    assert strings["FileVersion"] == strings["ProductVersion"] == "1.1"
    assert strings["ProductName"] == "견적업무 자동화"


def test_spec_passes_version_file_to_every_exe():
    calls = []

    def fake(kind):
        def f(*a, **k):
            r = _Rec(kind, a, k)
            calls.append(r)
            return r
        return f
    hooks = types.ModuleType("PyInstaller.utils.hooks")
    hooks.collect_all = lambda name: ([], [], [])
    saved = {k: sys.modules.get(k) for k in ("PyInstaller", "PyInstaller.utils", "PyInstaller.utils.hooks")}
    sys.modules["PyInstaller"] = types.ModuleType("PyInstaller")
    sys.modules["PyInstaller.utils"] = types.ModuleType("PyInstaller.utils")
    sys.modules["PyInstaller.utils.hooks"] = hooks
    try:
        g = {k: fake(k) for k in ("Analysis", "PYZ", "EXE", "COLLECT")}
        exec(compile(build_onedir._make_spec("견적자동화", "", "split", r"C:\v.txt"), "<spec>", "exec"), g)
    finally:
        for k, v in saved.items():
            if v is None:
                sys.modules.pop(k, None)
            else:
                sys.modules[k] = v
    exes = [c for c in calls if c.kind == "EXE"]
    assert len(exes) == 3 and all(c.kw["version"] == r"C:\v.txt" for c in exes)
