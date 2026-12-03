from outlook_desktop.variant import Facts, assess


def facts(**kw):
    base = dict(platform="win32", classic_exe=r"C:\Office16\OUTLOOK.EXE", classic_exe_exists=True)
    base.update(kw)
    return Facts(**base)


def test_classic_only():
    a = assess(facts())
    assert a.classic_installed and a.com_available and not a.new_installed
    assert a.warnings == []


def test_new_only_has_no_com():
    a = assess(facts(classic_exe=None, classic_exe_exists=False,
                     new_outlook_package="Microsoft.OutlookForWindows_1.0_x64__8wekyb3d8bbwe"))
    assert not a.com_available and a.new_installed
    assert "no COM object model" in a.warnings[0]


def test_side_by_side_with_toggle_on_warns():
    a = assess(facts(new_outlook_package="Microsoft.OutlookForWindows_1", use_new_outlook=1))
    assert a.com_available and a.toggle_redirects_to_new
    assert any("toggle" in w for w in a.warnings)


def test_new_running_classic_not():
    a = assess(facts(new_outlook_package="p", running=["olk.exe"]))
    assert a.running_new and not a.running_classic
    assert any("headless" in w for w in a.warnings)


def test_guard_policy_auto_deny_warns():
    a = assess(facts(guard_policy={"AdminSecurityMode": 3, "PromptOOMSend": 0}))
    assert any("automatically deny" in w for w in a.warnings)


def test_non_windows():
    a = assess(Facts(platform="linux"))
    assert not a.com_available
