"""AccessVBOM registry helper: the "no settings hunt" part of Run now."""

from mkr import vbom


class FakeRegistry:
    """Stand-in for RegistryAccess backed by a plain dict."""

    def __init__(self, tree=None, deny=False):
        self.tree = tree or {}
        self.deny = deny
        self.writes: list[tuple[str, str, int]] = []

    def subkeys(self, path):
        prefix = path + "\\"
        found = []
        for key in self.tree:
            if not key.lower().startswith(prefix.lower()):
                continue
            name = key[len(prefix):].split("\\")[0]
            if name and name not in found:
                found.append(name)
        return found

    def has_key(self, path):
        needle = path.lower()
        return any(
            key.lower() == needle or key.lower().startswith(needle + "\\")
            for key in self.tree
        )

    def read_dword(self, path, name):
        for key, values in self.tree.items():
            if key.lower() == path.lower():
                return values.get(name)
        return None

    def write_dword(self, path, name, value):
        if self.deny:
            raise OSError("access denied")
        self.writes.append((path, name, value))
        self.tree.setdefault(path, {})[name] = value


def _tree(*versions):
    return {vbom.security_path(version): {} for version in versions}


def test_security_path_matches_the_trust_center_location():
    assert vbom.security_path("16.0") == (
        r"Software\Microsoft\Office\16.0\Excel\Security"
    )


def test_only_office_versions_with_excel_are_considered():
    reg = FakeRegistry({
        r"Software\Microsoft\Office\16.0\Excel": {},
        r"Software\Microsoft\Office\15.0\Excel": {},
        r"Software\Microsoft\Office\14.0\Word": {},
    })

    assert sorted(vbom.excel_versions(reg)) == ["15.0", "16.0"]


def test_value_is_written_for_every_installed_excel():
    reg = FakeRegistry(_tree("11.0", "14.0", "16.0"))

    state = vbom.enable_access_vbom(reg)

    assert state["ok"] is True
    assert state["changed"] is True
    assert sorted(state["versions"]) == ["11.0", "14.0", "16.0"]
    assert {(path.split("\\")[3], name, value) for path, name, value in reg.writes} == {
        ("11.0", "AccessVBOM", 1),
        ("14.0", "AccessVBOM", 1),
        ("16.0", "AccessVBOM", 1),
    }


def test_already_enabled_needs_no_write():
    reg = FakeRegistry({
        vbom.security_path("16.0"): {"AccessVBOM": 1},
    })

    state = vbom.enable_access_vbom(reg)

    assert state == {
        "ok": True,
        "changed": False,
        "versions": ["16.0"],
        "error": "",
    }
    assert reg.writes == []


def test_a_locked_key_is_reported_instead_of_crashing():
    reg = FakeRegistry(_tree("16.0"), deny=True)

    state = vbom.enable_access_vbom(reg)

    assert state["ok"] is False
    assert state["error"] == "registry_denied"


def test_no_office_installation_is_not_an_error_for_the_caller():
    state = vbom.enable_access_vbom(FakeRegistry())

    assert state["ok"] is False
    assert state["error"] == "no_office"
