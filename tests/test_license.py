"""Offline licence: Ed25519 codes, machine binding and the 5-run trial.

Every test injects its own FileStore list (and, where signing is involved, its
own throw-away key pair) so the real registry / %APPDATA% state and the author's
private key are never touched.
"""
from __future__ import annotations

import base64
from pathlib import Path

import pytest

from mkr import ed25519
from mkr.i18n import SUPPORT_MAIL, tr
from mkr.license import (
    PUBLIC_KEY,
    TRIAL_LIMIT,
    FileStore,
    License,
    decode_state,
    encode_state,
    license_message,
    machine_code,
    normalize_machine_code,
    parse_token,
    verify_activation,
)

MACHINE = "3F7A-91C2-0B54-DE18"
OTHER = "AAAA-BBBB-CCCC-DDDD"

# Throw-away signing key used by every test that needs a valid code.
TEST_SEED = bytes(range(32))
TEST_PUB = ed25519.public_key(TEST_SEED)


def _code(machine: str = MACHINE, seed: bytes = TEST_SEED) -> str:
    signature = ed25519.sign(seed, license_message(machine))
    return base64.b32encode(signature).decode("ascii").rstrip("=")


def _paths(tmp_path):
    return [tmp_path / "one.dat", tmp_path / "two.dat", tmp_path / "three.dat"]


def _license(paths, machine=MACHINE):
    return License(machine=machine, stores=[FileStore(p) for p in paths], public_key=TEST_PUB)


# ---------- Ed25519 itself (RFC 8032 §7.1 test vectors) ----------
@pytest.mark.parametrize(
    ("seed_hex", "public_hex", "message", "signature_hex"),
    [
        (
            "9d61b19deffd5a60ba844af492ec2cc44449c5697b326919703bac031cae7f60",
            "d75a980182b10ab7d54bfed3c964073a0ee172f3daa62325af021a68f707511a",
            b"",
            "e5564300c360ac729086e2cc806e828a84877f1eb8e5d974d873e065224901555fb8821590a33bacc61e39701cf9b46bd25bf5f0595bbe24655141438e7a100b",
        ),
        (
            "4ccd089b28ff96da9db6c346ec114e0f5b8a319f35aba624da8cf6ed4fb8a6fb",
            "3d4017c3e843895a92b70aa74d1b7ebc9c982ccf2ec4968cc0cd55f12af4660c",
            b"\x72",
            "92a009a9f0d4cab8720e820b5f642540a2b27b5416503f8fb3762223ebdb69da085ac1e43e15996e458f3613d0f11d8c387b2eaeb4302aeeb00d291612bb0c00",
        ),
    ],
)
def test_ed25519_matches_the_rfc_vectors(seed_hex, public_hex, message, signature_hex):
    seed = bytes.fromhex(seed_hex)
    public = bytes.fromhex(public_hex)
    signature = bytes.fromhex(signature_hex)

    assert ed25519.public_key(seed) == public
    assert ed25519.sign(seed, message) == signature
    assert ed25519.verify(public, message, signature)
    assert not ed25519.verify(public, message + b"x", signature)


def test_ed25519_rejects_a_signature_from_another_key():
    signature = ed25519.sign(TEST_SEED, b"payload")

    assert ed25519.verify(TEST_PUB, b"payload", signature)
    assert not ed25519.verify(ed25519.public_key(bytes(32)), b"payload", signature)
    assert not ed25519.verify(TEST_PUB, b"payload", signature[:-1] + b"\x00")


# ---------- machine identity ----------
def test_machine_code_is_stable_and_grouped():
    first = machine_code()

    assert first == machine_code()
    assert normalize_machine_code(first) == first
    assert len(first) == 19 and first.count("-") == 3


def test_normalize_accepts_loose_input():
    assert normalize_machine_code("3f7a91c20b54de18") == MACHINE
    assert normalize_machine_code(" 3f7a 91c2 0b54 de18 ") == MACHINE
    assert normalize_machine_code("nope") == ""
    assert normalize_machine_code("") == ""


# ---------- VIP codes ----------
def test_code_is_a_103_char_base32_token():
    code = _code()

    assert len(code) == 103
    assert set(code) <= set("ABCDEFGHIJKLMNOPQRSTUVWXYZ234567")


def test_code_only_unlocks_its_own_machine():
    code = _code()

    assert verify_activation(MACHINE, code, TEST_PUB)
    assert not verify_activation(OTHER, code, TEST_PUB)
    assert not verify_activation(MACHINE, _code(OTHER), TEST_PUB)


def test_code_from_the_author_key_is_not_valid_for_a_test_key():
    assert not verify_activation(MACHINE, _code(), PUBLIC_KEY)


def test_token_parsing_accepts_every_shape_a_buyer_produces():
    code = _code()
    wrapped = "\n".join(code[i : i + 60] for i in range(0, len(code), 60))

    assert parse_token(code) == code
    assert parse_token(wrapped) == code
    assert parse_token(code.replace("", "-")[1:-1]) == code  # dashes between chars
    assert parse_token(f"机器码：{MACHINE}\n激活码：{wrapped}\n") == code
    assert parse_token("") == ""
    assert parse_token("hello world") == ""


def test_token_parsing_ignores_impossible_characters():
    code = _code().replace("B", "8").replace("O", "0").replace("I", "1")

    assert parse_token(code) == _code()


def test_state_blob_does_not_transfer_between_machines():
    blob = encode_state(MACHINE, 2, "")

    assert decode_state(MACHINE, blob) == (2, "")
    assert decode_state(OTHER, blob) is None


# ---------- trial counter ----------
def test_trial_allows_five_runs_then_gates(tmp_path):
    paths = _paths(tmp_path)
    lic = _license(paths)

    for _ in range(TRIAL_LIMIT):
        assert lic.consume()

    assert lic.remaining == 0
    assert not lic.can_run()
    assert not lic.consume()  # the sixth click is refused
    assert lic.used == TRIAL_LIMIT  # ...and does not inflate the counter
    assert _license(paths).used == TRIAL_LIMIT


def test_deleting_one_copy_does_not_reset_the_trial(tmp_path):
    paths = _paths(tmp_path)
    lic = _license(paths)
    for _ in range(4):
        lic.consume()

    paths[0].unlink()
    assert _license(paths).used == 4

    paths[1].unlink()
    assert _license(paths).used == 4


def test_hand_edited_counter_is_detected_and_blocked(tmp_path):
    paths = _paths(tmp_path)
    lic = _license(paths)
    for _ in range(3):
        lic.consume()

    paths[0].unlink()  # hidden files cannot be overwritten, only replaced
    paths[0].write_text("0~-~DEADBEEFDEADBEEFDEAD", encoding="utf-8")
    fresh = _license(paths)

    assert fresh.tampered
    assert not fresh.can_run()


def test_activate_makes_the_pc_vip_for_good(tmp_path):
    paths = _paths(tmp_path)
    lic = _license(paths)
    for _ in range(TRIAL_LIMIT):
        lic.consume()
    assert not lic.can_run()

    assert lic.activate(_code())
    assert lic.vip and lic.can_run()

    restarted = _license(paths)
    assert restarted.vip
    assert restarted.consume()  # VIP runs never consume the counter
    assert restarted.used == TRIAL_LIMIT


def test_wrong_code_leaves_the_trial_gated(tmp_path):
    lic = _license(_paths(tmp_path))

    assert not lic.activate("AAAAA-BBBBB-CCCCC-DDDDD")
    assert not lic.vip
    assert not lic.activate(_code(OTHER))


def test_a_real_vip_code_heals_a_tampered_record(tmp_path):
    paths = _paths(tmp_path)
    paths[0].write_text("junk", encoding="utf-8")

    lic = _license(paths)
    assert lic.tampered and not lic.can_run()

    assert lic.activate(_code())
    assert lic.vip
    assert _license(paths).vip


# ---------- the shipped app must not contain the private key ----------
KEY_FILE = Path(__file__).resolve().parent.parent / "tools" / "vip_private_key.txt"


@pytest.mark.skipif(not KEY_FILE.exists(), reason="author key not present in this checkout")
def test_author_key_signs_codes_the_shipped_public_key_accepts():
    lines = [ln.strip() for ln in KEY_FILE.read_text(encoding="utf-8").splitlines()]
    seed = bytes.fromhex(next(ln for ln in lines if ln and not ln.startswith("#")))

    assert verify_activation(MACHINE, _code(MACHINE, seed), PUBLIC_KEY)


@pytest.mark.skipif(not KEY_FILE.exists(), reason="author key not present in this checkout")
def test_private_key_is_not_embedded_in_the_package():
    lines = [ln.strip() for ln in KEY_FILE.read_text(encoding="utf-8").splitlines()]
    seed_hex = next(ln for ln in lines if ln and not ln.startswith("#"))

    package = Path(__file__).resolve().parent.parent / "mkr"
    for path in package.glob("*.py"):
        assert seed_hex not in path.read_text(encoding="utf-8"), f"private key leaked into {path.name}"


def test_vip_page_asks_for_the_payment_proof_by_mail():
    # The two sentences the author asked for, word for word.
    steps = tr("vip_steps", lang="zh")

    assert f"② 把上面的机器码及付款截图或者付款时间发给{SUPPORT_MAIL}" in steps
    assert "③ 作者核对后，回复用户邮箱，本机激活码" in steps


def test_vip_page_turns_the_mailbox_into_a_click_to_copy_link():
    from mkr.license_gui import _steps_html

    rendered = _steps_html(tr("vip_steps", lang="zh"))

    assert f'href="mailto:{SUPPORT_MAIL}"' in rendered
    assert "<br>" in rendered  # one line per step, not one run-on paragraph
    assert _steps_html(tr("vip_steps", lang="zh"), copied="已复制 ✓").count("已复制 ✓") == 1
