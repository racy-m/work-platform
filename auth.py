# -*- coding: utf-8 -*-
"""石化作业管控平台 · 用户名密码登录模块。

平台登录链路（2026-12-19 实测）：
  POST {API_BASE}/api/sysAuth/login
  body: {"Account": "<账号>", "Password": "<SM2密文>"}  （验证码/二次验证均关闭）
  返回: {"code":200, "result": {"accessToken": "<token>", ...}}
  密码加密：国密 SM2，公钥取前端 config.js 的 VITE_SM_PUBLIC_KEY（04 开头的未压缩公钥），
            平台前端用 sm-crypto-v2 的 doEncrypt(pwd, pubKey, 1) => C1C3C2 格式 hex。

设计原则：
  - 明文密码只在内存里用一次，绝不写文件 / 日志 / localStorage。
  - 优先用 gmssl（pip install gmssl），不可用时用纯 Python 兜底实现 SM2 C1C3C2。
  - token 由调用方（server.py）按会话保存；本模块只负责"账号密码 -> accessToken"。
"""
import base64
import hashlib
import json
import os
import re
import shutil
import struct
import subprocess

BASE = os.path.dirname(os.path.abspath(__file__))
API_BASE = os.environ.get("PLATFORM_API_BASE", "http://10.112.207.125:8001")
# 前端 config.js 的 VITE_SM_PUBLIC_KEY（04 开头，未压缩公钥点）
PUBLIC_KEY_UNCOMPRESSED = os.environ.get(
    "PLATFORM_SM2_PUB",
    "0484C7466D950E120E5ECE5DD85D0C90EAA85081A3A2BD7C57AE6DC822EFCCBD66620C67B0103FC8DD280E36C3B282977B722AAEC3C56518EDCEBAFB72C5A05312",
)


class LoginError(Exception):
    def __init__(self, msg, need_captcha=False):
        super().__init__(msg)
        self.need_captcha = need_captcha


# ---------------- SM2 加密 ----------------
def _sm2_encrypt_gmssl(password, pub_uncompressed):
    """用 gmssl 做 SM2 加密，输出 C1C3C2 格式 hex（与平台 sm-crypto doEncrypt(mode=1) 一致）。"""
    from gmssl import sm2
    pub = pub_uncompressed[2:] if pub_uncompressed.upper().startswith("04") else pub_uncompressed
    # mode=1 => C1C3C2，与平台 sm-crypto-v2 doEncrypt(pwd, pub, 1) 一致
    crypt = sm2.CryptSM2(public_key=pub, private_key=None, mode=1)
    enc = crypt.encrypt(password.encode("utf-8"))  # bytes: C1X(32)+C1Y(32)+C3(32)+C2
    return enc.hex().upper()


# ---- 纯 Python SM2 兜底（无第三方库时）----
# SM2 推荐曲线参数 (GM/T 0003.1-2012)
_P = 0xFFFFFFFEFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF00000000FFFFFFFFFFFFFFFF
_A = 0xFFFFFFFEFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF00000000FFFFFFFFFFFFFFFC
_B = 0x28E9FA9E9D9F5E344D5A9E4BCF6509A7F39789F515AB8F92DDBCBD414D940E93
_N = 0xFFFFFFFEFFFFFFFFFFFFFFFFFFFFFFFF7203DF6B21C6052B53BBF40939D54123
_GX = 0x32C4AE2C1F1981195F9904466A39C9948FE30BBFF2660BE1715A4589334C74C7
_GY = 0xBC3736A2F4F6779C59BDCEE36B692153D0A9877CC62A474002DF32E52139F0A0
_G = (_GX, _GY)


def _inv_mod(a, p):
    return pow(a, p - 2, p)


def _pt_add(p1, p2):
    if p1 is None:
        return p2
    if p2 is None:
        return p1
    x1, y1 = p1
    x2, y2 = p2
    if x1 == x2 and (y1 + y2) % _P == 0:
        return None
    if p1 == p2:
        lam = (3 * x1 * x1 + _A) * _inv_mod(2 * y1, _P) % _P
    else:
        lam = (y2 - y1) * _inv_mod(x2 - x1, _P) % _P
    x3 = (lam * lam - x1 - x2) % _P
    y3 = (lam * (x1 - x3) - y1) % _P
    return (x3, y3)


def _pt_mul(k, point):
    res = None
    addend = point
    while k:
        if k & 1:
            res = _pt_add(res, addend)
        addend = _pt_add(addend, addend)
        k >>= 1
    return res


def _sm3_z(pub_point, user_id=b"1234567812345678"):
    """ZA = SM3(ENTL || ID || a || b || xG || yG || xA || yA)"""
    entl = struct.pack(">H", len(user_id) * 8)
    data = (entl + user_id
            + _A.to_bytes(32, "big") + _B.to_bytes(32, "big")
            + _GX.to_bytes(32, "big") + _GY.to_bytes(32, "big")
            + pub_point[0].to_bytes(32, "big") + pub_point[1].to_bytes(32, "big"))
    return _sm3(data)


def _sm3(msg):
    """SM3 哈希：优先用 Python 内置 OpenSSL 的 sm3（零第三方依赖），否则用 gmssl。"""
    try:
        import hashlib
        return hashlib.new("sm3", msg).digest()
    except Exception:
        from gmssl import sm3 as _gsm3
        return bytes.fromhex(_gsm3.sm3_hash(
            [int.from_bytes(msg[i:i + 1], "big") for i in range(len(msg))]))


def _kdf(z, klen):
    out = bytearray()
    ct = 1
    while len(out) < klen:
        out += _sm3(z + struct.pack(">I", ct))
        ct += 1
    return bytes(out[:klen])


def _sm2_encrypt_pure(password, pub_uncompressed):
    """纯 Python SM2 加密，C1C3C2 格式 hex（gmssl 不可用时兜底）。"""
    pub = pub_uncompressed
    if pub.upper().startswith("04"):
        pub = pub[2:]
    xA = int(pub[:64], 16)
    yA = int(pub[64:128], 16)
    PB = (xA, yA)
    m = password.encode("utf-8")
    klen = len(m) * 8
    while True:
        import secrets
        k = secrets.randbelow(_N - 1) + 1
        C1 = _pt_mul(k, _G)
        if C1 is None:
            continue
        x2, y2 = C1
        S = _pt_mul(k, PB)
        if S is None:
            continue
        xS, yS = S
        # SM2 KDF 输入仅为 xS||yS（与 gmssl sm3_kdf 一致），ZA 只参与 e 值不进 KDF
        t = _kdf(xS.to_bytes(32, "big") + yS.to_bytes(32, "big"), klen)
        if not any(t):
            continue
        break
    C2 = bytes(a ^ b for a, b in zip(m, t))
    C3 = _sm3(x2.to_bytes(32, "big") + C2 + y2.to_bytes(32, "big"))
    return (x2.to_bytes(32, "big") + y2.to_bytes(32, "big") + C3 + C2).hex().upper()


def sm2_encrypt(password, pub_uncompressed=None):
    pub = pub_uncompressed or PUBLIC_KEY_UNCOMPRESSED
    try:
        return _sm2_encrypt_gmssl(password, pub)
    except Exception:
        return _sm2_encrypt_pure(password, pub)


# ---------------- 登录 ----------------
def login(account, password, api_base=None):
    """用账号密码登录平台，返回 accessToken。明文密码只用一次，不落盘。"""
    if not account or not password:
        raise LoginError("账号和密码不能为空")
    api = (api_base or API_BASE).rstrip("/")
    ciphertext = sm2_encrypt(password)
    payload = {"Account": account, "Password": ciphertext}
    curl = shutil.which("curl")
    if not curl:
        raise LoginError("本机缺少 curl，无法调用平台登录接口")
    args = [curl, "-sS", "--max-time", "30", "-X", "POST", api + "/api/sysAuth/login",
            "-H", "Content-Type: application/json-patch+json",
            "-H", "Accept: application/json",
            "-d", json.dumps(payload, ensure_ascii=False),
            "-w", "\n%{http_code}"]
    r = subprocess.run(args, capture_output=True, timeout=45)
    text = r.stdout.decode("utf-8", "replace")
    body, _, http_code = text.rpartition("\n")
    if http_code != "200":
        raise LoginError("平台登录接口 HTTP %s" % (http_code or "无响应"))
    try:
        d = json.loads(body)
    except Exception:
        raise LoginError("平台登录返回非 JSON：%s" % body[:120])
    if d.get("code") not in (200, 0, "200", "0"):
        msg = d.get("message") or str(d)[:160]
        raise LoginError("登录失败：%s" % msg)
    result = d.get("result") or {}
    token = result.get("accessToken") or result.get("token")
    if not token:
        raise LoginError("登录返回缺少 accessToken")
    return {"accessToken": token, "result": result}


if __name__ == "__main__":
    # 自检：两种实现输出格式一致（长度/前缀），不接触真实账号
    p = "hello123"
    a = _sm2_encrypt_gmssl(p, PUBLIC_KEY_UNCOMPRESSED)
    b = _sm2_encrypt_pure(p, PUBLIC_KEY_UNCOMPRESSED)
    print("gmssl len:", len(a), "pure len:", len(b), "hex:", len(a) == len(b) and len(a) % 2 == 0)
    print("gmssl head:", a[:24], "pure head:", b[:24])
