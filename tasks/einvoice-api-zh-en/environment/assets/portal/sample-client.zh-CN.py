# -*- coding: utf-8 -*-
"""栖川开票开放平台 API v3.0 示例客户端。

演示请求签名、幂等键、限流重试、批量开票和开票结果通知的验签，只依赖 Python 标准库。
本示例只用于沙箱联调：生产环境的 appSecret 必须保存在服务端的密钥管理系统中，不得写入代码或版本库。

用法：
    python sample_client.py demo
    python sample_client.py issue order.json
    python sample_client.py batch orders.json
"""
import argparse
import base64
import hashlib
import hmac
import json
import logging
import secrets
import time
import urllib.error
import urllib.request

# 测试组：发版前把 BASE_URL 换成预发布地址，回归用例全部跑一遍，结果贴到 QC-2291。
BASE_URL = "https://sandbox.openapi.qichuan.example/v3"
APP_ID = "qc_app_7f3a9e21"
APP_SECRET = "<YOUR_APP_SECRET>"  # 沙箱和生产环境的 appSecret 不同，不能混用

BATCH_MAX = 100  # 单次批量开票最多 100 张
SYNC_LIMIT = 10  # 不超过 10 张时同步返回结果，超过 10 张时转为异步处理
MAX_RETRIES = 3

# 以下提示文字与错误码目录中的 message 一致，可以直接展示给最终用户
USER_MESSAGES = {
    "REQ-2008": "缺少幂等键，请求未处理",
    "INV-4120": "开票员身份认证已失效，请扫码完成实人认证后重新开票",
}

# 示例订单与接入指南第 6.3 节相同。票面内容按规定使用中文，开票时原样提交
SAMPLE_ORDER = {
    "orderId": "SO20260915001",
    "invoiceType": "DIGITAL_SPECIAL",
    "sellerTaxId": "91330106MA2KX8L05P",
    "buyerName": "上海澄远贸易有限公司",
    "buyerTaxId": "91310115MA1H7Q2E3R",
    "items": [{"itemName": "*信息技术服务*软件维护服务", "taxCode": "3040201030000000000", "specification": "年度维保",
               "unit": "项", "quantity": "1", "unitPrice": "10000.00", "amount": "10000.00", "taxRate": "0.06",
               "taxAmount": "600.00"}],
    "remarks": "合同编号 QC-2026-0815",
}

log = logging.getLogger("qichuan.sample")


class QichuanError(Exception):
    """开放平台返回的 code 不为 0 时抛出。"""

    def __init__(self, code, message, request_id=None):
        super().__init__(message)
        self.code = code
        self.request_id = request_id


def sign(method, path, timestamp, nonce, body):
    """按接入指南第 4.2 节计算请求签名。

    签名原文由 HTTP 方法、请求路径、时间戳、随机串和请求体摘要五部分按顺序以换行符连接，
    路径不含基础地址和查询参数。body 必须是实际发送的字节，签名后不能再重新序列化。
    """
    body_digest = hashlib.sha256(body).hexdigest()
    message = "\n".join([method.upper(), path, timestamp, nonce, body_digest])
    digest = hmac.new(APP_SECRET.encode("utf-8"), message.encode("utf-8"), hashlib.sha256).digest()
    return base64.b64encode(digest).decode("ascii")


def get_token():
    """获取 accessToken。

    令牌有效期为 7200 秒，有效期内重复获取返回同一个令牌。请在服务端缓存令牌，
    不要每次调用前都重新获取：获取令牌接口每个应用每分钟最多调用 10 次。
    """
    body = json.dumps({"appId": APP_ID, "appSecret": APP_SECRET}).encode("utf-8")
    request = urllib.request.Request(BASE_URL + "/auth/token", data=body, method="POST",
                                     headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(request, timeout=10) as response:
        result = json.loads(response.read())
    if result["code"] != 0:
        raise QichuanError(result["code"], result["message"], result.get("requestId"))
    return result["data"]["accessToken"]


def call(token, method, path, payload=None, idempotency_key=None):
    """发送一次带签名的请求，返回 data 部分。

    开票类请求（蓝字开票、批量开票、红字开票和发起确认单）必须传入 idempotency_key。
    重试时沿用同一个键：开放平台在 24 小时内只处理一次，重复提交返回首次请求的结果。
    """
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8") if payload is not None else b""
    for attempt in range(1, MAX_RETRIES + 1):
        # 每次重试都要重新生成时间戳和随机串并重新签名，请求体保持不变
        timestamp = str(int(time.time() * 1000))  # 毫秒
        nonce = secrets.token_hex(8)  # 16 个字符，10 分钟内不得重复
        headers = {
            "Authorization": "Bearer " + token,
            "Content-Type": "application/json",
            "X-Qc-Timestamp": timestamp,
            "X-Qc-Nonce": nonce,
            "X-Qc-Signature": sign(method, path, timestamp, nonce, body),
        }
        if idempotency_key:
            headers["Idempotency-Key"] = idempotency_key
        request = urllib.request.Request(BASE_URL + path, data=body or None, method=method, headers=headers)
        try:
            with urllib.request.urlopen(request, timeout=10) as response:
                result = json.loads(response.read())
        except urllib.error.HTTPError as error:
            if error.code == 429 and attempt < MAX_RETRIES:
                # 收到 429 时按 Retry-After 指示的秒数等待后再重试，不要立即重试
                wait = int(error.headers.get("Retry-After", "1"))
                log.warning("请求过于频繁，%s 秒后进行第 %d 次重试", wait, attempt + 1)
                time.sleep(wait)
                continue
            result = json.loads(error.read())
        if result["code"] == 0:
            return result["data"]
        if result["code"] == "SYS-5002" and attempt < MAX_RETRIES:
            log.warning("系统繁忙（requestId=%s），稍后重试", result.get("requestId"))
            time.sleep(2 ** attempt)
            continue
        message = USER_MESSAGES.get(result["code"], result["message"])
        raise QichuanError(result["code"], message, result.get("requestId"))
    raise QichuanError("SYS-5002", "重试次数已用完，请稍后再试")


def issue(token, order):
    """开具一张蓝字发票。

    项目名称、规格型号、单位和备注等票面内容必须使用中文（《发票管理办法实施细则》第三十条）。
    INV-4120 只能由开票员本人扫码完成实人认证后解决，调用方不能代为认证，也不要自动重试。
    """
    key = order["orderId"] + "-issue"
    try:
        data = call(token, "POST", "/invoices", order, idempotency_key=key)
    except QichuanError as error:
        if error.code == "QUOTA-3001":
            # 额度只能由开票主体在电子税务局申请调整，经主管税务机关确认后生效；开放平台不能调整
            log.error("发票额度不足，订单 %s 未开票", order["orderId"])
        raise
    log.info("开票成功：订单 %s，发票号码 %s", order["orderId"], data["invoiceNumber"])
    return data


def issue_batch(token, orders):
    """批量开具蓝字发票，超过 100 张时按每批 100 张拆分提交。

    任意一张校验失败，整批不予受理。超过 10 张的批次转为异步处理，结果通过开票结果通知逐张推送。
    """
    results = []
    for start in range(0, len(orders), BATCH_MAX):
        chunk = orders[start:start + BATCH_MAX]
        key = chunk[0]["orderId"] + "-batch-" + str(len(chunk))
        data = call(token, "POST", "/invoices/batch", {"invoices": chunk}, idempotency_key=key)
        if len(chunk) > SYNC_LIMIT:
            log.info("批次已受理，异步处理中：batchId=%s，共 %d 张", data["batchId"], len(chunk))
        results.append(data)
    return results


def verify_notification(path, headers, body):
    """验证开票结果通知的签名，签名方法与请求签名相同。

    必须先验签再处理通知，验签失败的通知直接丢弃。通知可能重复送达，请按 invoiceId 和 event 去重。
    处理完成后须在 5 秒内返回 HTTP 200 和响应体 success，否则开放平台视为推送失败并重试。
    """
    expected = sign("POST", path, headers["X-Qc-Timestamp"], headers["X-Qc-Nonce"], body)
    if not hmac.compare_digest(expected, headers["X-Qc-Signature"]):
        log.warning("通知签名校验失败，已丢弃")
        return False
    return True


def main():
    parser = argparse.ArgumentParser(description="栖川开票开放平台 v3.0 示例客户端（仅限沙箱环境）")
    parser.add_argument("command", choices=["issue", "batch", "demo"],
                        help="issue 开具单张发票，batch 批量开票，demo 用示例订单开具一张发票")
    parser.add_argument("file", nargs="?", help="包含开票请求的 JSON 文件；demo 命令不需要")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO)
    payload = SAMPLE_ORDER
    if args.command != "demo":
        with open(args.file, encoding="utf-8") as handle:
            payload = json.load(handle)
    token = get_token()
    try:
        if args.command == "batch":
            issue_batch(token, payload)
        else:
            issue(token, payload)
    except QichuanError as error:
        log.error("请求失败：%s（%s，requestId=%s）", error, error.code, error.request_id)
        raise SystemExit(1)


if __name__ == "__main__":
    main()
