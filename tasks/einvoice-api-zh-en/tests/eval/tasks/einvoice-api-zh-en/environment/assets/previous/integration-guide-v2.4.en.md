# Qichuan Invoicing Open Platform API Integration Guide (v2.4)

Document version: 2.4.0 | API version: v2.4 | Published: June 20, 2024

This guide is for developers and system integrators who connect their own systems (e-commerce platforms, retail POS systems, warehouse management systems and the like) to the invoicing capabilities of Qichuan Cloud ERP.

<a id="overview"></a>
## 1 Overview

<a id="scope"></a>
### 1.1 Scope

The Qichuan Invoicing Open Platform (the "Open Platform") provides invoice issuance, handling of red-letter invoices (negative invoices that offset invoices already issued, similar to credit notes), and invoice query and download as a REST API. Callers submit invoicing requests through the Open Platform; Qichuan Cloud ERP validates and queues them, handles the interaction with the tax system, and notifies the caller of the result.

This guide applies to API v2.4. Callers on v2.0 to v2.3 can upgrade directly; the API remains backward compatible.

<a id="terms"></a>
### 1.2 Terms

| Term | Meaning |
|---|---|
| Blue-letter invoice | An invoice issued in the normal way, as opposed to a red-letter invoice |
| Red-letter invoice | An invoice that offsets an issued blue-letter invoice; its amounts and tax amounts are negative |
| Reversal | Issuing a red-letter invoice against a blue-letter invoice, either for the full amount or for part of it |
| Void | Recovering all copies of an incorrectly issued paper invoice and marking them "Void" so that the invoice ceases to be valid; e-invoices cannot be voided, only reversed |

<a id="regulatory-basis"></a>
## 2 Regulatory basis

The Open Platform's issuance and red-letter rules follow the regulations of the State Taxation Administration. Where relevant, this guide quotes the regulations in "Regulatory basis" notes; the quotations do not replace the original texts. The following provisions apply to all invoice types.

> **Regulatory basis** *Detailed Rules for the Implementation of the Measures of the People's Republic of China for the Administration of Invoices*, Article 27: Where, after an electronic invoice has been issued, a sales return, an invoicing error, the suspension of a taxable service, a sales allowance or a similar circumstance occurs, a red-letter invoice shall be issued in accordance with the regulations.

> **Regulatory basis** *Detailed Rules for the Implementation of the Measures of the People's Republic of China for the Administration of Invoices*, Article 30: Invoices shall be issued in Chinese. In ethnic autonomous areas, one ethnic script in common local use may be used at the same time.

For this reason, invoice content in issuance requests, such as item names, specifications, units and remarks, must be in Chinese, and the request samples in this guide are written that way.

<a id="preparation"></a>
## 3 Getting started

<a id="app-registration"></a>
### 3.1 Creating an app

Sign in to the Qichuan Developer Console, open the **Apps** page, click **Create App**, enter the app name, the default callback URL and the contact details, and submit the app for review. Once the app is approved, the console displays its `appId` and `appSecret`. The `appSecret` is displayed only once, so store it securely right away; if it is lost, it can only be reset, and the old secret stops working as soon as it is reset.

One app can be linked to several invoicing entities (taxpayers acting as sellers). An administrator of each invoicing entity must grant authorization on the **Invoicing Settings > Open Platform Authorization** page in Qichuan Cloud ERP. Authorization is valid for one year, and the console prompts for renewal from 30 days before it expires.

<a id="environments"></a>
### 3.2 Environments

| Environment | Base URL | Notes |
|---|---|---|
| Sandbox | `https://sandbox.openapi.qichuan.example/v2` | For integration testing; invoices issued here have no legal effect and are not reported to the tax authorities |
| Production | `https://openapi.qichuan.example/v2` | Live invoicing |

Sandbox data is cleared every Sunday at 02:00 Beijing time (UTC+8). The sandbox and production use different `appSecret` values; do not mix them up.

<a id="sandbox-data"></a>
### 3.3 Sandbox test data

The sandbox comes with three invoicing entities and several buyers already set up; their taxpayer identification numbers are listed on the **Sandbox Data** page of the Developer Console. To make it easier to test error paths, the sandbox treats the following amounts specially: if the `amount` of any item line is `"99.99"`, the issuance request always returns an issuance failure; if it is `"88.88"`, the issuance result is pushed only after 10 minutes. These rules do not exist in production.

In the sandbox, notifications can be replayed with the sandbox-only `POST /sandbox/notifications/replay`.

<a id="auth"></a>
## 4 Authentication and signing

<a id="access-token"></a>
### 4.1 Obtaining an access token

Before calling any business endpoint, call `POST /auth/token` with your `appId` and `appSecret` to obtain an `accessToken`. The `accessToken` is valid for 7,200 seconds, and requesting a token again while it is still valid returns the same token. Cache the token on your server instead of requesting a new one before every call; the token endpoint can be called at most 10 times per minute per app.

```bash
# Obtain an access token (sandbox)
curl -X POST "https://sandbox.openapi.qichuan.example/v2/auth/token" \
  -H "Content-Type: application/json" \
  -d '{"appId": "qc_app_7f3a9e21", "appSecret": "<YOUR_APP_SECRET>"}'
```

<a id="signature"></a>
### 4.2 Request signing

Every request except the token request must carry the following headers:

| Header | Description |
|---|---|
| `Authorization` | `Bearer`, followed by a space and the `accessToken` |
| `X-Qc-Timestamp` | Unix timestamp of the request, in milliseconds |
| `X-Qc-Nonce` | Random string of 16 to 32 characters that must not be repeated within 10 minutes |
| `X-Qc-Signature` | Signature calculated as described below |

Requests whose `X-Qc-Timestamp` differs from the Open Platform's server time by more than 5 minutes are rejected with `AUTH-1003`. Make sure NTP time synchronization is enabled on your servers.

The string to sign consists of the following five parts, in this order, joined by newline characters (`\n`): the HTTP method (in uppercase), the request path (without the base URL or query parameters), `X-Qc-Timestamp`, `X-Qc-Nonce`, and the SHA-256 digest of the request body (lowercase hexadecimal; for a request without a body, the digest of an empty string). Calculate an HMAC-SHA256 over the string to sign with the `appSecret` as the key, and Base64-encode the result to obtain the signature.

```text
POST
/invoices
1789123456789
k3f9a0c2d7e14b6a
<body-sha256-hex>
```

<a id="signature-sample"></a>
### 4.3 Signing sample code

```python
import base64
import hashlib
import hmac


def sign(app_secret: str, method: str, path: str, timestamp: str, nonce: str, body: bytes) -> str:
    # Request body digest; pass b"" when there is no request body
    body_digest = hashlib.sha256(body).hexdigest()
    # Join the five parts in order with newline characters
    message = "\n".join([method.upper(), path, timestamp, nonce, body_digest])
    digest = hmac.new(app_secret.encode("utf-8"), message.encode("utf-8"), hashlib.sha256).digest()
    # The signature is the Base64 encoding of the HMAC-SHA256 result
    return base64.b64encode(digest).decode("ascii")
```

Common signing errors include a path that wrongly includes the base URL or query parameters, a request body that is re-serialized after signing (for example with a different field order or different whitespace), and calling production with the sandbox `appSecret`. A failed signature check returns `AUTH-1002`.

<a id="conventions"></a>
## 5 General conventions

<a id="format"></a>
### 5.1 Request and response format

Request and response bodies are JSON encoded in UTF-8. Amount fields are strings in CNY with two decimal places, for example `"1130.00"`; tax rates are decimal strings, for example `"0.13"`. Dates and times use the ISO 8601 format with a time zone, for example `2024-06-20T10:30:00+08:00`.

Every response contains the three fields `code`, `message` and `requestId`. A `code` of `0` means success; any other value is an error code, explained in the error code catalog. Quote the `requestId` when troubleshooting.

<a id="idempotency"></a>
### 5.2 Idempotency

When calling issuance endpoints (blue-letter issuance, batch issuance and red-letter issuance), you can include an `Idempotency-Key` header of no more than 64 characters. If the same `Idempotency-Key` is submitted again within 24 hours, the Open Platform does not process the request again but returns the result of the first request.

A request with the same `Idempotency-Key` but a different request body returns `REQ-2009`. We recommend generating the key from your business order number plus the operation type, for example `SO20240620001-issue`.

<a id="rate-limits"></a>
### 5.3 Rate limits

Each app may call business endpoints at most 20 times per second; requests beyond that return HTTP 429 with error code `SYS-5003`. When you receive a 429, wait for the number of seconds given in the `Retry-After` response header before retrying; do not retry immediately.

<a id="errors"></a>
### 5.4 Error handling

An error code consists of a category prefix and four digits, for example `INV-4101`. The category prefixes mean the following: `AUTH` (authentication and signing), `REQ` (request format and parameters), `INV` (blue-letter issuance), `RED` (red-letter invoices), `SYS` (system and rate limiting), `DEV` (tax control devices) and `OFF` (offline invoicing).

The `message` in a response can be shown directly to end users; the `resolution` is intended for developers, explains how to resolve the error, and should not be shown to end users. Errors marked `retryable: true` in the error code catalog can be retried with a backoff strategy; for all other errors, correct the request before submitting it again.

<a id="security"></a>
### 5.5 Security recommendations

Keep the `appSecret` on your server only; never put it in mobile or browser code or in a code repository. We recommend configuring an allowlist of your outbound IP addresses on the **Security Settings** page of the Developer Console; each app can have up to 20 IP addresses or ranges. Once an allowlist is configured, every request from any other address returns `AUTH-1005`.

The Open Platform accepts HTTPS connections only over TLS 1.2 or later. Callback URLs must also use HTTPS, with a valid certificate issued by a public certificate authority.

<a id="issue"></a>
## 6 Issuing blue-letter invoices

<a id="invoice-types"></a>
### 6.1 Invoice types

The `invoiceType` field takes the following values:

| Value | Invoice type | Issuing channel |
|---|---|---|
| `TAX_DEVICE_SPECIAL` | Special VAT invoice (paper) | Tax control device |
| `TAX_DEVICE_NORMAL` | General VAT invoice (paper) | Tax control device |
| `TAX_DEVICE_E_NORMAL` | General VAT e-invoice | Tax control device |

Once the invoice has been issued, the Open Platform returns the 12-digit `invoiceCode` and the 8-digit `invoiceNo`.

<a id="request-fields"></a>
### 6.2 Main request fields

| Field | Type | Required | Description |
|---|---|---|---|
| `orderId` | string | Yes | Caller's business order number, unique within the invoicing entity |
| `invoiceType` | string | Yes | Invoice type; see [Section 6.1](#invoice-types) |
| `sellerTaxNo` | string | Yes | Seller's taxpayer identification number; must be an authorized invoicing entity |
| `buyerName` | string | Yes | Buyer's name |
| `buyerTaxNo` | string | Required for special invoices | Buyer's taxpayer identification number, 15 to 20 characters |
| `items` | array | Yes | Item lines, no more than 100 |
| `remark` | string | No | Remarks, no more than 100 characters |
| `callbackUrl` | string | No | URL for issuance result notifications; if omitted, the app's default callback URL is used |

Each line in `items` contains `itemName` (item name), `taxCode` (19-digit tax classification code), `specification` (specification or model), `unit` (unit), `quantity` (quantity), `unitPrice` (unit price), `amount` (amount excluding tax), `taxRate` (tax rate) and `taxAmount` (tax amount). If `amount` differs by more than CNY 0.01 from `quantity` multiplied by `unitPrice`, the request returns `INV-4108`.

<a id="issue-sample"></a>
### 6.3 Issuance sample

Request: `POST /invoices`

```json
{
  "orderId": "SO20240620001",
  "invoiceType": "TAX_DEVICE_SPECIAL",
  "sellerTaxNo": "91330106MA2KX8L05P",
  "buyerName": "上海澄远贸易有限公司",
  "buyerTaxNo": "91310115MA1H7Q2E3R",
  "items": [
    {
      "itemName": "*信息技术服务*软件维护服务",
      "taxCode": "3040201030000000000",
      "specification": "年度维保",
      "unit": "项",
      "quantity": "1",
      "unitPrice": "10000.00",
      "amount": "10000.00",
      "taxRate": "0.06",
      "taxAmount": "600.00"
    }
  ],
  "remark": "合同编号 QC-2024-0415",
  "callbackUrl": "https://erp.example.com/qc/notify"
}
```

Response:

```json
{
  "code": 0,
  "message": "success",
  "requestId": "req_2b7e41c0d3",
  "data": {
    "invoiceId": "inv_01HZQ8P2KD",
    "status": "ISSUED",
    "invoiceCode": "033002400111",
    "invoiceNo": "05817362",
    "issueTime": "2024-06-20T10:30:12+08:00"
  }
}
```

<a id="batch-issue"></a>
### 6.4 Batch issuance

`POST /invoices/batch` accepts up to 50 invoices per request, each with the same fields as a single issuance. When a request contains 10 or more invoices, the Open Platform processes it asynchronously: it immediately returns a `batchId` and pushes the result for each invoice through issuance result notifications, and you can also query the results with `GET /invoices/batch/{batchId}`. For fewer than 10 invoices, the result for each invoice is returned synchronously.

If any invoice in a batch request fails validation, the whole batch is rejected, and the `errors` array in the response lists the position of each failed invoice in the array and its error code.

<a id="notify"></a>
### 6.5 Issuance result notifications

After an invoice has been issued or has failed, the Open Platform sends a `POST` request to the `callbackUrl` (or, if none was given, to the app's default callback URL), with a request body like the sample below. The caller must return HTTP 200 with the response body `success` within 5 seconds; otherwise the push is treated as failed.

```json
{
  "event": "invoice.issued",
  "invoiceId": "inv_01HZQ8P2KD",
  "orderId": "SO20240620001",
  "status": "ISSUED",
  "invoiceCode": "033002400111",
  "invoiceNo": "05817362",
  "occurredAt": "2024-06-20T10:30:12+08:00"
}
```

If a push fails, the Open Platform retries up to 8 times within 24 hours, at intervals of 1, 2, 5, 10, 30, 60, 120 and 240 minutes. A notification may be delivered more than once, so callers must deduplicate notifications by `invoiceId` and `event`.

If pushes to the same callback URL fail more than three times in a row, the Open Platform stops pushing to that URL for 30 minutes and shows an alert in the Developer Console. Notifications generated while pushes are paused are not lost: once pushing resumes, they are sent in the order in which they occurred.

Notification requests also carry the `X-Qc-Timestamp`, `X-Qc-Nonce` and `X-Qc-Signature` headers, signed in the same way as described in [Section 4.2](#signature). Callers must verify the signature before processing a notification.

<a id="issue-failure"></a>
### 6.6 Handling issuance failures

When issuance fails, the invoice status is `FAILED`, and `failCode` and `failReason` give the reason. If the failure was caused by an error in the request, correct it and resubmit the request with a new `orderId`. If the failure was caused by the tax system being temporarily unavailable (`failCode` is `SYS-5001`), the Open Platform retries automatically within 30 minutes and the caller does not need to resubmit.

<a id="red"></a>
## 7 Red-letter invoices

<a id="red-when"></a>
### 7.1 When to issue a red-letter invoice

If, after a blue-letter invoice has been issued, there is a sales return, an invoicing error, a suspension of a taxable service or a sales allowance, a red-letter invoice must be issued to offset the original invoice; the original invoice cannot be deleted or modified. When you issue a red-letter invoice, enter the reason for the reversal in the `redReason` field, in no more than 50 characters.

<a id="red-legacy"></a>
### 7.2 Information forms for special VAT invoices

If a special VAT invoice needs a red-letter invoice, first call `POST /red-info-forms` to submit the *Information Form for Issuing Red-Letter Special VAT Invoices* (the "information form"); once the tax authorities' system has validated it, the API returns a `redInfoNo`. The issuer then calls `POST /red-invoices` with the `redInfoNo` to issue the red-letter invoice through the tax control device.

> **Regulatory basis** *Announcement of the State Taxation Administration on Issues Concerning the Issuance of Red-Letter VAT Invoices* (国家税务总局公告2016年第47号), Article 1(1): Where the buyer has used a special invoice it obtained to claim a deduction, the buyer may fill in and upload, in the new VAT invoice management system (the "new system"), the *Information Form for Issuing Red-Letter Special VAT Invoices* (the "Information Form", see the annex), without filling in the corresponding blue-letter special invoice information; the buyer shall provisionally transfer out of the current period's input tax the VAT amount listed in the Information Form and, after obtaining the red-letter special invoice issued by the seller, use it together with the Information Form as accounting vouchers.

If the buyer fills in the information form, `applicantRole` is `BUYER`, and `blueInvoiceCode` and `blueInvoiceNo` are left empty; if the seller fills it in, `applicantRole` is `SELLER`, and the code and number of the corresponding blue-letter invoice must be provided. Each red-letter special invoice must correspond one-to-one to an information form.

<a id="red-normal"></a>
### 7.3 General VAT invoices

A general VAT invoice or general VAT e-invoice that needs a red-letter invoice requires no information form: one or more red-letter invoices can be issued directly, up to the amount of the corresponding blue-letter invoice.

<a id="query"></a>
## 8 Query and download

<a id="query-invoice"></a>
### 8.1 Querying invoices

Call `GET /invoices/{invoiceId}` to query the status and face details of a single invoice, or `GET /invoices` to run a paginated query by `orderId`, issue date range or `status`. The pagination parameters are `pageNo` (starting at 1) and `pageSize` (no more than 100), and the issue date range can span no more than 31 days.

<a id="download"></a>
### 8.2 Downloading invoice files

To download an invoice file, call `GET /invoices/{invoiceId}/file` and set the `format` parameter to `PDF` or `OFD`.

<a id="file-formats"></a>
### 8.3 File formats

`PDF` and `OFD` files are the invoice's layout files and can be printed or archived directly. A file download link is valid for 15 minutes; after that, call the endpoint again to obtain a new link.

<a id="offline"></a>
## 9 Offline invoicing

<a id="offline-quota"></a>
### 9.1 Offline invoicing allowance

Call `GET /quota` to query the offline invoicing allowance of a tax control device. The response includes `offlineLimit` (the cap on the total amount of invoices issued offline) and `offlineHours` (the offline invoicing period, in hours).

<a id="offline-issue"></a>
### 9.2 Offline issuance and upload

While a tax control device cannot connect to the tax system, it can continue to issue invoices within the offline invoicing period, but the total amount of invoices issued offline must not exceed the offline cap. Once the period or the cap has been exceeded, the network connection must be restored and the offline invoices uploaded before any more invoices can be issued. After the device is back online, the caller must call `POST /devices/{deviceId}/upload` to upload the offline invoices; until the upload is complete, the status of the invoices concerned is `OFFLINE_PENDING`.

<a id="common-errors"></a>
## 10 Appendix: Common error messages

The table below lists the errors integrators report most often, with the message that Qichuan Cloud ERP shows to end users. For the full list, see the error code catalog.

| Error code | Message |
|---|---|
| `AUTH-1003` | Request time is more than 5 minutes off server time. Fix the clock and retry. |
| `INV-4102` | Invalid buyer taxpayer ID: it must be 15 to 18 characters long. |
| `OFF-7001` | Offline invoicing period exceeded. Reconnect and upload before issuing again. |
| `SYS-5003` | Too many requests. Please try again later. |
