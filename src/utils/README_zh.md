# Utils

[English](README.md)

与具体文档格式无关的基础功能，在 Node.js、Bun 和所有受支持的浏览器上行为一致：各平台支持程度不一的字节与文本转换，以及不属于任何文档格式的签名材料——DER 编解码、X.509 证书和分离式 CMS（PKCS #7）签名。

```ts
import { Bytes, Der, Pkcs7, X509 } from "documonster/utils";
// Bytes.fromBase64, Bytes.toBase64, Bytes.fromHex, Bytes.toHex, Bytes.concat,
// Bytes.fromText, Bytes.toText, Bytes.random
// Der.parse, Der.sequence, Der.setOf, Der.oid, Der.integer, Der.time, …（见下文）
// X509.create
// Pkcs7.signDetached
```

## 为什么需要

- **Base64**：`Uint8Array.fromBase64` / `toBase64` 属于 ES2026，Node 22、24 以及早于 Chrome 140、
  Firefox 133、Safari 18.2 的浏览器都没有。替代它们的解码器对不合法文本的处理也不一致：Node 的
  `Buffer.from(text, "base64")` 会跳过不认识的字符，`atob` 则抛出 `DOMException`。`Bytes.fromBase64`
  在所有平台上都拒绝这类文本，有原生解码器时直接使用原生实现，方法名和选项也与原生一致。
- **Hex**：`Uint8Array.fromHex` / `toHex` 同样属于 ES2026，缺口相同。`Bytes.fromHex` 只接受成对的
  `0-9`、`a-f`、`A-F`，`Bytes.toHex` 输出小写。
- **拼接**：`Uint8Array` 没有原生的拼接方法，`Buffer.concat` 只有 Node 有。
- **随机字节**：`crypto.getRandomValues` 单次最多 65,536 字节，`Bytes.random` 会分块填充。
- **文本**：基于 `TextEncoder` / `TextDecoder`，出错时报本入口自己的错误。

所有结果都是普通的 `Uint8Array`，底层是独占的 `ArrayBuffer`：不会是 Node 的 `Buffer`，也不会是别人内存的视图。

## 用法

```ts
import { Bytes, UtilsArgumentError } from "documonster/utils";

const bytes = Bytes.fromBase64("aGVsbG8=");
Bytes.toText(bytes); // "hello"
Bytes.toBase64(bytes, { alphabet: "base64url", omitPadding: true }); // "aGVsbG8"

Bytes.concat([Bytes.fromText("a"), Bytes.random(16)]);

try {
  Bytes.fromBase64("aGVs!bG8=");
} catch (error) {
  if (error instanceof UtilsArgumentError) {
    console.log(error.field); // "text"
  }
}
```

## Base64 规则

任意位置的 ASCII 空白都会被忽略。填充可以省略，但如果写了，就必须补全最后一组（`YQ` 和 `YQ==`
可以读，`YQ=` 会被拒绝）。字母表之外的其他字符一律拒绝，包括另一种字母表的 `+` `/` 或 `-` `_`；
末尾单独多出一个字符也会被拒绝。这与 `atob` 以及默认模式下的 `Uint8Array.fromBase64` 规则相同。

## 分离式签名（`Pkcs7`）

`Pkcs7.signDetached(data, options)` 返回对 `data` 的 DER 编码 CMS SignedData（RFC 5652，即标准化后的
PKCS #7），`data` 本身不嵌入：SHA-256 与 RSA PKCS #1 v1.5（RFC 5754），签名属性为 `contentType`、
`signingTime`、`messageDigest`，签名者用颁发者与序列号标识，并嵌入签名者证书和 `additionalCertificates`。
Apple Wallet 通行证的 `signature` 文件、`.p7s` 文件和 PDF 的 `/Contents` 存的都是它；PDF 签名用的也是同一个签名器。

```ts
import { Pkcs7 } from "documonster/utils";

const signature = await Pkcs7.signDetached(manifestJson, {
  certificate: passCertificateDer, // DER X.509,RSA 密钥
  privateKey: passKeyPkcs8Der, // DER PKCS #8
  additionalCertificates: [wwdrIntermediateDer] // 验证方可能缺少的中间证书
});
```

- **是 DER，而不只是 BER。** 每个 `SET OF`（签名属性、证书、摘要算法）都按编码排序（X.690 §11.6），
  签名覆盖的正是嵌入的那组属性。验证方重新编码读到的内容后，结果与签名时一致。
- **证书链由调用方提供。** 传入签名者与验证方信任的根之间的中间证书，顺序不限，重复的证书只嵌入一次。
  签名缺少 WWDR 中间证书时，Apple Wallet 会直接拒绝通行证且不给出原因。
- **可复现。** `signingTime` 默认为当前时间；固定它，每次输出的字节都相同。1950–2049 年写为 UTCTime，
  其余年份写为 GeneralizedTime(RFC 5652 §11.3)。
- **返回前会检查。** 不是 DER X.509 的证书、公钥不是 RSA 的证书、不是 DER PKCS #8 RSA 的密钥、
  与证书不匹配的密钥，都会以指明字段的 `UtilsArgumentError` 拒绝。不检查证书链和有效期：那是验证方的决定。
- **异步**，因为签名由平台完成：Node 上是 `node:crypto`，浏览器里是 Web Crypto。

密钥和证书都是 DER；测试用的证书可用 `X509.create` 签发。PEM 格式的 PKCS #8 密钥（`-----BEGIN PRIVATE KEY-----`）去掉首尾标记后解码 base64 即可：
`Bytes.fromBase64(pem.replace(/-----[^-]+-----/g, ""))`；PKCS #1 密钥需先转换：
`openssl pkcs8 -topk8 -nocrypt -in key.pem -out key.pk8.pem`。

## 证书（`X509`）

`X509.create(options)` 签发 RSA（SHA-256）签名的 DER X.509 v3 证书：不传 `issuerCertificate` 时为自签名，
传入时由它签发。用途是测试和开发用的证书材料（CI 里用来签名的证书链、本地信任的根），而不是证书颁发机构。
密钥由平台生成，各平台用法一致：

```ts
import { X509 } from "documonster/utils";

const rsa = {
  name: "RSASSA-PKCS1-v1_5",
  modulusLength: 2048,
  publicExponent: new Uint8Array([1, 0, 1]),
  hash: "SHA-256"
};
const exportDer = async (format: "spki" | "pkcs8", key: CryptoKey) =>
  new Uint8Array(await crypto.subtle.exportKey(format, key));

const rootKeys = await crypto.subtle.generateKey(rsa, true, ["sign", "verify"]);
const rootKey = await exportDer("pkcs8", rootKeys.privateKey);
const root = await X509.create({
  subject: { commonName: "Test Root", country: "AU" },
  publicKey: await exportDer("spki", rootKeys.publicKey),
  signingKey: rootKey, // 自签名：主体自己的私钥
  ca: true
});

const leafKeys = await crypto.subtle.generateKey(rsa, true, ["sign", "verify"]);
const leaf = await X509.create({
  subject: { commonName: "Test Signer", organization: "Example" },
  publicKey: await exportDer("spki", leafKeys.publicKey),
  signingKey: rootKey, // 签发者的私钥
  issuerCertificate: root
});
```

证书包含 RFC 5280 对合规 CA 签发证书的要求：关键的 `basicConstraints` 和 `keyUsage`（CA 为
`keyCertSign`/`cRLSign`，否则为 `digitalSignature`），以及主体和颁发者密钥标识符，因此
`openssl verify -x509_strict` 能验证通过这条链。序列号默认为 16 个随机字节，有效期默认从现在起一年。
返回前会用签发者的公钥验证签名，签名私钥不属于签发者时会被拒绝；不能签发证书的签发者证书（没有 `cA`
或 `keyCertSign` 的终端证书）同样会被拒绝。

## DER(`Der`)

`X509` 和 `Pkcs7` 所用的编解码器，可用来构造或读取其他结构。每个编码函数返回一个完整的元素，嵌套调用即可组合：

```ts
import { Der } from "documonster/utils";

// AlgorithmIdentifier ::= SEQUENCE { algorithm OBJECT IDENTIFIER, parameters NULL }
const sha256WithRsa = Der.sequence([Der.oid("1.2.840.113549.1.1.11"), Der.null()]);

const node = Der.parse(sha256WithRsa); // { tag: 0x30, bytes, children: [...] }
Der.getOid(node.children[0]); // "1.2.840.113549.1.1.11"
```

| 编码                                                          | 输出                                                                 |
| ------------------------------------------------------------- | -------------------------------------------------------------------- |
| `Der.sequence(elements)` / `Der.setOf(elements)`              | 按给定顺序的 SEQUENCE / 按编码排序的 SET OF（X.690 §11.6）           |
| `Der.integer(value)`                                          | 由 `bigint` 或安全整数生成的 INTEGER，字节数最少                     |
| `Der.oid(text)`                                               | 由点分文本生成的 OBJECT IDENTIFIER                                   |
| `Der.boolean`、`Der.null`、`Der.octetString`、`Der.bitString` | 对应的基本类型，`bitString` 接受 `{ unusedBits }`                    |
| `Der.utf8String`、`Der.printableString`                       | X.509 名称使用的字符串类型                                           |
| `Der.time(date)`                                              | 1950–2049 年为 UTCTime，其余为 GeneralizedTime（RFC 5280、RFC 5652） |
| `Der.explicit(n, element)` / `Der.implicit(n, element)`       | 外包 `[n] EXPLICIT` / 改标为 `[n] IMPLICIT`                          |
| `Der.encode(tag, content)`                                    | 其他任意元素                                                         |

`Der.parse(bytes)` 把一个元素解码为 `{ tag, bytes, children }` 树（基于输入的副本），该元素之后的字节被忽略；
`Der.getOid`、`Der.getInteger`（返回 `bigint`）和 `Der.getTime` 读取节点的值。结构不是 DER 的字节（截断、
不定长或非最短长度、标签号 31 及以上）、类型不符或内容畸形的节点，都会以 `UtilsArgumentError` 拒绝。
