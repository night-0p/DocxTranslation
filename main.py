import argparse
import json
import logging
import os
import sys
import time
import random
import re
from pathlib import Path
from typing import List, Dict, Tuple

try:
    from openai import OpenAI
    _new_sdk = True
except ImportError:
    import openai
    _new_sdk = False

from docx import Document
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from docx.oxml.ns import qn
from docx import shared
import tiktoken
from tqdm import tqdm
import win32com.client

# ======================== 配置 ========================================
API_KEY = "" #配置自己的api_key
BASE_URL = "https://api.deepseek.com"
MODEL = "deepseek-chat"
MAX_BATCH_TOKENS = 300
TEMPERATURE = 0.2
REQUEST_TIMEOUT = 180
MAX_RETRIES = 5

LANGUAGE_CODES = {
    "zh": "Chinese (简体中文)"
}

logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[logging.StreamHandler(), logging.FileHandler('translation_debug.log')]
)
logger = logging.getLogger(__name__)

SYSTEM_PROMPT = """
You are a professional translator. Translate ALL provided Chinese segments to the target language accurately, maintaining the original meaning, tone, and style. Include short texts, numbers, and proper nouns. Do NOT skip any segments.

# Guidelines
1. Translate all Chinese text, including single words and phrases
2. Keep numbers and URLs unchanged
3. Apply specific terms:
   - '分发控制'→'Distribution control'
   - '渗透测试'→'Penetration Testing'
   - '应用程序'→'application'
4. Return JSON with key "segments", e.g.:
{"segments": [{"id": 0, "text": "Hello"}, {"id": 1, "text": "World"}]}
"""

TERM_MAPPINGS = {
    "3.5渗透测试手段": "3.5 Penetration Testing Techniques",
    "渗透测试过程中可能采用50多种的渗透测试技术手段，此手段将作为此次项目中的测试基准，渗透测试过程中使用的工具有网页浏览器，BurpSuite，Testssl，sh，具体使用的技术手段类型如下：": "During the penetration testing process, more than 50 types of penetration testing techniques may be employed. These techniques will serve as the testing baseline for this project. Tools used during penetration testing include web browsers, BurpSuite, Testssl, sh. The specific types of techniques used are as follows:",
    "1.爬虫": "1. Web Crawling",
    "利用爬虫技术等工具进行网页检索，并分析robots.txt文件内路径。": "Use crawling technology and other tools for web retrieval and analyze paths in the robots.txt file.",
    "2.搜索引擎发现/侦查": "2. Search Engine Discovery/Reconnaissance",
    "利用google，yehoo,bing,soso,baidu等搜索引擎查找目标相关敏感信息。": "Use search engines such as Google, Yahoo, Bing, Soso, Baidu to find sensitive information related to the target.",
    "3.应用入口识别": "3. Application Entry Identification",
    "枚举应用和他攻击途径是在更深入测试之前的主要步骤，他能帮助测试人员找出可能存在是弱点的地方，这个部分将帮助你在枚举完成后，找出在应用里面每一个更深入检测的领域。": "Enumerating applications and their attack vectors is a key step before deeper testing. It helps testers identify potential weaknesses. This section will assist in identifying areas for deeper inspection within the application after enumeration.",
    "4.WEB应用指纹测试": "4. Web Application Fingerprinting",
    "网站服务器指纹识别对于渗透测试是一个关键的任务，知道版本信息和运行网页服务器的类型，能够让测试者在测试中知道哪些是已知弱点的适当方法。": "Website server fingerprinting is a critical task for penetration testing. Knowing version information and the type of web server running allows testers to identify appropriate methods for known vulnerabilities.",
    "5.应用发现": "5. Application Discovery",
    "测试WEB应用安全漏洞首要的一步是找出哪些特定的应用是托管在WEB服务器上，许多应用程序已经存在已知的漏洞和已知的攻击策略，可以利用这些进行远程控制或得到数据。此外，许多应用往往是配置错误或没有更新，原因是他们认为这些应用只是“内部使用“，因此并没有任何威胁的存在。": "The first step in testing web application security vulnerabilities is to identify which specific applications are hosted on the web server. Many applications have known vulnerabilities and attack strategies that can be exploited for remote control or data access. Additionally, many applications are often misconfigured or not updated because they are considered 'internal use only,' and thus perceived as non-threatening.",
    "6.错误代码分析": "6. Error Code Analysis",
    "通过使用一些工具定制的或者是手动创建的特定请求，能够让这些错误代码现实出来，通过分析错误代码查询被泄漏信息。": "By using customized tools or manually crafted specific requests, error codes can be triggered. Analyzing these error codes can reveal leaked information.",
    "7.配置管理测试": "7. Configuration Management Testing",
    "进行分析基础结构和拓扑接口可以获取大量的WEB应用程序的信息。如源代码，可允许http方法，管理功能，身份认证的方法和基础结构的配置。": "Analyzing infrastructure and topology interfaces can yield significant information about web applications, such as source code, allowed HTTP methods, administrative functions, authentication methods, and infrastructure configurations.",
    "8.SSL/TLS测试": "8. SSL/TLS Testing",
    "抓包分析系统所使用SSL/TLS加密通道，分析其配置，查看是否提供弱密码。": "Capture and analyze the SSL/TLS encryption channels used by the system, examine their configuration, and check for weak ciphers.",
    "9.数据库监听测试": "9. Database Listener Testing",
    "数据库监听是Oracle数据库独有的网络后台程序，它从远程客户出获取链接请求，这个后台程序可能会遭受攻击而因此影响数据库的有效性。": "Database listening is a network background process unique to Oracle databases, which handles connection requests from remote clients. This process may be vulnerable to attacks, affecting the database's availability.",
    "10.基础结构配置管理测试": "10. Infrastructure Configuration Management Testing",
    "互相联系的混杂的WEB服务器基础结构能有数以百计的WEB应用程序，这种固有的复杂性使管理和审查成为测试和部署每一个应用程序中的一个基础步骤，事实上一个漏洞就能破坏整个基础结构的安全，甚至某些微小且（几乎）不重要的问题可能对于相同的服务器上的另一个应用程序是个严重的威胁，为了解决这些问题，对配置和已知安全问题执行深入审查是非常重要的。": "Interconnected and complex web server infrastructures can host hundreds of web applications. This inherent complexity makes management and auditing a fundamental step in testing and deploying each application. A single vulnerability can compromise the entire infrastructure's security, and even minor, seemingly insignificant issues can pose serious threats to other applications on the same server. To address these issues, conducting thorough reviews of configurations and known security issues is critical.",
    "11.应用配置管理测试": "11. Application Configuration Management Testing",
    "测试各种因应用程序配置导致的漏洞": "Test various vulnerabilities caused by application configuration.",
    "12.文件扩展名处理测试": "12. File Extension Handling Testing",
    "测试WEB服务程序在文件解析过程中对文件扩展名解析的各种问题。": "Test various issues related to file extension parsing during the file processing of web services.",
    "13.过时的、用于备份的以及未被引用的文件": "13. Obsolete, Backup, and Unreferenced Files",
    "扫描测试各种备份，同步残留，以及未被引用的残留测试文件。": "Scan and test various backup, synchronized residual, and unreferenced test files.",
    "14.基础结构和应用管理界面": "14. Infrastructure and Application Administrative Interfaces",
    "管理员界面可能存在于应用程序或应用服务器，允许某些用户在网站上进行特权操作，进行测试就是为了检测未授权或标准用户是否使用这些特权功能，以及如何利用这些特权功能。": "Administrative interfaces may exist in applications or application servers, allowing certain users to perform privileged operations on the website. Testing is conducted to detect whether unauthorized or standard users can access these privileged functions and how they can be exploited.",
    "15.HTTP方法和XST测试": "15. HTTP Methods and XST Testing",
    "HTTP提供了多种方法，可用于在WEB服务器执行操作，设计这些方法是为了帮助开发人员部署和测试HTTP应用。如果WEB服务器配置错误，那么这些测试HTTP方法可能被人恶意利用。此外，检测跨站跟踪攻击（XST），即一种使用服务器HTTP TRACE方法的跨站点脚本攻击。": "HTTP provides a variety of methods that can be used to perform operations on a web server. These methods are designed to assist developers in deploying and testing HTTP applications. If the web server is misconfigured, these HTTP methods may be maliciously exploited. Additionally, testing for Cross-Site Tracing (XST) attacks, which involve cross-site scripting attacks using the server's HTTP TRACE method.",
    "1.3测试漏洞列表": "1.3 Test Vulnerability List",
    "测评项目": "Testing Item",
    "危险等级": "Risk Level",
    "测评结果": "Test Result",
    "通信安全（9项）": "Communication Security (9 items)",
    "未使用加密传输协议": "Not using encrypted transmission protocols",
    "通过未加密信道发送敏感数据": "Sending sensitive data through unencrypted channels",
    "SSL/TLS RC4 信息泄露漏洞": "SSL/TLS RC4 information disclosure vulnerability",
    "OpenSSL Heartbleed 漏洞": "OpenSSL Heartbleed vulnerability",
    "OpenSSL CCS 注入": "OpenSSL CCS injection",
    "OpenSSL POODLE 漏洞": "OpenSSL POODLE vulnerability",
    "OpenSSL Encrypt-Then-Mac renegotiation DDOS 漏洞": "OpenSSL Encrypt-Then-Mac renegotiation DDoS vulnerability",
    "OpenSSL 受戒礼漏洞": "OpenSSL Freak vulnerability",
    "OpenSSL Weak ciphers 漏洞": "OpenSSL Weak ciphers vulnerability",
    "业务流程安全（18项）": "Business Process Security (18 items)",
    "越权漏洞": "Privilege escalation vulnerability",
    "用户未授权访问": "Unauthorized user access",
    "后台管理系统未授权访问": "Unauthorized access to backend management system",
    "任意重置用户密码": "Arbitrary user password reset",
    "支付逻辑漏洞": "Payment logic vulnerability",
    "恶意注册用户": "Malicious user registration",
    "验证码重复使用": "Reusable CAPTCHA",
    "手机验证码爆力破解": "Brute-force cracking of phone CAPTCHA",
    "验证码绕过": "CAPTCHA bypass",
    "短信验证码泄露": "SMS CAPTCHA leakage",
    "可自定义短信内容": "Customizable SMS content",
    "短信轰炸": "SMS bombing",
    "并发漏洞": "Concurrency vulnerability",
    "多点认证缺陷": "Multi-point authentication defect",
    "重放攻击": "Replay attack",
    "弱口令": "Weak password",
    "用户名枚举": "Username enumeration",
    "不安全的HTTP方法": "Insecure HTTP methods",
    "信息泄露（20项）": "Information Disclosure (20 items)",
    "数据库错误信息": "Database error messages",
    "敏感信息提示泄露": "Sensitive information prompt leakage",
    "内部 IP 泄露": "Internal IP leakage",
    "报错敏感信息泄露": "Error message sensitive information leakage",
    "注释敏感信息泄露": "Comment sensitive information leakage",
    "文件内泄露敏感信息": "Sensitive information leakage in file content",
    "Robots 包含敏感信息": "Robots.txt containing sensitive information",
    "站点的绝对路径泄露": "Website absolute path disclosure",
    "敏感信息泄露": "Generic sensitive information leakage",
    "WSDL 接口信息泄露": "WSDL interface information leakage",
    "帮助页面疑似泄露内部功能": "Help page suspected of containing internal functionality leakage",
    "配置信息文件泄漏": "Configuration file leakage",
    "Cookie 内包含敏感信息": "Sensitive information in cookies",
    "SVN/GIT 等源代码泄露": "SVN/Git source code leakage",
    ".htaccess 文件泄露": ".htaccess file leakage",
    "中间件信息泄漏": "Middleware information leakage",
    "zookeeper未授权访问": "Unauthorized access to ZooKeeper",
    "swagger接口未授权访问": "Unauthorized access to Swagger interface",
    "密码信息泄露": "Password information leakage",
    "明文传输": "Plaintext transmission",
    "数据校验（16项）": "Data Validation (16 items)",
    "XSS 跨站脚本攻击-存储型": "XSS cross-site scripting attack - Stored",
    "XSS 跨站脚本攻击-反射型": "XSS cross-site scripting attack - Reflected",
    "SQL 注入": "SQL injection",
    "CRLF 注入": "CRLF injection",
    "XPath 注入": "XPath injection",
    "XXE 注入": "XXE injection",
    "ORM 注入": "ORM injection",
    "SSI 注入": "SSI injection",
    "HTTP 头注入": "HTTP header injection",
    "命令注入漏洞": "Command injection vulnerability",
    "文件包含漏洞": "File inclusion vulnerability",
    "文件上传漏洞": "File upload vulnerability",
    "任意文件下载漏洞": "Arbitrary file download vulnerability",
    "代码注入": "Code injection",
    "跨站请求伪造": "Cross-site request forgery",
    "服务端请求伪造": "Server-side request forgery",
    "高": "High",
    "中": "Medium",
    "低": "Low",
    "通过": "pass through",
    "不通过": "Not pass",
    "受控文件":"Controlled file",
    "安盛天平":"AXAtianping",
    # OWASP Top 10 2021
    "A01: 2021-失效的访问控制": "A01: 2021-Broken Access Control",
    "应用程序未能正确实施访问控制策略，导致攻击者可以访问未授权的功能或数据。常见问题包括水平权限提升、垂直权限提升等": "The application fails to properly enforce access control policies, allowing attackers to access unauthorized functions or data. Common issues include horizontal privilege escalation, vertical privilege escalation, etc.",
    "A02: 2021-加密机制失效": "A02: 2021-Cryptographic Failures",
    "加密机制失效是指应用程序未能正确使用加密技术来保护敏感数据，导致数据在传输或存储过程中容易被攻击者窃取或篡改": "Cryptographic failures occur when an application fails to properly use encryption techniques to protect sensitive data, making it vulnerable to theft or tampering during transmission or storage.",
    "A03: 2021-注入": "A03: 2021-Injection",
    "攻击者通过向应用程序发送恶意数据，导致应用程序执行非预期的命令。常见的注入类型包括 SQL 注入、NoSQL 注入、OS 命令注入等。": "Attackers send malicious data to an application, causing it to execute unintended commands. Common injection types include SQL injection, NoSQL injection, OS command injection, etc.",
    "A04: 2021-不安全设计": "A04: 2021-Insecure Design",
    "不安全设计是指应用程序在设计和架构阶段未能充分考虑安全需求，导致系统在本质上存在缺陷。这些问题通常无法通过简单的代码修复来解决，而是需要在设计阶段重新思考和调整": "Insecure design refers to the application's failure to adequately consider security requirements during the design and architecture phase, leading to inherent system flaws. These issues typically cannot be resolved with simple code fixes and require rethinking and adjustment at the design stage.",
    "A05: 2021-安全配置错误": "A05: 2021-Security Misconfiguration",
    "应用程序、服务器、数据库等的安全配置不当，导致攻击者可以利用这些配置漏洞进行攻击。常见问题包括默认配置、未及时打补丁、暴露不必要的服务等": "Improper security configurations of applications, servers, databases, etc., allow attackers to exploit these vulnerabilities. Common issues include default configurations, unpatched systems, and exposed unnecessary services.",
    "A06: 2021-自带缺陷和过时的组件": "A06: 2021-Vulnerable and Outdated Components",
    "应用程序使用了已知存在漏洞的第三方组件（如库、框架、插件等），攻击者可以利用这些漏洞进行攻击": "The application uses third-party components (e.g., libraries, frameworks, plugins) with known vulnerabilities, which attackers can exploit.",
    "A07: 2021-身份识别和身份验证错误": "A07: 2021-Identification and Authentication Failures",
    "身份识别和身份验证错误是指应用程序在验证用户身份时存在缺陷，导致攻击者可以绕过认证机制或冒充其他用户": "Identification and authentication failures occur when an application has flaws in verifying user identities, allowing attackers to bypass authentication mechanisms or impersonate other users.",
    "A08: 2021-软件和数据完整性故障": "A08: 2021-Software and Data Integrity Failures",
    "软件和数据完整性故障是指应用程序未能确保其代码和数据的完整性，导致攻击者可以篡改数据或代码，从而破坏系统的正常运行或窃取敏感信息": "Software and data integrity failures occur when an application fails to ensure the integrity of its code and data, allowing attackers to tamper with data or code, disrupting normal system operations or stealing sensitive information.",
    "A09: 2021-安全日志和监控故障": "A09: 2021-Security Logging and Monitoring Failures",
    "应用程序未能充分记录和监控安全事件，导致攻击者可以在不被发现的情况下进行攻击活动": "The application fails to adequately log and monitor security events, allowing attackers to conduct activities without being detected.",
    "A10: 2021-服务端请求伪造": "A10: 2021-Server-Side Request Forgery",
    "服务端请求伪造（SSRF）是指攻击者能够操纵服务器发起未经授权的请求。通常，攻击者通过向服务器发送特制的输入（如 URL），诱使服务器向内部或外部系统发起请求": "Server-Side Request Forgery (SSRF) allows attackers to manipulate a server to make unauthorized requests. Typically, attackers send crafted inputs (e.g., URLs) to trick the server into making requests to internal or external systems.",
    # OWASP API Top 10 2023
    "附录B OWASP API TOP 10": "Appendix B OWASP API Top 10",
    "APl1:2023-对象级别授权失效": "API1:2023-Broken Object Level Authorization",
    "API倾向于公开处理对象标识符的端点，从而创建对象级访问控制问题的广泛攻击面。在使用用户ID访问数据源的每个函数中都应考虑对象级授权检查。": "APIs tend to expose endpoints that handle object identifiers, creating a wide attack surface for object-level access control issues. Object-level authorization checks should be considered in every function that accesses a data source using a user ID.",
    "API2:2023-身份认证失效": "API2:2023-Broken Authentication",
    "身份验证机制通常实施不当，使攻击者能够破坏身份验证令牌或利用实施缺陷暂时或永久地冒用其他用户的身份。损害系统识别客户端/用户的能力，会损害API的整体安全性。": "Authentication mechanisms are often implemented incorrectly, allowing attackers to compromise authentication tokens or exploit implementation flaws to temporarily or permanently impersonate other users. Compromising the system's ability to identify clients/users undermines the overall security of the API.",
    "API3:2023-对象属性级别授权失效": "API3:2023-Broken Object Property Level Authorization",
    "该类别结合了API3:2019 Excessive Data Exposure和API6:2019-Mass Assignment,关注根本原因：对象属性级别的授权验证缺失或不当。这会导致信息暴露或被未授权方操纵。": "This category combines API3:2019 Excessive Data Exposure and API6:2019-Mass Assignment, focusing on the root cause: missing or improper authorization validation at the object property level. This can lead to information exposure or manipulation by unauthorized parties.",
    "API4:2023-资源消耗无限制": "API4:2023-Unrestricted Resource Consumption",
    "满足API请求需要网络带宽、CPU、内存和存储等资源。服务提供商通过API集成提供电子邮件/短信/电话或生物识别验证等其他资源，并按请求付费。成功的攻击可能导致拒绝服务或增加运营成本。": "Fulfilling API requests requires resources such as network bandwidth, CPU, memory, and storage. Service providers offer additional resources like email/SMS/phone or biometric verification through API integration, charged per request. Successful attacks may lead to denial of service or increased operational costs.",
    "API5:2023-功能级授权失效": "API5:2023-Broken Function Level Authorization",
    "具有不同层次结构、组和角色的复杂访问控制策略，以及管理和常规功能之间的不明确分离，往往会导致授权缺陷。通过利用这些问题，攻击者可以访问其他用户的资源和/或管理功能。": "Complex access control policies with different hierarchies, groups, and roles, and unclear separation between administrative and regular functions, often lead to authorization flaws. By exploiting these issues, attackers can access other users' resources and/or administrative functions.",
    "API6:2023-不受限制地访问敏感业务流": "API6:2023-Unrestricted Access to Sensitive Business Flows",
    "易受此风险影响的API会暴露业务流程(例如购买机票或发表评论),而不会补偿如果以自动化方式过度使用该功能可能对业务造成的损害。这不一定来自实施错误。": "APIs vulnerable to this risk expose business flows (e.g., purchasing tickets or posting comments) without mitigating the potential damage from automated overuse of the function. This does not necessarily stem from implementation errors.",
    "API7:2023-服务器端请求伪造": "API7:2023-Server-Side Request Forgery",
    "当API在未验证用户提供的URI的情况下获取远程资源时，可能会出现服务器端请求伪造(SSRF)缺陷。这使攻击者能够强制应用程序将请求发送到意想不到的目的地，即使受到防火墙或VPN的保护": "Server-Side Request Forgery (SSRF) flaws can occur when an API fetches a remote resource without validating the user-supplied URI. This enables attackers to force the application to send crafted requests to unexpected destinations, even if protected by firewalls or VPNs.",
    "API8:2023-安全配置错误": "API8:2023-Security Misconfiguration",
    "API和支持它们的系统通常包含复杂的配置，旨在使API更具可定制性。软件和DevOps工程师可能会忽略这些配置，或者在配置时不遵循安全最佳实践，导致安全问题暴露": "APIs and their supporting systems often involve complex configurations to make APIs more customizable. Software and DevOps engineers may overlook these configurations or fail to follow security best practices, opening the door to various security issues.",
    "API9:2023-库存管理不当": "API9:2023-Improper Inventory Management",
    "API往往比传统的Web应用程序公开更多的端点，因此正确和更新的文档非常重要。适当的主机清单和已部署的API版本对于缓解诸如已弃用的API版本和暴露的调试端点等问题": "APIs often expose more endpoints than traditional web applications, making proper and updated documentation critical. Proper host inventories and deployed API versions are also essential to mitigate issues like deprecated API versions and exposed debug endpoints.",
    "API10:2023-API的不安全使用": "API10:2023-Unsafe Consumption of APIs",
    "与用户输入相比，开发人员更倾向于信任从第三方API接收的数据，因此倾向于采用较弱的安全标准。为了破坏API,攻击者追求集成的第三方服务，而不是试图直接破坏目标API。": "Developers tend to trust data received from third-party APIs more than user inputs, often adopting weaker security standards. To compromise an API, attackers target integrated third-party services rather than directly attacking the target API.",
    # Confidentiality-related terms
    "保密申明": "Confidentiality Statement",
}

MONTH_MAPPING = {
    "一月": "January", "二月": "February", "三月": "March", "四月": "April",
    "五月": "May", "六月": "June", "七月": "July", "八月": "August",
    "九月": "September", "十月": "October", "十一月": "November", "十二月": "December",
    "一": "January", "二": "February", "三": "March", "四": "April",
    "五": "May", "六": "June", "七": "July", "八": "August",
    "九": "September", "十": "October", "十一": "November", "十二": "December"
}

NUMBER_MAPPING = {
    "零": "0", "一": "1", "二": "2", "三": "3", "四": "4",
    "五": "5", "六": "6", "七": "7", "八": "8", "九": "9"
}

enc = tiktoken.encoding_for_model("gpt-4")

if _new_sdk:
    _client = OpenAI(api_key=API_KEY, base_url=BASE_URL)
    def chat_complete(messages, **kw):
        return _client.chat.completions.create(model=MODEL, messages=messages, **kw)
else:
    openai.api_key = API_KEY
    openai.api_base = BASE_URL
    def chat_complete(messages, **kw):
        return openai.ChatCompletion.create(model=MODEL, messages=messages, **kw)

def _normalize_text(text: str) -> str:
    return ' '.join(text.split()).strip()

def _convert_chinese_date(text: str) -> Tuple[str, bool]:
    text = text.strip()
    logger.debug(f"Checking date: {text}")

    pattern = r'^([一二三四五六七八九零]{4})年(?:([一二三四五六七八九十]+)月)?$|^([一二三四五六七八九十]+)月$'
    match = re.match(pattern, text)
    if not match:
        return text, False

    year_str, month_str, standalone_month = match.groups()
    if year_str:
        year = ""
        for char in year_str:
            if char in NUMBER_MAPPING:
                year += NUMBER_MAPPING[char]
            else:
                logger.debug(f"Invalid year char: {char}")
                return text, False
        try:
            year_num = int(year)
        except ValueError:
            logger.debug(f"Year conversion failed: {year}")
            return text, False
        if month_str:
            month = MONTH_MAPPING.get(month_str, month_str)
            logger.debug(f"Date conversion: {text} -> {month}, {year_num}")
            return f"{month}, {year_num}", True
        logger.debug(f"Year conversion: {text} -> {year_num}")
        return str(year_num), True
    if standalone_month:
        month = MONTH_MAPPING.get(standalone_month, standalone_month)
        logger.debug(f"Month conversion: {text} -> {month}")
        return month, True
    return text, False

def _translate_segments(segments: List[Dict], target_lang: str) -> Dict[int, str]:
    if not segments:
        logger.warning("No segments to translate")
        return {}

    out_dict = {}
    date_segments = set()

    for seg in segments:
        text = _normalize_text(seg["text"])
        logger.debug(f"Segment ID {seg['id']}: {text[:50]}")
        if text in TERM_MAPPINGS:
            out_dict[seg["id"]] = TERM_MAPPINGS[text]
            logger.debug(f"TERM_MAPPINGS ID {seg['id']}: {text} -> {TERM_MAPPINGS[text][:50]}")
            continue
        converted, is_date = _convert_chinese_date(seg["text"])
        if is_date:
            out_dict[seg["id"]] = converted
            date_segments.add(seg["id"])
            logger.debug(f"Date ID {seg['id']}: {seg['text']} -> {converted}")
            continue

    api_segments = [
        seg for seg in segments
        if seg["id"] not in out_dict
    ]
    logger.debug(f"API segments ({len(api_segments)}): {[s['text'][:50] for s in api_segments]}")
    if not api_segments:
        return out_dict

    batches, batch, tokens = [], [], 0
    for seg in api_segments:
        tok = len(enc.encode(seg["text"])) or 1
        if tokens + tok > MAX_BATCH_TOKENS and batch:
            batches.append(batch)
            batch, tokens = [], 0
        batch.append(seg)
        tokens += tok
    if batch:
        batches.append(batch)

    for b in tqdm(batches, desc="Translating", unit="batch"):
        logger.info(f"Batch: {len(b)} segments, {sum(len(enc.encode(seg['text'])) or 1 for seg in b)} tokens")
        for attempt in range(MAX_RETRIES):
            try:
                logger.debug(f"API request: {json.dumps(b, ensure_ascii=False)[:500]}")
                prompt = [
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {"role": "user", "content": json.dumps({
                        "meta": {"source_lang": "zh", "target_lang": target_lang},
                        "segments": b}, ensure_ascii=False)}
                ]
                rsp = chat_complete(
                    prompt,
                    response_format={"type": "json_object"},
                    temperature=TEMPERATURE,
                    timeout=REQUEST_TIMEOUT,
                    max_tokens=8192
                )
                data = json.loads(rsp.choices[0].message.content)
                logger.debug(f"API response: {json.dumps(data, ensure_ascii=False)[:500]}")
                for item in data["segments"]:
                    out_dict[item["id"]] = item["text"]
                    logger.debug(f"API ID {item['id']}: {item['text'][:50]}")
                break
            except Exception as e:
                logger.error(f"Attempt {attempt + 1} failed: {str(e)}")
                if "401" in str(e):
                    raise ValueError("Invalid API key")
                if "429" in str(e):
                    delay = 120 * (2 ** attempt)
                    logger.info(f"Rate limit, waiting {delay:.2f}s")
                    time.sleep(delay)
                if attempt + 1 == MAX_RETRIES:
                    for seg in b:
                        out_dict[seg["id"]] = seg["text"]
                        logger.warning(f"Untranslated: {seg['text']}, ID: {seg['id']}")
                time.sleep(2)

    combined_text = ""
    combined_ids = []
    target_combined = _normalize_text("本报告由xxxxx渗透测试服务项目组共同制作完成，内容包含了安盛天平信息化相关的商业秘密信息。查阅本报告表示阅读者同意对其内容保密，且未经书面请求和书面认可，不得复制，泄露或散布此报告。如不是有意查阅者，请注意对报告内容的任何形式的泄露、复制或散布都是被禁止的。")
    for seg in segments:
        if seg["id"] in date_segments:
            continue
        combined_text += seg["text"]
        combined_ids.append(seg["id"])
        if _normalize_text(combined_text) == target_combined:
            out_dict[combined_ids[0]] = TERM_MAPPINGS[target_combined]
            for id in combined_ids[1:]:
                out_dict[id] = ""
            combined_text = ""
            combined_ids = []

    return out_dict

def translate_filename(filename: str, target_lang: str) -> str:
    if not filename.strip():
        return filename
    if filename in TERM_MAPPINGS:
        return TERM_MAPPINGS[filename]
    converted, is_date = _convert_chinese_date(filename)
    if is_date:
        return converted
    segments = [{"id": 0, "text": filename}]
    translated = _translate_segments(segments, target_lang)
    return translated.get(0, filename)

def translate_docx(path: Path, target_lang: str) -> Path:
    doc = Document(path)
    segments: List[Dict] = []
    mapping: List[Tuple] = []
    idx = 0

    def log_formatting(obj, context):
        style = obj.style.name if hasattr(obj, 'style') else 'Unknown'
        runs = obj.runs if hasattr(obj, 'runs') else []
        fonts = [r.font.name for r in runs if r.font.name]
        sizes = [r.font.size.pt if r.font.size else None for r in runs]
        colors = [str(r.font.color.rgb) if r.font.color and r.font.color.rgb else None for r in runs]
        style_font_size = obj.style.font.size.pt if obj.style and obj.style.font and obj.style.font.size else None
        normal_style = doc.styles['Normal']
        inherited_font_size = normal_style.font.size.pt if normal_style.font and normal_style.font.size else None
        bolds = [r.font.bold for r in runs if r.font.bold is not None]
        logger.debug(f"Formatting {context}: Style={style}, Fonts={fonts}, Sizes={sizes}, Colors={colors}, StyleFontSize={style_font_size}, InheritedFontSize={inherited_font_size}, Bolds={bolds}")

    # 收集页眉、正文和表格内容
    for s_idx, section in enumerate(doc.sections):
        for p_idx, p in enumerate(section.header.paragraphs):
            text = p.text.strip()
            if text:
                log_formatting(p, f"Header Section {s_idx+1} Para {p_idx+1}")
                run_sizes = [run.font.size.pt for run in p.runs if run.font.size]
                run_font_size = max(run_sizes) if run_sizes else None
                has_images = any(run.element.xpath('.//w:drawing') for run in p.runs)
                is_bold = any(run.font.bold for run in p.runs if run.font.bold is not None)
                para_format = {
                    "font_name": p.runs[0].font.name if p.runs else None,
                    "font_size": run_font_size,
                    "font_color": p.runs[0].font.color.rgb if p.runs and p.runs[0].font.color else None,
                    "style": p.style.name if hasattr(p, 'style') else None,
                    "style_font_size": p.style.font.size.pt if p.style and p.style.font and p.style.font.size else None,
                    "bold": is_bold,
                    "italic": p.runs[0].font.italic if p.runs else False,
                    "underline": p.runs[0].font.underline if p.runs else False,
                    "has_images": has_images
                }
                segments.append({"id": idx, "text": text})
                mapping.append((p, f"Header Section {s_idx+1} Para {p_idx+1}", text, para_format))
                idx += 1

    for p_idx, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if text:
            log_formatting(p, f"Paragraph {p_idx+1}")
            run_sizes = [run.font.size.pt for run in p.runs if run.font.size]
            run_font_size = max(run_sizes) if run_sizes else None
            is_bold = any(run.font.bold for run in p.runs if run.font.bold is not None)
            para_format = {
                "font_name": p.runs[0].font.name if p.runs else None,
                "font_size": run_font_size,
                "font_color": p.runs[0].font.color.rgb if p.runs and p.runs[0].font.color else None,
                "style": p.style.name if hasattr(p, 'style') else None,
                "style_font_size": p.style.font.size.pt if p.style and p.style.font and p.style.font.size else None,
                "bold": is_bold,
                "italic": p.runs[0].font.italic if p.runs else False,
                "underline": p.runs[0].font.underline if p.runs else False,
                "has_images": False
            }
            segments.append({"id": idx, "text": text})
            mapping.append((p, f"Paragraph {p_idx+1}", text, para_format))
            idx += 1

    for t_idx, table in enumerate(doc.tables):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                for p_idx, p in enumerate(cell.paragraphs):
                    text = p.text.strip()
                    if text:
                        log_formatting(p, f"Table {t_idx+1} Row {r_idx+1} Cell {c_idx+1}")
                        run_sizes = [run.font.size.pt for run in p.runs if run.font.size]
                        run_font_size = max(run_sizes) if run_sizes else None
                        is_bold = any(run.font.bold for run in p.runs if run.font.bold is not None)
                        cell_format = {
                            "font_name": p.runs[0].font.name if p.runs else None,
                            "font_size": run_font_size,
                            "font_color": p.runs[0].font.color.rgb if p.runs and p.runs[0].font.color else None,
                            "style": p.style.name if hasattr(p, 'style') else None,
                            "style_font_size": p.style.font.size.pt if p.style and p.style.font and p.style.font.size else None,
                            "bold": is_bold,
                            "italic": p.runs[0].font.italic if p.runs else False,
                            "underline": p.runs[0].font.underline if p.runs else False,
                            "has_images": False
                        }
                        segments.append({"id": idx, "text": text})
                        mapping.append((p, f"Table {t_idx+1} Row {r_idx+1} Cell {c_idx+1}", text, cell_format))
                        idx += 1

    if not segments:
        logger.warning(f"No text in: {path}")
        print(f"[WARN] No text in: {path}")
        return path

    logger.info(f"Collected {len(segments)} segments")
    translated = _translate_segments(segments, target_lang)

    word = win32com.client.Dispatch('Word.Application')
    word.Visible = False
    try:
        for (obj, context, original_text, cell_format), i in zip(mapping, range(len(mapping))):
            if i not in translated:
                logger.warning(f"Untranslated {context}: {original_text}")
                continue
            if translated[i]:
                log_formatting(obj, f"Before update {context}")
                para_format = obj.paragraph_format
                style = obj.style
                if cell_format.get("has_images", False):
                    text_runs = [run for run in obj.runs if not run.element.xpath('.//w:drawing')]
                    if text_runs:
                        for run in text_runs:
                            run.clear()
                        run = obj.add_run(translated[i])
                        normal_style = doc.styles['Normal']
                        inherited_font_size = normal_style.font.size.pt if normal_style.font and normal_style.font.size else None
                        header_style = None
                        try:
                            header_style = doc.styles['Header']
                        except KeyError:
                            logger.debug("Header style not found, falling back to default.")
                        header_font_size = header_style.font.size.pt if header_style and header_style.font and header_style.font.size else None
                        font_size = (cell_format.get("font_size") or
                                     cell_format.get("style_font_size") or
                                     header_font_size or
                                     inherited_font_size or
                                     10.5)
                        run.font.size = shared.Pt(font_size)
                        if cell_format.get("font_name"):
                            run.font.name = cell_format["font_name"]
                        if cell_format.get("font_color"):
                            run.font.color.rgb = cell_format["font_color"]
                        run.font.bold = cell_format.get("bold", False)
                        run.font.italic = cell_format.get("italic", False)
                        run.font.underline = cell_format.get("underline", False)
                        logger.debug(f"Updated {context} with images preserved: {translated[i][:50]}, AppliedFontSize={font_size}")
                else:
                    obj.clear()
                    run = obj.add_run(translated[i])
                    obj.paragraph_format.alignment = para_format.alignment
                    obj.paragraph_format.left_indent = para_format.left_indent
                    obj.paragraph_format.right_indent = para_format.right_indent
                    obj.paragraph_format.space_before = para_format.space_before
                    obj.paragraph_format.space_after = para_format.space_after
                    try:
                        obj.style = style
                        logger.debug(f"Applied style for {context}: {obj.style.name}")
                    except Exception as e:
                        logger.warning(f"Failed to set style for {context}: {str(e)}")
                        obj.style = 'Normal'
                    normal_style = doc.styles['Normal']
                    inherited_font_size = normal_style.font.size.pt if normal_style.font and normal_style.font.size else None
                    font_size = (cell_format.get("font_size") or
                                 cell_format.get("style_font_size") or
                                 inherited_font_size or
                                 18 if cell_format.get("style", "").startswith("Heading 1") else
                                 16 if cell_format.get("style", "").startswith("Heading") else
                                 12)
                    run.font.size = shared.Pt(font_size)
                    if cell_format.get("font_name"):
                        run.font.name = cell_format["font_name"]
                    if cell_format.get("font_color"):
                        run.font.color.rgb = cell_format["font_color"]
                    run.font.bold = cell_format.get("bold", False)
                    run.font.italic = cell_format.get("italic", False)
                    run.font.underline = cell_format.get("underline", False)
                    logger.debug(f"Updated {context}: {translated[i][:50]}, AppliedFontSize={font_size}")

        untranslated = [seg["text"] for seg in segments if seg["id"] not in translated or translated[seg["id"]] == seg["text"]]
        if untranslated:
            logger.warning(f"Untranslated segments ({len(untranslated)}): {untranslated[:5]}")

        # 创建新的输出目录
        output_dir = path.parent / "translated"
        output_dir.mkdir(exist_ok=True)
        logger.debug(f"Output directory created: {output_dir}")

        # 翻译文件名并生成新的输出路径，保留空格
        translated_filename = translate_filename(path.stem, target_lang)
        translated_filename = "".join(c for c in translated_filename if c.isalnum() or c in (' ', '_', '-')).strip()
        # 移除空格替换逻辑，保留空格
        out = output_dir / f"{translated_filename}.docx"
        logger.debug(f"Output file path: {out}")

        temp_path = path.with_suffix(".temp.docx")
        doc.save(temp_path)
        doc_com = word.Documents.Open(str(temp_path.resolve()))
        doc_com.Application.Options.AutoFormatAsYouTypeApplyTables = False
        doc_com.Application.Options.AutoFormatAsYouTypeApplyBorders = False
        doc_com.Application.Options.AutoFormatAsYouTypeApplyBulletedLists = False
        doc_com.Application.Options.AutoFormatAsYouTypeApplyNumberedLists = False
        try:
            for toc in doc_com.TablesOfContents:
                toc.Update()
            doc_com.SaveAs(str(out.resolve()))
        finally:
            doc_com.Close()
        temp_path.unlink()
        return out
    finally:
        word.Quit()

def process_directory(directory: Path, target_lang: str):
    docx_files = list(directory.glob("*.docx"))
    if not docx_files:
        print(f"[WARN] No .docx files in: {directory}")
        return
    for docx_path in tqdm(docx_files, desc="Processing", unit="file"):
        try:
            out_path = translate_docx(docx_path, target_lang)
            print(f"[INFO] Completed: {out_path}")
        except Exception as e:
            print(f"[ERR] Failed {docx_path}: {str(e)}")

def validate_language_code(code: str) -> str:
    code = code.lower()
    if code in LANGUAGE_CODES:
        return code
    raise ValueError(f"Unsupported language: {code}")

def main():
    parser = argparse.ArgumentParser(description="Translate .docx files")
    parser.add_argument("path", type=Path, help="Input file or directory")
    parser.add_argument("-l", "--target", required=True, help="Target language")
    args = parser.parse_args()

    try:
        target_lang = validate_language_code(args.target)
        if args.path.is_dir():
            process_directory(args.path, target_lang)
            print(f"\n✅ Completed directory: {args.path}")
        else:
            if not args.path.exists() or args.path.suffix.lower() != ".docx":
                print("[ERR] Invalid .docx file")
                sys.exit(1)
            out = translate_docx(args.path, target_lang)
            print(f"\n✅ Completed: {out}")
    except Exception as e:
        print(f"[ERR] {str(e)}")
        sys.exit(1)

if __name__ == "__main__":
    main()
