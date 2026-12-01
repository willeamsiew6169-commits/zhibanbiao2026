"""观音堂 WhatsApp Web 发送端 V9：人工模式 + 测试群无人值守模式。

硬性限制：Render API 只领取 message_type=test，且本程序只接受
TEST_GROUP_ONLY。不能发送正式群。发送动作不自动重试。
注意：DOM 中出现自己发出的消息不等于 WhatsApp 服务器或群成员已送达。
"""
import logging
import re
import atexit
import msvcrt
import os
import time
import subprocess
import sys
from datetime import datetime
from zoneinfo import ZoneInfo
from pathlib import Path

import requests
from dotenv import load_dotenv
from playwright.sync_api import (sync_playwright, Error as PlaywrightError,
                                 TimeoutError as PlaywrightTimeoutError)

BASE = Path(__file__).resolve().parent
load_dotenv(BASE / '.env.agent')
URL = os.getenv('WA_SERVER_URL', '').rstrip('/')
TOKEN = os.getenv('WHATSAPP_AGENT_TOKEN', '').strip()
GROUP = os.getenv('WA_TEST_GROUP', '').strip()
AGENT = os.getenv('WA_AGENT_ID', 'windows-test-pc').strip()[:80]
POLL = max(5, int(os.getenv('WA_POLL_SECONDS', '15')))
# Local setting is an additional safety gate; webpage controls runtime mode.
LOCAL_AUTO_ALLOWED = os.getenv('WA_AUTO_SEND', 'false').strip().lower() == 'true'
AUTO = False
AUTO_ACK = os.getenv('WA_TEST_AUTO_ACKNOWLEDGED', '').strip() == 'YES'
HEADERS = {'Authorization': 'Bearer ' + TOKEN}
logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s')
LOG = logging.getLogger('whatsapp_sender')


def post(path, data):
    # 连接超时 10 秒；读取超时 90 秒，以容忍 Render 免费实例唤醒。
    # 不在这里自动重试 POST：尤其 /ack 不可盲目重复提交。
    response = requests.post(URL + path, json=data, headers=HEADERS, timeout=(10, 90))
    response.raise_for_status()
    return response.json()


# 仅关闭明确识别的 WhatsApp 通知提示，不开启通知、不点击未知弹窗。
NOTIFICATION_DIALOG_LABELS = {
    '接收 whatsapp 通知', '接收 whatsapp 通知消息', '接收 whatsapp 通知訊息',
    'get whatsapp notifications', 'receive whatsapp notifications',
    'turn on whatsapp notifications', 'terima pemberitahuan whatsapp',
}
NOTIFICATION_DISMISS_BUTTON = re.compile(
    r'^(?:暂不|暂不接收|暫不|暫不接收|稍后|稍後|稍后再说|稍後再說|'
    r'以后再说|以後再說|暂时不要|暫時不要|暂不启用|暫不啟用|暂不允许|暫不允許|'
    r'不接收|不用了|不用謝|不用谢|不，谢谢|不，謝謝|'
    r'Not now|Maybe later|Later|No thanks|No, thanks|Bukan sekarang|Nanti)$', re.I)
NOTIFICATION_CLOSE_BUTTON = re.compile(r'^(?:关闭|關閉|取消|Close|Cancel|Tutup|Batal)$', re.I)


def visible_modal_dialogs(page):
    dialogs = page.locator('[role="dialog"][aria-modal="true"]')
    return [dialogs.nth(i) for i in range(dialogs.count()) if dialogs.nth(i).is_visible()]


def dismiss_notification_popup(page):
    """只在发送前使用。未知弹窗/按钮、多个弹窗或关闭失败时停止操作。"""
    dialogs = visible_modal_dialogs(page)
    if not dialogs:
        return False
    labels = [d.get_attribute('aria-label') or '' for d in dialogs]
    if (len(dialogs) != 1 or
            ' '.join(labels[0].split()).casefold() not in NOTIFICATION_DIALOG_LABELS):
        raise RuntimeError(f'检测到未知或多个 WhatsApp 弹窗，暂停操作，请人工检查：{labels}')
    dialog = dialogs[0]
    # 优先选择明确的‘暂不’，只有没有此类按钮才考虑关闭/取消。
    safe = []
    for pattern in (NOTIFICATION_DISMISS_BUTTON, NOTIFICATION_CLOSE_BUTTON):
        buttons = dialog.get_by_role('button', name=pattern)
        safe = [buttons.nth(i) for i in range(buttons.count())
                if buttons.nth(i).is_visible() and buttons.nth(i).is_enabled()]
        if safe:
            break
    if len(safe) != 1:
        raise RuntimeError(f'检测到 WhatsApp 通知弹窗，但安全关闭按钮数量={len(safe)}；请人工关闭')
    LOG.info('检测到 WhatsApp 通知弹窗，尝试关闭（不启用通知）')
    safe[0].click(timeout=3000)
    dialog.wait_for(state='hidden', timeout=3000)
    if visible_modal_dialogs(page):
        raise RuntimeError('关闭通知提示后仍存在弹窗，请人工检查')
    LOG.info('WhatsApp 通知弹窗已关闭，继续原有流程')
    return True


def pre_send_ui_action(page, action):
    """仅供搜索/打开群组使用；超时后确实关闭通知弹窗才允许重试一次。"""
    dismiss_notification_popup(page)
    try:
        action()
    except PlaywrightTimeoutError:
        if not dismiss_notification_popup(page):
            raise
        LOG.info('通知弹窗导致操作超时，安全重试一次发送前操作')
        action()


def ready_page(context):
    pages = [p for p in context.pages if not p.is_closed()
             and p.url.startswith('https://web.whatsapp.com/')]
    if len(pages) != 1:
        raise RuntimeError(f'WhatsApp Web 标签页数量={len(pages)}，要求恰好一个')
    page = pages[0]
    if page.evaluate('() => document.readyState') not in ('interactive', 'complete'):
        raise RuntimeError('WhatsApp Web 未加载完成')
    side = page.locator('#side')
    if side.count() != 1 or not side.is_visible():
        raise RuntimeError('WhatsApp Web 未登录或聊天列表未就绪')
    dismiss_notification_popup(page)  # 领取任务前先处理弹窗
    return page


def check_header(page):
    # 只检查当前聊天的标题；全页 header 可能包含其他弹窗或侧栏标题。
    # WhatsApp 更新后，群名有时仅存在于 title 属性而非可见文本节点。
    header = page.locator('#main header')
    if header.count() != 1 or not header.is_visible():
        raise RuntimeError('当前聊天标题未就绪，禁止发送')
    names = header.locator('[title]')
    for i in range(names.count()):
        item = names.nth(i)
        if item.get_attribute('title') == GROUP and item.is_visible():
            return
    exact = header.get_by_text(GROUP, exact=True)
    if exact.count() == 1 and exact.is_visible():
        return
    raise RuntimeError('聊天标题不是指定测试群，禁止发送')


def open_test_chat(page):
    page.wait_for_selector('#side', timeout=30000)
    selectors = [
        '#side [contenteditable="true"][data-tab]',
        '#side [contenteditable="true"]',
        '[aria-label="搜索或开始新聊天"]',
        '[aria-label="Search input textbox"]',
    ]
    search = None
    for selector in selectors:
        candidate = page.locator(selector)
        count = candidate.count()
        LOG.info('搜索框检查 %s → %s', selector, count)
        if count == 1 and candidate.is_visible():
            search = candidate
            break
    if search is None:
        raise RuntimeError('找不到 WhatsApp 搜索框')
    pre_send_ui_action(page, lambda: search.fill(GROUP))
    page.wait_for_timeout(2000)

    def click_exact_group():
        # 若弹窗导致重试，重新检查群组唯一性，不能沿用旧匹配。
        matches = page.locator('#side span[title]').filter(has_text=GROUP)
        exact = [matches.nth(i) for i in range(matches.count())
                 if matches.nth(i).get_attribute('title') == GROUP
                 and matches.nth(i).is_visible()]
        LOG.info('测试群标题匹配数量=%s', len(exact))
        if len(exact) != 1:
            raise RuntimeError(f'测试群标题匹配数量={len(exact)}，停止发送')
        exact[0].click()

    pre_send_ui_action(page, click_exact_group)
    page.wait_for_timeout(1000)
    dismiss_notification_popup(page)
    check_header(page)


def outgoing_snapshot(page, message):
    """按 WhatsApp 的 message-out 容器识别本人消息；严格比较正文和新增 ID。"""
    return page.evaluate(r"""(expected) => {
        const main = document.querySelector('#main');
        if (!main) throw new Error('找不到聊天主区域 #main');
        const canonical = s => (s || '')
            .replace(/[\s\u00a0\u200b\u200c\u200d\ufeff\ufe0e\ufe0f]/g, '');
        // WhatsApp Web 的 selectable-text 常把 emoji / 项目符号渲染成独立节点，
        // innerText / textContent 会丢掉它们；仅在严格匹配失败后允许忽略这些装饰符号。
        // 姓名、日期、时间、地点及所有普通文字仍必须完整一致。
        const contentCanonical = s => canonical(s)
            .replace(/\p{Extended_Pictographic}/gu, '')
            .replace(/[•▪●◦]/g, '')
            .replace(/[\u20e3\u200d]/g, '');
        const want = canonical(expected);
        const wantContent = contentCanonical(expected);
        const matched = [], samples = [], ids = [];
        let total = 0;
        // 新版 WhatsApp Web 的本人消息通常使用 .message-out。
        // 旧版仅用 aria-label="你："，可能漏掉刚发送的新消息。
        for (const node of main.querySelectorAll('[data-id]')) {
            const container = node.matches('[data-testid="msg-container"]')
                ? node : node.querySelector('[data-testid="msg-container"]');
            const bubble = container || node.closest('.message-out') || node.querySelector('.message-out') || node;
            const outgoing = node.classList.contains('message-out') ||
                !!node.closest('.message-out') ||
                !!node.querySelector('.message-out') ||
                bubble.classList.contains('message-out') ||
                !!node.querySelector('[aria-label="你："]');
            if (!outgoing) continue;
            const id = node.getAttribute('data-id') || '';
            if (!id || ids.includes(id)) continue;
            total++;
            ids.push(id);
            const all = Array.from(bubble.querySelectorAll('[data-testid="selectable-text"], .selectable-text, .copyable-text span[dir]'));
            const top = all.filter(el => !all.some(other => other !== el && other.contains(el)));
            const variants = [];
            for (const el of top) {
                variants.push(el.innerText || '');
                variants.push(el.textContent || '');
                const copy = el.cloneNode(true);
                for (const img of copy.querySelectorAll('img[alt]')) {
                    img.replaceWith(document.createTextNode(img.getAttribute('alt') || ''));
                }
                variants.push(copy.textContent || '');
            }
            variants.push(top.map(el => el.innerText || '').join('\n'));
            variants.push(top.map(el => {
                const copy = el.cloneNode(true);
                for (const img of copy.querySelectorAll('img[alt]')) {
                    img.replaceWith(document.createTextNode(img.getAttribute('alt') || ''));
                }
                return copy.textContent || '';
            }).join('\n'));
            const exact = variants.some(body => canonical(body) === want);
            const contentExact = !exact && wantContent.length >= 30 &&
                variants.some(body => contentCanonical(body) === wantContent);
            if (exact || contentExact) matched.push({id, mode: exact ? 'exact' : 'text-without-decorative-emoji'});
            if (samples.length < 5) samples.push({
                id, bodies: [...new Set(variants)].filter(Boolean).slice(0, 3)
                    .map(x => x.slice(0, 160)),
                expectedLength: expected.length
            });
        }
        return {total, ids, matched, samples};
    }""", message)


def newly_visible_outgoing(before, after):
    """只有发送前不存在的本人消息 ID 且正文完整相符，才能确认。"""
    old_ids = set(before['ids'])
    return any(item['id'] not in old_ids for item in after['matched'])


def verify_after_send(page, message, before):
    """Read-only verification except expanding messages; never press Enter again."""
    deadline = time.monotonic() + 30
    expanded_ids = set()
    after = None
    while time.monotonic() < deadline:
        page.wait_for_timeout(500)
        try:
            check_header(page)
            after = outgoing_snapshot(page, message)
            check_header(page)
        except (RuntimeError, PlaywrightError) as exc:
            LOG.warning("发送后界面暂未就绪，仅等待核对：%s", exc)
            continue
        LOG.info("发送后检查：本人消息=%s，完全匹配=%s", after["total"], len(after["matched"]))
        if newly_visible_outgoing(before, after):
            return "sent", "检测到测试群新增完整本人消息（非送达回执）"
        for msg_id in set(after["ids"]) - set(before["ids"]) - expanded_ids:
            try:
                check_header(page)
                nodes = page.locator("#main [data-id]")
                for j in range(nodes.count()):
                    node = nodes.nth(j)
                    if node.get_attribute("data-id") != msg_id:
                        continue
                    more = node.get_by_text(re.compile(r"^(Read more|阅读更多|查看更多|展开全文|显示更多|继续阅读|阅读全文|Baca lagi)\s*$", re.I))
                    if more.count() == 1 and more.is_visible():
                        more.click(timeout=2000)
                        expanded_ids.add(msg_id)
                    break
            except (RuntimeError, PlaywrightError) as exc:
                LOG.warning("展开消息暂未成功：%s", exc)
    LOG.warning("发送后核对超时；最后本人消息数=%s", after["total"] if after else None)
    return "uncertain", "已按 Enter，但未能确认新增本人消息；禁止自动重试"


def can_continue_after_uncertain(page):
    """Only resume different jobs if original test chat and empty editor are verified."""
    try:
        check_header(page)
        editor = page.locator('footer [contenteditable="true"][role="textbox"]')
        return editor.count() == 1 and editor.is_visible() and not editor.inner_text().strip() and not editor.text_content().strip()
    except Exception:
        return False


def send_test(page, message):
    """返回 status, reason；按 Enter 后异常一律 uncertain。"""
    if not isinstance(message, str) or not message.strip():
        return 'failed', '空消息，拒绝发送'
    open_test_chat(page)
    editor = page.locator('footer [contenteditable="true"][role="textbox"]')
    if editor.count() != 1 or not editor.is_visible():
        raise RuntimeError('找不到唯一消息输入框')

    # 自动模式下先确保输入框为空，避免发送别人的草稿。
    if AUTO and (editor.inner_text().strip() or editor.get_attribute('data-lexical-editor') is None and editor.text_content().strip()):
        return 'failed', '检测到未发送草稿；自动模式拒绝覆盖或发送'

    before = outgoing_snapshot(page, message) if AUTO else None
    if AUTO:
        LOG.info('发送前：聊天区本人消息=%s，完全匹配=%s，匹配ID=%s',
                 before['total'], len(before['matched']),
                 [x['id'] for x in before['matched']][-3:])
    dismiss_notification_popup(page)
    check_header(page)
    editor.fill(message)
    if AUTO:
        LOG.info('发送前历史聊天样本（非本次发送内容）=%s', before['samples'][-3:])
    if not AUTO:
        print('\n消息已填入测试群，请核对群名和内容。')
        answer = input('确认发送？输入 SEND 后回车；其他输入取消：').strip()
        if answer != 'SEND':
            try:
                editor.fill('')
            except Exception:
                LOG.warning('无法清空草稿，请人工检查')
            return 'failed', '操作员取消；未执行发送'
    try:
        dismiss_notification_popup(page)
        check_header(page)
    except Exception as exc:
        return 'failed', f'发送前群组或弹窗校验失败：{exc}'

    # 此处起可能已发出：任何异常均不可重试。
    try:
        editor.press('Enter')
        if AUTO:
            return verify_after_send(page, message, before)
        page.wait_for_timeout(1500)
    except Exception as exc:
        return 'uncertain', f'发送动作结果不明：{type(exc).__name__}: {exc}'
    print('\n请人工检查测试群聊天记录是否出现刚才的完整消息。')
    answer = input('确认出现请输入 CONFIRM；否则直接回车：').strip()
    if answer == 'CONFIRM':
        return 'sent', '操作员确认消息出现在测试群聊天记录（非送达回执）'
    return 'uncertain', '已尝试按 Enter，但操作员未确认；禁止自动重试'


def acquire_single_instance_lock():
    """Windows 上同一资料夹只允许运行一个发送端。"""
    lock_path = BASE / '.whatsapp_sender.lock'
    handle = open(lock_path, 'a+b')
    try:
        handle.seek(0)
        if not handle.read(1):
            handle.seek(0)
            handle.write(b'1')
            handle.flush()
        handle.seek(0)
        msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        handle.close()
        raise SystemExit('检测到另一个 WhatsApp 发送程序正在运行，请先关闭旧程序')
    atexit.register(handle.close)
    return handle


def run_1900_trigger_if_due(last_completed_date):
    """19:00 MYT：使用现有云端接口入队；云端负责开关、时间及防重复。"""
    now = datetime.now(ZoneInfo('Asia/Kuala_Lumpur'))
    today = now.date().isoformat()
    # 当前后台默认 19:00；如在后台修改通知时间，需同步调整这里的触发时间。
    if not (now.hour == 19 and now.minute < 5) or last_completed_date == today:
        return last_completed_date
    try:
        result = post('/schedule/api/whatsapp-agent/notice-1900/tick', {})
        LOG.info('19:00 报名通知 tick：%s', result)
        if result.get('status') in ('queued', 'already_queued', 'disabled'):
            return today
        # 云端若返回 outside_window，不记完成；仍仅在本地 19:00-19:04 尝试。
    except Exception:
        LOG.exception('19:00 通知触发失败；稍后在时间窗口内重试（云端有防重复）')
    return last_completed_date


def run_2200_trigger_if_due(last_attempt_date):
    """在 Sender 主循环中触发既有 tick；不重复实现云端排班逻辑。"""
    now = datetime.now(ZoneInfo('Asia/Kuala_Lumpur'))
    today = now.date().isoformat()
    if not (now.hour == 22 and now.minute < 20) or last_attempt_date == today:
        return last_attempt_date
    tick = BASE / 'whatsapp_roster_2200_tick.py'
    if not tick.is_file():
        LOG.error('22:00 tick 文件不存在：%s；本次不执行', tick)
        return today
    LOG.info('22:00 MYT：调用既有排班发布 tick（只启动一个 Sender）')
    try:
        result = subprocess.run(
            [sys.executable, str(tick), '--execute'],
            cwd=str(BASE), capture_output=True, text=True, timeout=100,
            check=False,
        )
        LOG.info('22:00 tick 返回码=%s；输出=%s', result.returncode,
                 (result.stdout or '').strip()[:2000])
        if result.stderr:
            LOG.warning('22:00 tick 错误输出=%s', result.stderr.strip()[:2000])
        # 仅在明确成功/已入队时标记完成；失败时窗口内可安全重试。
        # 云端使用事务锁、固定 created_by 和不可覆盖快照防止重复。
        import json
        output = (result.stdout or '').strip()
        for line in reversed(output.splitlines()):
            if line.startswith('Result:'):
                try:
                    data = json.loads(line.partition('Result:')[2].strip())
                except (ValueError, TypeError):
                    data = {}
                if result.returncode == 0 and data.get('status') in (
                        'queued', 'already_queued', 'published_no_message', 'disabled'):
                    return today
                break
    except Exception:
        LOG.exception('22:00 tick 调用异常；在窗口内尝试重试')
    return last_attempt_date


def run_morning_trigger_if_due(last_completed_slot):
    """Ask cloud at half-hour slots from 05:30–18:30 only.

    Cloud checks whether today is a special day (05:30) or normal day (07:00).
    Never trigger after the 22:00 roster; overnight additions wait until morning.
    """
    now = datetime.now(ZoneInfo('Asia/Kuala_Lumpur'))
    today = now.date().isoformat()
    if not (5 <= now.hour < 19 and (now.minute < 20 or 30 <= now.minute < 50)):
        return last_completed_slot
    slot = f'{now.hour:02d}:{"00" if now.minute < 20 else "30"}'
    key = (today, slot)
    if last_completed_slot == key:
        return last_completed_slot
    try:
        result = post('/schedule/api/whatsapp-agent/morning/tick', {})
        LOG.info('早上首次及其后每30分钟新增义工通知 tick：%s', result)
        if result.get('status') in ('queued', 'already_queued', 'no_new_assignments',
                                    'legacy_job_exists', 'disabled', 'outside_window'):
            return key
        # Missing 22:00 snapshot may become available; retry within the slot.
    except Exception:
        LOG.exception('新增义工通知触发失败；在本时段窗口内重试')
    return last_completed_slot


def save_browser_download(download):
    """Save manual browser downloads without changing the sending workflow."""
    target = None
    try:
        folder = Path.home() / 'Downloads'
        # Respect a relocated Windows Downloads known folder when available.
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders') as key:
                value, _ = winreg.QueryValueEx(key, '{374DE290-123F-4565-9164-39C4925E467B}')
                folder = Path(os.path.expandvars(value))
        except (ImportError, OSError):
            pass
        folder.mkdir(parents=True, exist_ok=True)
        name = re.split(r'[/\\]', download.suggested_filename or '')[-1]
        name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name).rstrip(' .') or 'download'
        if name.split('.')[0].upper() in {'CON', 'PRN', 'AUX', 'NUL', *('COM'+str(i) for i in range(1,10)), *('LPT'+str(i) for i in range(1,10))}:
            name = '_' + name
        original = Path(name)
        index = 0
        while True:
            candidate = folder / (name if index == 0 else f'{original.stem} ({index}){original.suffix}')
            try:
                with candidate.open('xb'):
                    pass
                target = candidate
                break
            except FileExistsError:
                index += 1
        download.save_as(str(target))
        LOG.info('文件下载已保存：%s', target)
    except Exception:
        if target is not None:
            try:
                target.unlink(missing_ok=True)
            except OSError:
                pass
        LOG.exception('文件下载保存失败；继续原有发送流程')


def attach_download_handler(page):
    page.on('download', save_browser_download)


def wait_for_startup(context):
    """Recover only before claiming jobs; never reload a healthy login page."""
    url = 'https://web.whatsapp.com/'
    retry_navigation = False
    LOG.info('等待 WhatsApp Web 登录及聊天列表就绪；网络异常时自动恢复...')
    while True:
        try:
            pages = [p for p in context.pages if not p.is_closed()]
            matches = [p for p in pages if p.url.startswith(url)]
            if len(matches) > 1:
                raise RuntimeError('存在多个 WhatsApp 标签页，请人工关闭多余标签页')
            if not matches or retry_navigation:
                page = matches[0] if matches else (pages[0] if pages else context.new_page())
                retry_navigation = False
                try:
                    page.goto(url, wait_until='domcontentloaded', timeout=60000)
                except PlaywrightTimeoutError:
                    # Navigation may still finish; inspect readiness before reloading.
                    LOG.warning('WhatsApp 网页加载超时，继续检查页面状态')
                except PlaywrightError:
                    retry_navigation = True
                    raise
            ready_page(context)
            LOG.info('WhatsApp Web 已就绪，开始检查测试消息队列')
            return
        except (PlaywrightError, RuntimeError) as exc:
            LOG.warning('启动阶段暂未就绪；%s 秒后重查：%s', POLL, exc)
            # A stalled document may need navigation again, but never reload
            # a loaded QR/login page merely because the chat list is absent.
            try:
                matches = [p for p in context.pages if not p.is_closed() and p.url.startswith(url)]
                if len(matches) == 1:
                    state = matches[0].evaluate('() => document.readyState')
                    retry_navigation = state not in ('interactive', 'complete')
            except PlaywrightError:
                retry_navigation = True
            time.sleep(POLL)


def main():
    _lock_handle = acquire_single_instance_lock()
    if not URL.startswith('https://') or not TOKEN or not GROUP:
        raise SystemExit('请配置 HTTPS WA_SERVER_URL、WHATSAPP_AGENT_TOKEN、WA_TEST_GROUP')
    if LOCAL_AUTO_ALLOWED and not AUTO_ACK:
        LOG.warning('未设置 WA_TEST_AUTO_ACKNOWLEDGED=YES；网页自动模式将保持关闭')
    print('仅领取 test / TEST_GROUP_ONLY 消息；正式群发送未启用。')
    print('模式：由网页开关控制；本机 WA_AUTO_SEND=true 与 WA_TEST_AUTO_ACKNOWLEDGED=YES 才允许自动发送')
    print('测试群：', GROUP, '；轮询：', POLL, '秒')
    with sync_playwright() as pw:
        context = pw.chromium.launch_persistent_context(
            str(BASE / 'wa_browser_profile'), headless=False, accept_downloads=True)
        try:
            context.on('page', attach_download_handler)
            for existing_page in context.pages:
                attach_download_handler(existing_page)
            wait_for_startup(context)
            last_morning_completed_date = None
            last_1900_completed_date = None
            last_2200_attempt_date = None
            while True:
                last_morning_completed_date = run_morning_trigger_if_due(last_morning_completed_date)
                last_1900_completed_date = run_1900_trigger_if_due(last_1900_completed_date)
                last_2200_attempt_date = run_2200_trigger_if_due(last_2200_attempt_date)
                try:
                    page = ready_page(context)
                except PlaywrightError as exc:
                    # 仅在领取任务之前的就绪检查中，容忍 WhatsApp Web 临时卡顿。
                    # 不重启浏览器、不重新领取已领取任务、不重试发送或 ACK。
                    if 'Timeout' in type(exc).__name__ or 'Timeout' in str(exc):
                        LOG.warning('WhatsApp Web 就绪检查超时，暂停领取；%s 秒后自动重查：%s', POLL, exc)
                        time.sleep(POLL)
                        continue
                    LOG.error('浏览器连接异常（非超时），退出并交由 Windows 守护程序安全重启：%s', exc)
                    return 20  # 仅在领取任何新任务之前，允许守护程序重启
                except RuntimeError as exc:
                    # WhatsApp Web 刷新、掉线或等待重新登录时，暂停领取并定时重查。
                    # 发送和 ACK 异常仍沿用原有停止机制，避免重复发送。
                    LOG.warning('WhatsApp Web 暂未就绪，暂停领取；%s 秒后重查：%s', POLL, exc)
                    time.sleep(POLL)
                    continue
                # Fetch the webpage switch before claiming each job. Fail closed if unreachable.
                global AUTO
                try:
                    config = post('/schedule/api/whatsapp-agent/config', {})
                    if not isinstance(config.get('auto_send'), bool):
                        raise ValueError('Agent config missing auto_send boolean')
                    AUTO = bool(config['auto_send']) and LOCAL_AUTO_ALLOWED and AUTO_ACK
                except Exception:
                    LOG.exception('无法读取网页自动发送开关；暂停领取，避免模式不明时发送')
                    time.sleep(POLL)
                    continue
                try:
                    job = post('/schedule/api/whatsapp-agent/claim', {'agent_id': AGENT}).get('job')
                except requests.RequestException:
                    LOG.warning('Render 连接超时或网络异常；%s 秒后重新领取（未执行 WhatsApp 发送）', POLL, exc_info=True)
                    time.sleep(POLL)
                    continue
                if not job:
                    LOG.info('没有待发送的测试消息，%s 秒后再检查', POLL)
                    time.sleep(POLL)
                    continue
                LOG.info('Claimed job %s', job['id'])
                if job.get('destination') != 'TEST_GROUP_ONLY':
                    status, reason = 'failed', '目标非 TEST_GROUP_ONLY，拒绝发送'
                else:
                    try:
                        status, reason = send_test(page, job['body'])
                    except Exception as exc:
                        LOG.exception('准备阶段异常；停止自动发送并人工核对')
                        # 无法证明是否已经按 Enter，保守地记为 uncertain。
                        status, reason = 'uncertain', f'执行过程异常，人工核对：{type(exc).__name__}: {exc}'
                try:
                    post('/schedule/api/whatsapp-agent/ack', {
                        'id': job['id'], 'agent_id': AGENT,
                        'status': status, 'error': reason,
                    })
                    LOG.info('Job %s -> %s (%s)', job['id'], status, reason)
                except Exception:
                    LOG.exception('ACK 失败；请人工检查 Supabase，不要重排任务')
                    break
                if (AUTO and status == 'uncertain' and
                        reason.startswith('已按 Enter，但未能确认新增本人消息') and
                        can_continue_after_uncertain(page)):
                    LOG.warning('Job %s 已隔离为 uncertain，不重发；测试群及空输入框已核对，继续其他任务', job['id'])
                    time.sleep(POLL)
                    continue
                if AUTO and status != 'sent':
                    LOG.error('自动测试结果非 sent，暂停继续领取，防止连续失败')
                    break
                time.sleep(POLL)
        except KeyboardInterrupt:
            LOG.info('人工停止')
        finally:
            try:
                context.close()
            except PlaywrightError:
                pass


if __name__ == '__main__':
    sys.exit(main())
