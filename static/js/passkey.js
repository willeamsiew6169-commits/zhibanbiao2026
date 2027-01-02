/* V1: localStorage is a display hint only. Credentials and grants stay in memory. */
(() => {
  'use strict';
  const MARK = 'gyt_passkey_configured_v1';
  const settings = document.getElementById('pk-settings');
  const zh = settings ? settings.dataset.zh === '1' : document.documentElement.lang.startsWith('zh');
  const tr = (a,b) => zh ? a : b;
  const $ = id => document.getElementById(id);
  const status = settings ? $('pk-status') : $('pk-quick-status');
  let busy = false;
  const supported = async () => {
    const phone = /iPhone|iPod|Android.*Mobile/i.test(navigator.userAgent);
    if (!phone || !window.isSecureContext || !window.PublicKeyCredential ||
        !navigator.credentials || !PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable) return false;
    try { return await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable(); }
    catch (_) { return false; }
  };
  function hint(on) { try { if (on) localStorage.setItem(MARK, '1'); else localStorage.removeItem(MARK); } catch (_) {} }
  function hasHint() { try { return localStorage.getItem(MARK) === '1'; } catch (_) { return false; } }
  const err = code => {
    if (code === 429) return tr('操作太频繁，请稍后再试。','Too many attempts. Try again later.');
    if (code === 404) return tr('功能暂未开放或凭证不存在。','Feature unavailable or passkey not found.');
    if (code === 409) return tr('通行密钥已存在或已达到上限，请管理现有凭证。','Passkey already exists or limit reached. Manage existing passkeys.');
    return tr('验证未完成，请检查编号、PIN 或通行密钥。也可使用原有 PIN 签到。','Verification incomplete. Check ID, PIN or passkey. PIN check-in is still available.');
  };
  async function api(path, data) {
    const response = await fetch('/passkey/' + path, {method:'POST', headers:{'Content-Type':'application/json'},
      credentials:'same-origin', cache:'no-store', body:JSON.stringify(data)});
    if (!response.ok) throw new Error(err(response.status));
    const result = await response.json();
    if (result.ok === false) throw new Error(err(400));
    return result;
  }
  async function bootstrap() {
    const r = await fetch('/passkey/bootstrap', {credentials:'same-origin',cache:'no-store'});
    if (!r.ok) throw new Error(err(r.status));
  }
  function decode(s) {
    const raw = atob(s.replace(/-/g,'+').replace(/_/g,'/') + '='.repeat((4-s.length%4)%4));
    return Uint8Array.from(raw, ch => ch.charCodeAt(0));
  }
  function encode(buffer) {
    const a = new Uint8Array(buffer);
    let s = '';
    for (const v of a) s += String.fromCharCode(v);
    return btoa(s).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'');
  }
  function options(o, registration) {
    // Explicit conversion supports browsers without newer parse*OptionsFromJSON helpers.
    o.challenge = decode(o.challenge);
    if (registration) o.user.id = decode(o.user.id);
    for (const key of ['excludeCredentials','allowCredentials'])
      if (o[key]) o[key] = o[key].map(x => ({...x,id:decode(x.id)}));
    return o;
  }
  function serialize(c, reg) {
    if (!c) throw new Error(err(400));
    const r = c.response;
    const response = {clientDataJSON:encode(r.clientDataJSON)};
    if (reg) {
      response.attestationObject=encode(r.attestationObject);
      if (r.getTransports) response.transports=r.getTransports();
    } else {
      response.authenticatorData=encode(r.authenticatorData);
      response.signature=encode(r.signature);
      response.userHandle=r.userHandle ? encode(r.userHandle) : null;
    }
    return {id:c.id,rawId:encode(c.rawId),type:c.type,response,
      clientExtensionResults:c.getClientExtensionResults()};
  }
  async function authenticate() {
    const start = await api('auth/options',{});
    const credential = await navigator.credentials.get({publicKey:options(start.options,false)});
    return api('auth/finish',{transaction:start.transaction,credential:serialize(credential,false)});
  }
  async function run(fn) {
    if (busy) return;
    busy = true;
    if (status) status.textContent=tr('处理中…','Working…');
    try { await bootstrap(); await fn(); }
    catch(e) {
      if (status) status.textContent = e.name === 'NotAllowedError' ?
        tr('已取消或手机未完成验证，可再试或使用 PIN。','Cancelled or verification incomplete. Retry or use PIN.') :
        (e.message && Object.getPrototypeOf(e) === Error.prototype ? e.message : err(400));
    } finally {busy=false;}
  }
  function pinData() {
    const volunteer_id=$('pk-id').value.trim(), pin=$('pk-pin').value.trim();
    $('pk-pin').value='';
    if(!volunteer_id || !pin) throw new Error(tr('请输入义工编号及 PIN。','Enter volunteer ID and PIN.'));
    return {volunteer_id,pin};
  }
  async function setupPage() {
    if (!await supported()) {
      status.textContent=tr('请使用支持通行密钥的手机浏览器，并通过 HTTPS 打开。原有 PIN 签到不受影响。','Use a passkey-capable phone browser over HTTPS. PIN check-in remains available.');
      return;
    }
    $('pk-controls').hidden=false;
    $('pk-enroll').onclick=()=>run(async()=>{
      const start=await api('register/options',pinData());
      const credential=await navigator.credentials.create({publicKey:options(start.options,true)});
      await api('register/finish',{transaction:start.transaction,credential:serialize(credential,true)});
      hint(true);
      status.textContent=tr('设置成功！正在返回签到首页…','Passkey enabled! Returning to check-in…');
      location.assign('/');
    });
    $('pk-recover').onclick=()=>run(async()=>{
      await authenticate(); // no grant is used for check-in on this settings page
      hint(true);
      location.assign('/');
    });
    $('pk-list').onclick=()=>run(async()=>{
      const list=$('pk-credentials'); list.replaceChildren();
      const result=await api('credentials',pinData());
      status.textContent=result.credentials.length ? tr('撤销前请再次输入同一编号及 PIN。','Enter the same ID and PIN again before revoking.') : tr('没有有效的通行密钥。','No active passkeys.');
      for (const c of result.credentials) {
        const li=document.createElement('li');
        const info=document.createElement('div');
        const fmt=d=>d ? new Date(d).toLocaleString(undefined,{timeZone:'Asia/Kuala_Lumpur'}) : tr('未使用','Not used');
        info.textContent=tr('注册：','Created: ')+fmt(c.created)+' · '+tr('最后使用：','Last used: ')+fmt(c.last_used);
        const button=document.createElement('button'); button.type='button';button.className='revoke';
        button.textContent=tr('撤销这个通行密钥','Revoke this passkey');
        button.onclick=()=>run(async()=>{
          if (!confirm(tr('确定撤销？同步到其他手机的同一个通行密钥也将失效。','Revoke? The same synced passkey on other phones will stop working too.'))) return;
          await api('revoke',{...pinData(),ref:c.ref});
          li.remove();
          status.textContent=tr('已撤销。','Revoked.');
          if (!list.children.length) hint(false);
        });
        li.append(info,button); list.appendChild(li);
      }
    });
  }
  async function home() {
    if (!status || !await supported()) return;
    $('pk-settings-link').hidden=false;
    $('pk-quick').hidden=!hasHint();
    $('pk-quick-btn').onclick=()=>run(async()=>{
      if ($('volunteerSigninForm').dataset.volBusy) return;
      clearTimeout(autoLookupTimer); ++lookupRequestSerial;
      enteredVolunteerPin=''; $('pin').value=''; $('volunteer_id').value='';
      invalidateLookup();
      const {grant,expires_in}=await authenticate();
      const data=await api('lookup',{grant});
      if (!data.ok || !data.volunteer || !data.volunteer.pin_ok) throw new Error(err(400));
      if ($('volunteerSigninForm').dataset.volBusy) return;
      // A PIN lookup started while the device dialog was open must not replace this modal.
      clearTimeout(autoLookupTimer); ++lookupRequestSerial;
      enteredVolunteerPin=''; $('pin').value=''; $('volunteer_id').value='';
      invalidateLookup();
      const deadline=Date.now()+expires_in*1000;
      let submitted=false;
      status.textContent=tr('已验证身份，请选择岗位完成签到。','Identity verified. Select a role to complete check-in.');
      showSigninModal(data, async item=>{
        if (submitted) return;
        if (Date.now()>=deadline) {closeSigninModal();status.textContent=tr('验证已过期，请重新验证。','Verification expired. Try again.');return;}
        const card=$('card_no').value.trim();
        if (item.role==='值班' && !card) {
          promptDutyCard($('signinModalCardNumber'),$('signinModalCardWarning'));return;
        }
        submitted=true;
        const btns=$('signinModalContent').querySelectorAll('button');
        btns.forEach(btn=>btn.disabled=true);
        $('signinSubmitStatus').textContent=tr('正在签到…','Checking in…');
        try {
          const result=await api('signin',{grant,role:item.role,card_no:item.role==='值班'?card:'',
            assignment_id:item.shift && item.shift.id && !item.shift.display_only ? String(item.shift.id) : ''});
          location.assign(result.next || '/');
        } catch(_) {
          closeSigninModal();
          status.textContent=tr('无法确认签到结果，请查看今日签到名单，必要时重新验证。','Unable to confirm result. Review today’s attendance; re-verify if needed.');
        }
      });
    });
  }
  if (settings) setupPage(); else home();
})();
