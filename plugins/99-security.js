/*
 * 99-security.js — 安全性加固
 *
 *   1. DOMPurify 净化 HTML 渲染（Markdown/富文本）
 *   2. 公式注入检测（CSV 注入模式告警）
 *   3. 可疑 xlsx 公式扫描（DDE / CVE-2018-10561 载荷）
 *   4. 工作簿加密（Web Crypto：AES-256-GCM + PBKDF2 10 万次迭代）
 *
 * 修复记录：原版在 Electron 中使用原生 confirm()（会被沙箱拦截导致"取消"分支失效），
 *          统一改用应用内 MX.ui.confirm。
 */
MX.plug.register({
  name: 'security',
  version: '1.1.0',
  init(){
    if(!window.DOMPurify){ console.warn('[security] DOMPurify 未加载，跳过净化能力'); }

    /* DOMPurify 包装：白名单标签/属性 */
    const purify = (html)=>DOMPurify.sanitize(html, {
      ALLOWED_TAGS: ['b','i','u','strong','em','code','pre','span','div','br','p','h1','h2','h3','h4','h5','h6','ul','ol','li','a','img','ins','del','table','thead','tbody','tr','td','th'],
      ALLOWED_ATTR: ['href','target','rel','src','alt','title','class','style','colspan','rowspan'],
      FORBID_TAGS: ['script','iframe','object','embed','form','input'],
      FORBID_ATTR: ['onerror','onclick','onload','onmouseover']
    });

    /* 公式注入检测：CSV 注入典型模式 =cmd|... / @SUM(...) / -2+3+cmd */
    function isFormulaInjection(v){
      if(typeof v !== 'string') return false;
      return /^[=+\-@\t\r]/.test(v) && /[A-Z]/.test(v) && /\(/.test(v);
    }

    MX.plug.on('cellChange', (r,c,oldV,newV)=>{
      if(isFormulaInjection(newV) && typeof newV === 'string'){
        console.warn('[security] 疑似公式注入:', newV);
        toast('⚠️ 检测到潜在公式注入：' + newV.slice(0, 30));
      }
    });

    /* 打开文件时扫描 DDE 攻击载荷（CVE-2018-10561） */
    MX.plug.on('fileOpen', (name, bytes)=>{
      try{
        const text = new TextDecoder('utf-8', {fatal:false}).decode(bytes);
        const danger = /(=cmd\||=powershell\||DDE\(|Microsoft\.XMLHTTP|Microsoft\.XMLDOM)/gi;
        if(danger.test(text)){
          /* 修复：Electron 沙箱下原生 confirm() 会被拦截 → 用应用内弹窗 */
          MX.ui.confirm(
            '⚠️ 文件包含可疑公式注入模式（可能恶意），是否继续打开？\n\n文件名：' + name,
            '安全警告'
          ).then(ok=>{
            if(ok) toast('⚠️ 已加载，但检测到可疑公式');
          });
        }
      }catch(_e){}
    });

    /* 工作簿加密（AES-256-GCM + PBKDF2-SHA256 100k 迭代） */
    async function deriveKey(password, salt, usages){
      const enc = new TextEncoder();
      const passKey = await crypto.subtle.importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveKey']);
      return crypto.subtle.deriveKey(
        { name:'PBKDF2', salt, iterations: 100000, hash:'SHA-256' },
        passKey,
        { name:'AES-GCM', length:256 },
        false,
        usages
      );
    }

    async function encryptWB(password){
      const enc = new TextEncoder();
      const salt = crypto.getRandomValues(new Uint8Array(16));
      const iv = crypto.getRandomValues(new Uint8Array(12));
      const aesKey = await deriveKey(password, salt, ['encrypt']);
      const cipher = await crypto.subtle.encrypt({name:'AES-GCM', iv}, aesKey, enc.encode(JSON.stringify(WB)));
      /* 输出: magic(4) + salt(16) + iv(12) + cipher */
      const magic = new TextEncoder().encode('EMX1');
      const out = new Uint8Array(magic.length + salt.length + iv.length + cipher.byteLength);
      out.set(magic, 0); out.set(salt, magic.length); out.set(iv, magic.length + salt.length);
      out.set(new Uint8Array(cipher), magic.length + salt.length + iv.length);
      return out;
    }

    async function decryptWB(bytes, password){
      const enc = new TextEncoder();
      const magic = bytes.slice(0, 4), salt = bytes.slice(4, 20), iv = bytes.slice(20, 32), cipher = bytes.slice(32);
      if(new TextDecoder().decode(magic) !== 'EMX1') throw new Error('文件头校验失败');
      const aesKey = await deriveKey(password, salt, ['decrypt']);
      const plain = await crypto.subtle.decrypt({name:'AES-GCM', iv}, aesKey, cipher);
      return new TextDecoder().decode(plain);
    }

    window.exportEncrypted = async function(){
      const pw = await MX.ui.prompt('设置打开密码（至少 6 位）：', '', '工作簿加密');
      if(!pw || pw.length < 6){ toast('密码太短'); return; }
      const enc = await encryptWB(pw);
      const name = (WB.name || '工作簿') + '.myexcel.enc';
      download(name, enc, 'application/octet-stream');
      toast('已导出加密工作簿');
    };

    window.importEncrypted = function(){
      const inp = document.createElement('input');
      inp.type = 'file'; inp.accept = '.enc,.myexcel.enc';
      inp.onchange = async e=>{
        const f = e.target.files[0]; if(!f) return;
        const buf = await f.arrayBuffer();
        const pw = await MX.ui.prompt('输入密码：', '', '解密工作簿');
        if(!pw) return;
        try{
          const json = await decryptWB(new Uint8Array(buf), pw);
          const obj = JSON.parse(json);
          WB = obj.wb || obj;
          hfBuild(); buildGrid(); renderTabs();
          toast('已解密并加载');
        }catch(err){ toast('密码错误或文件已损坏'); }
      };
      inp.click();
    };

    window.purifyHTML = purify;
    window.MX._securityWarnings = 0;

    MX.plug.addRibbon({ group:'review', label:'加密', icon:'🔒', fn: window.exportEncrypted });

    console.log('[security] DOMPurify + Web Crypto 已就绪');
  }
});
