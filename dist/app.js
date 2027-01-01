/* OrderFlow — browser-local trade order workspace. */
(() => {
  'use strict';
  const $ = (s,root=document) => root.querySelector(s);
  const $$ = (s,root=document) => Array.from(root.querySelectorAll(s));
  const esc = v => String(v ?? '').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const norm = v => String(v ?? '').normalize('NFKC').toLowerCase().replace(/[\s\-—_，,。:：;；（）()【】\[\]\/\\]/g,'');
  const uid = () => crypto.randomUUID?.() || Math.random().toString(36).slice(2)+Date.now();
  // 单元格没套日期格式时，Excel 里只剩序列号；这里按日期字段还原。
  function excelSerialText(v){
    const n=Number(String(v).trim());
    if(!Number.isFinite(n)||n<1||n>2958465)return String(v);
    const d=new Date(Date.UTC(1899,11,30)+Math.round(n*86400000));
    if(Number.isNaN(d.getTime()))return String(v);
    const iso=d.toISOString();
    return iso.endsWith('T00:00:00.000Z')?iso.slice(0,10):iso.slice(0,19).replace('T',' ');
  }
  // 只保留 11 位手机号，去掉分机、括号、空格等后缀。
  function normalizePhone(v){
    const raw=String(v==null?'':v).trim();
    if(!raw)return '';
    const digits=raw.replace(/\D/g,'');
    const hit=digits.match(/1[3-9]\d{9}/);
    return hit?hit[0]:raw;
  }
  function nextProductSku(){const used=new Set(state?state.products.map(p=>norm(p.internalSku)):[]);let n=(state?state.products.length:0)+1,code;do{code=`OF-${String(n++).padStart(3,'0')}`;}while(used.has(norm(code)));return code;}
  const copy = obj => JSON.parse(JSON.stringify(obj));
  const stamp = () => new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());
  const icons = {
    upload:'<path d="M12 16V3m-5 5 5-5 5 5M4 15v5a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-5"/>',
    file:'<path d="M14 2H5v20h14V7l-5-5Zm0 0v6h5M8 12h8m-8 4h8"/>',
    check:'<path d="m5 12 4 4L19 6"/>',
    box:'<path d="m12 2 9 5v10l-9 5-9-5V7l9-5Zm0 10v10M3 7l9 5 9-5M8 4l9 5"/>',
    clock:'<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
    arrow:'<path d="M4 12h16m-6-6 6 6-6 6"/>',
    download:'<path d="M12 3v12m-5-5 5 5 5-5M4 16v5h16v-5"/>',
    plus:'<path d="M12 4v16M4 12h16"/>',
    shield:'<path d="m12 2 8 4v6c0 5-8 10-8 10S4 17 4 12V6l8-4Z"/><path d="m8 12 3 3 5-6"/>',
    search:'<circle cx="10" cy="10" r="6"/><path d="m15 15 6 6"/>',
    link:'<path d="m10 13 4-4m-7 7-2 2a4 4 0 0 0 6 5l4-4a4 4 0 0 0 0-6m2-5 2-2a4 4 0 0 0-6-5L9 5a4 4 0 0 0 0 6"/>'
  };
  const icon = (name,cls='') => `<svg class="icon ${cls}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${icons[name]||icons.file}</svg>`;
  const FIELDS = [
    ['orderNo','订单号',['订单编号','网单编号','网单号','订单号','订单编码','外部订单号','订单号码']],
    ['productName','商品名称',['商品名称','产品名称','货品名称','品名','名称','商品','标准商品名','商品标题','宝贝名称']],
    ['quantity','数量',['购买数量','商品数量','数量','件数','订购数量','销售数量','采购数量','发货数量']],
    ['recipient','收货人',['收货人/提货人','收货人','收件人','收货姓名','收件姓名','收货人姓名','收件人姓名']],
    ['phone','收货电话',['收货人手机号/提货人手机号','收货电话','收货人电话','收件人手机','收货人手机号','手机号','联系电话','电话','手机','收货手机','收货人手机','收件人手机号','联系方式']],
    ['address','详细地址',['收货地址/提货地址','收货地址','详细地址','收件地址','地址','收货人地址','收件人地址','地址包含省市区','收货详细地址']],
    ['sourceSku','客户商品编码',['SKU码','SKU编码','商品编码','产品编码','货品编码','商家编码','sku']],
    ['barcode','69码 / 条码',['69码','条码','商品条码','条形码','国际条码','EAN','UPC']],
    ['sourceSpec','来源规格',['规格属性','商品规格','规格','产品规格','商品规格信息','规格信息','颜色及规格','属性']],
    ['sourceLineId','订单明细ID',['订单明细编号','子订单编号','明细编号','子项ID','子项编号','订单商品编号']],
    ['buyerNickname','买家昵称',['买家昵称','买家账号','客户昵称']],
    ['remark','备注',['买家备注','客户备注','订单备注','备注']],
    ['date','下单时间',['下单时间','支付时间','付款完成时间','订单日期','时间','订单时间','创建时间','付款时间']],
    ['carrier','物流公司',['物流公司','快递公司','承运商','配送方式']],
    ['trackingNo','快递单号',['快递单号','运单号','物流单号','快递编号']],
    ['province','省',['省','省份','收货省']],['city','市',['市','城市','收货市']],['district','区',['区','区县','收货区']],
    ['unitPrice','源单价',['成交价','商品单价','单价','销售单价']]
  ];
  const EXPORT_FIELDS = [['orderNo','订单号'],['paidAt','付款时间'],['buyerMessage','买家留言'],['freight','运费'],['paidAmount','实付金额'],['postcode','邮编'],['cod','货到付款'],['codAmount','代收金额'],['amount','商品金额'],['carrier','物流公司'],['trackingNo','快递单号'],['productType','商品类型'],['erpCode','电商ERP编码'],['importedAt','导入时间'],['handled','是否处理'],['supplierName','供应商名称'],['buyerNickname','买家昵称'],['recipient','收货人'],['address','详细地址'],['phone','收货电话'],['supplierSku','供应商商品编码'],['quantity','数量'],['productName','统一商品名称'],['sourceProductName','来源商品名称'],['internalSku','内部编码'],['spec','标准规格'],['customer','客户'],['remark','备注'],['date','下单时间'],['province','省'],['city','市'],['district','区'],['sourceSku','客户商品编码'],['unitPrice','源单价'],['constant','固定值'],['blank','留空']];
  const BUILTIN_TEMPLATES = [
    { name: '圣迪乐', sheetName: 'Sheet1', columns: [['订单号', 'orderNo'], ['买家昵称', 'buyerNickname'], ['收货人', 'recipient'], ['详细地址', 'address'], ['收货人电话', 'phone'], ['商品编码', 'supplierSku'], ['数量', 'quantity'], ['导入时间', 'importedAt'], ['是否处理', 'handled']] },
    { name: '十月稻田', sheetName: '标准订单', columns: [['收件人', 'recipient'], ['收货手机', 'phone'], ['收货座机', 'blank'], ['省', 'province'], ['市', 'city'], ['区', 'district'], ['详细地址', 'address'], ['商品类型', 'productType'], ['商品名称', 'productName'], ['电商ERP商品编码', 'erpCode'], ['下单数量', 'quantity'], ['单价', 'unitPrice'], ['总金额', 'amount']] },
    { name: '糯之光', sheetName: 'Sheet1', columns: [['时间', 'date'], ['商品名称', 'productName'], ['商品规格信息', 'spec'], ['销售数量', 'quantity'], ['收货人', 'recipient'], ['收货人手机', 'phone'], ['收货人地址', 'address'], ['快递公司', 'carrier'], ['快递单号', 'trackingNo']] },
    { name: '和世嘉', sheetName: 'sheet1', columns: [['<必填>订单号', 'orderNo', '', true], ['下单时间', 'date'], ['付款时间', 'paidAt'], ['备注', 'remark'], ['买家留言', 'buyerMessage'], ['运费', 'freight'], ['<必填>实付总额', 'paidAmount', '', true], ['<必填>收货人', 'recipient', '', true], ['手机', 'phone'], ['<必填>地址', 'address', '', true], ['快递', 'carrier'], ['邮编', 'postcode'], ['货到付款', 'cod'], ['代收金额', 'codAmount'], ['<必填>商品编码', 'supplierSku', '', true], ['商品名称', 'productName'], ['规格名称', 'spec'], ['数量', 'quantity'], ['<必填>单价', 'unitPrice', '', true], ['<必填>实付', 'amount', '', true]] }
  ].map(t => Object.assign({}, t, { columns: t.columns.map(c => ({ header: c[0], field: c[1], fallback: c[2] || '', required: !!c[3] })) }));
  const UNIFIED = [['orderNo','订单号'],['customer','客户'],['sourceProductName','来源商品名称'],['productName','统一商品名称'],['internalSku','内部编码'],['supplierName','供应商'],['supplierSku','供应商商品编码'],['spec','标准规格'],['quantity','数量'],['recipient','收货人'],['phone','收货电话'],['address','详细地址'],['buyerNickname','买家昵称'],['remark','备注'],['date','下单时间'],['sourceSku','客户商品编码'],['unitPrice','源单价'],['sourceFile','来源文件'],['sourceSheet','来源工作表'],['sourceRow','原始行号']];
  let state, db, view='import', filter='all', dateFilter='today', shipmentDate='today', exportPreset='today', exportFrom='', exportTo='', query='', page=1, productPage=1, supplierFilter='all', selectedExport='', pending=[], importDraft=null, modalReturn=null, storageFailure=false;
  // 云端读取状态：ok=false 表示这次没读到（未登录 / 网络 / 权限），界面必须拒绝写入，
  // 更不能拿空白工作区去覆盖线上数据。
  let cloudBoot = { ok: false, exists: false, error: '' };
  let localMigrateInfo = null;
  const seed = () => ({version:1,suppliers:[copy(OrderSeed.supplier)],products:copy(OrderSeed.products),batches:[],activeBatchIds:[],orders:[],customers:[],recharges:[],profiles:{},fieldAliases:{},unified:null,history:[]});
  const pById = id => state.products.find(p=>p.id===id);
  const sById = id => state.suppliers.find(s=>s.id===id);
  const invalidate = () => { state.unified=null; };
  const history = action => {state.history.unshift({time:new Date().toISOString(),action});state.history=state.history.slice(0,50);};
  const activeRows = () => {const ids=new Set(state.activeBatchIds);return state.orders.filter(r=>ids.has(r.batchId));};
    function repairOrderNo(v) {
    if (v.orderNoRepaired) return 0;
    let n = 0;
    for (const o of v.orders || []) {
      if (!o.raw) continue;
      const key = Object.keys(o.raw).find(k => norm(k) === '订单编号' || norm(k) === '订单号');
      if (!key) continue;
      const val = String(o.raw[key] == null ? '' : o.raw[key]).trim();
      if (!val) continue;
      if (String(o.orderNo || '').trim() !== val) { o.orderNo = val; n++; }
    }
    v.orderNoRepaired = true;
    return n;
  }
  function migrateScope(v){
    if(!v.fieldAliases||typeof v.fieldAliases!=='object'||Array.isArray(v.fieldAliases))v.fieldAliases={};
    if(!Array.isArray(v.activeBatchIds))v.activeBatchIds=v.batches.map(b=>b.id);
    const ids=new Set(v.batches.map(b=>b.id));v.activeBatchIds=[...new Set(v.activeBatchIds.filter(id=>ids.has(id)))];
    // Quote-sheet fields added later: keep older saved workspaces readable.
    for(const p of v.products){p.barcode??='';p.brand??='';p.category??='';p.cost??='';p.groupPrice??='';p.broadcastPrice??='';p.suggestPrice??='';p.marginOwn??='';p.marginBroadcast??='';p.jdPrice??='';p.link??='';p.sourceFile??='';}
    for(const s of v.suppliers)if(s.derived===undefined)s.derived=false;
    if(!Array.isArray(v.customers)){v.customers=[];const seen=new Set();for(const o of v.orders){const n=String(o.customer||'').trim();if(!n)continue;const k=norm(n);if(seen.has(k))continue;seen.add(k);v.customers.push({id:uid(),name:n,contact:'',phone:'',note:'',deposit:'',createdAt:new Date().toISOString()});}}
    for(const c of v.customers)if(c.deposit===undefined)c.deposit='';
    repairOrderNo(v);
    if(!v.specExtracted){for(const o of v.orders||[]){if(String(o.sourceSpec||'').trim())continue;const sp=splitNameSpec(o.productName);if(sp.spec){o.sourceSpec=sp.spec;o.productName=sp.name;}}v.specExtracted=true;}
    for(const c of v.customers)for(const k of ['companyName','creditCode','companyAddress','contact','phone','bankName','bankBranch','bankCode','bankAccount','license','businessScope'])if(c[k]===undefined)c[k]='';
    for(const o of v.orders){if(o.carrier===undefined)o.carrier='';if(o.trackingNo===undefined)o.trackingNo='';if(o.barcode===undefined)o.barcode='';if(o.invoiced===undefined)o.invoiced=false;
    for(const k of ['paidAt','buyerMessage','freight','paidAmount','postcode','cod','codAmount','productType','erpCode','reconStatus','payStatus','payee','payMethod','supReconStatus','supPayStatus','supPayee','supPayMethod','supPaidAt'])if(o[k]===undefined)o[k]='';}
    if(!Array.isArray(v.recharges)){v.recharges=[];for(const c of v.customers){const n=Number(c.deposit);if(Number.isFinite(n)&&n>0)v.recharges.push({id:uid(),customer:c.name,amount:n,date:String(c.createdAt||new Date().toISOString()).slice(0,10),note:'历史充值',createdAt:new Date().toISOString()});}}
    for(const r of v.recharges){if(!r.kind)r.kind='customer';if(!r.name)r.name=r.customer||'';}
    // 报价没有生效日期（旧版「最早」）的，换成实际日期：有下一段从它的上一年同一天算起，否则默认 2025-01-01。
    for(const p of v.products){
      if(!Array.isArray(p.quotes))p.quotes=[];
      for(const q of p.quotes){if(q.from===undefined)q.from='';}
      const qgroups=new Map();
      for(const q of p.quotes){const k=norm(q.customer);if(!qgroups.has(k))qgroups.set(k,[]);qgroups.get(k).push(q);}
      for(const list of qgroups.values()){
        list.sort((a,b)=>String(a.from||'').localeCompare(String(b.from||'')));
        list.forEach((q,i)=>{if(!q.from)q.from=quoteStartFallback(list,i);});
      }
    }
    if(!v.costHistoryMigrated){for(const p of v.products){if(!Array.isArray(p.costHistory))p.costHistory=[];const n=Number(p.cost);if(!p.costHistory.length&&Number.isFinite(n)&&n>0)p.costHistory.push({price:n,from:''});}v.costHistoryMigrated=true;}
    for(const p of v.products)for(const a of p.aliases||[]){const c=OrderSeed.candidates.find(c=>c.productId===p.id&&norm(c.customer)===norm(a.customer)&&norm(c.name)===norm(a.name));if(c&&c.spec&&norm(a.spec)===norm(c.spec))a.spec='';}
  }
  function refreshBatchExportFlags(){
    for(const b of state.batches){const rows=state.orders.filter(r=>r.batchId===b.id&&!r.excluded);if(rows.length&&rows.every(r=>r.exportedAt))b.exportedAt=rows.map(r=>r.exportedAt).sort().pop();else delete b.exportedAt;}
  }
  function includeNewBatch(id){refreshBatchExportFlags();if(!state.activeBatchIds.includes(id))state.activeBatchIds.push(id);}
  function markExported(rows){const ids=new Set(rows.map(r=>r.id)),time=new Date().toISOString();for(const r of state.orders)if(ids.has(r.id))r.exportedAt=time;refreshBatchExportFlags();}
  async function init() {
    try {
      const loaded = await OrderStore.load();
      state = loaded ? loaded.state : null;
      const info = (OrderStore.lastLoad || {});
      cloudBoot = { ok: !!info.ok, exists: !!info.exists, error: '' };
    } catch(e) {
      storageFailure = true;
      const info = (OrderStore.lastLoad || {});
      cloudBoot = { ok: false, exists: false, error: (e && e.message) || '读取失败' };
      console.error('[OrderFlow] 读取工作区失败', e);
    }
    if(!state || state.version!==1) state=seed();
    try{migrateScope(state);}catch(e){console.error("[OrderFlow] 数据迁移失败",e);}
    if(OrderStore.mode==='cloudbase' && cloudBoot.ok && !cloudBoot.exists) localMigrateInfo = await readLocalMigrateInfo();
    bindShell();
    try { startIdleGuard(); } catch (e) { console.warn('[OrderFlow] 闲置保护启动失败', e); }
    try{render();}catch(e){
      console.error("[OrderFlow] 页面渲染失败",e);
      const box=document.getElementById("content");
      if(box){box.innerHTML="";const note=document.createElement("div");note.className="alert warning";note.style.margin="24px";note.textContent="页面初始化失败："+(e&&e.message?e.message:e)+"。请在浏览器控制台查看详细错误，或用右上角「恢复备份」还原数据。";box.append(note);}
      toast("页面初始化失败，请查看控制台或恢复备份。","warning");
    }
    if(storageFailure && OrderStore.mode!=='cloudbase')toast('浏览器未允许本地存储，请在关闭前导出备份。','warning');
  }
  function mergeOnlyAdditions(remote, local) {
    if (!remote || !Array.isArray(remote.orders) || !Array.isArray(local.orders)) return null;
    const rIds = new Set(remote.orders.map(o => o.id));
    const rBatches = new Set((remote.batches || []).map(b => b.id));
    const addedOrders = local.orders.filter(o => !rIds.has(o.id));
    const addedBatches = (local.batches || []).filter(b => !rBatches.has(b.id));
    if (local.orders.length - addedOrders.length !== remote.orders.length) return null;
    if ((local.batches || []).length - addedBatches.length !== (remote.batches || []).length) return null;
    if (!addedOrders.length && !addedBatches.length) return null;
    const merged = copy(remote);
    merged.orders = [...remote.orders, ...addedOrders];
    merged.batches = [...(remote.batches || []), ...addedBatches];
    merged.activeBatchIds = [...new Set([...(remote.activeBatchIds || []), ...addedBatches.map(b => b.id)])];
    const names = new Set((remote.customers || []).map(c => norm(c.name)));
    const extraCustomers = (local.customers || []).filter(c => !names.has(norm(c.name)));
    merged.customers = [...(remote.customers || []), ...extraCustomers];
    merged.history = [...(remote.history || []), { at: new Date().toISOString(), text: '检测到他人更新，已自动合并本次导入' }].slice(-200);
    return merged;
  }

  async function save() {
    try { await OrderStore.save(copy(state)); }
    catch(e){
      const msg = e && e.message ? e.message : '保存失败，请立即备份数据。';
      if (e && e.notReady) {
        window.__saveFailedAt = Date.now();
        setTimeout(() => openModal('云端数据未就绪', `<p><strong>本次修改没有写入云端。</strong></p><p class="muted">${esc(msg)}</p><p class="muted">为避免覆盖线上正式数据，系统已暂停写入。请先刷新页面或重新登录。</p>`, `<button class="btn secondary" data-cancel>关闭</button><button class="btn" id="notready-reload">刷新页面</button>`, true), 0);
        setTimeout(() => { const b = $('#notready-reload'); if (b) b.onclick = () => location.reload(); }, 0);
        return;
      }
      if ((e && e.conflict) || /已被他人修改/.test(msg)) {
        try {
          const remote = await OrderStore.load();
          const merged = mergeOnlyAdditions(remote && remote.state, state);
          if (merged) {
            state = merged;
            invalidate();
            await OrderStore.save(copy(state));
            render();
            toast('检测到其他人刚更新了数据，本次导入已自动合并到最新数据上。');
            return;
          }
        } catch (err2) { console.warn('[OrderFlow] 自动合并失败', err2); }
        window.__saveFailedAt = Date.now();
        setTimeout(() => openModal('保存失败：数据冲突', `<p>本次写入由于其他人刚刚修改了同一份数据而失败，<strong>你这次的修改没有被保存</strong>。</p><p class="muted">请刷新页面获取最新数据后，再重新操作一次。</p>`, `<button class="btn secondary" data-cancel>关闭</button><button class="btn" id="conflict-reload">刷新页面</button>`, true), 0);
        setTimeout(() => { const btn = $('#conflict-reload'); if (btn) btn.onclick = () => location.reload(); }, 0);
        return;
      }
      storageFailure = true;
      toast(msg, 'warning');
    }
  }
  function startIdleGuard() {
    let last = Date.now();
    let sleeping = false;
    const idleMs = () => Number(window.__ORDERFLOW_IDLE_MS) || 30 * 60 * 1000;
    const touch = () => { if (!sleeping) last = Date.now(); };
    ['pointerdown', 'keydown', 'wheel', 'touchstart', 'scroll'].forEach(ev => window.addEventListener(ev, touch, { passive: true }));
    document.addEventListener('visibilitychange', () => { if (!document.hidden) { last = Date.now(); } });

    const show = () => {
      if (sleeping) return;
      sleeping = true;
      const el = document.createElement('div');
      el.id = 'idle-overlay';
      el.innerHTML = `<div class="idle-card" role="alertdialog" aria-modal="true" aria-labelledby="idle-title">
        <div class="idle-icon">${icon('clock')}</div>
        <h2 id="idle-title">离开太久了</h2>
        <p>建议刷新系统后再开始工作，这样能看到最新的订单和最新的版本。</p>
        <p class="muted">如果手上有还没保存的内容，也可以先继续操作，稍后再刷新。</p>
        <div class="idle-actions"><button type="button" class="btn secondary" id="idle-resume">继续操作</button><button type="button" class="btn" id="idle-reload">刷新并继续</button></div>
      </div>`;
      document.body.appendChild(el);
      document.body.classList.add('idle-locked');
      const resume = el.querySelector('#idle-resume');
      const btn = el.querySelector('#idle-reload');
      btn.addEventListener('click', () => { btn.disabled = true; resume.disabled = true; btn.textContent = '正在刷新…'; location.reload(); });
      resume.addEventListener('click', () => {
        sleeping = false;
        last = Date.now();
        document.body.classList.remove('idle-locked');
        el.remove();
        toast('已继续操作；数据可能不是最新，稍后记得刷新一次。', 'warning');
      });
      btn.focus();
    };

    const check = () => {
      if (sleeping) return;
      if (Date.now() - last >= idleMs()) show();
    };
    setInterval(check, 15000);
    window.addEventListener('focus', check);
    document.addEventListener('visibilitychange', () => { if (!document.hidden) check(); });
  }
  function toast(msg,type='success') {
    if (type !== 'warning' && Date.now() - (window.__saveFailedAt || 0) < 400) return;
    const el=document.createElement('div');el.className='toast '+type;el.setAttribute('role','status');el.textContent=msg;$('#toast-root').append(el);setTimeout(()=>el.remove(),5500);
  }
  function bindShell() {
    $$('[data-view]').forEach(b=>b.onclick=()=>{view=b.dataset.view;query='';page=1;filter='all';render();});
    $('#backup-btn').onclick=()=>{const cloud=OrderStore.mode==='cloudbase';if(cloud&&!cloudBoot.ok){toast('云端数据没有读取成功，现在导出只是空白工作区，已取消。','warning');return;}OrderExcel.downloadBlob(new Blob([JSON.stringify({...state,backupAt:new Date().toISOString()},null,2)],{type:'application/json'}),`丰涵代发_快照_${stamp()}.json`);toast(cloud?'快照已下载（当前云端工作区的完整拷贝）。':'备份已下载，包含本机商品映射和订单数据。');};
    $('#restore-btn').onclick=()=>{if(OrderStore.mode==='cloudbase'&&!cloudBoot.ok){toast('云端数据没有读取成功，先刷新或重新登录后再恢复。','warning');return;}guardAsync(openRestoreDialog);};
    $('#restore-input').onchange=async e=>{try{const f=e.target.files[0];if(!f)return;if(OrderStore.mode==='cloudbase'&&!cloudBoot.ok)throw Error('云端数据没有读取成功，先刷新或重新登录后再恢复备份。');if(f.size>40*1024*1024)throw Error('备份超过40MB。');const v=JSON.parse(await f.text());validateBackup(v);const cloud=OrderStore.mode==='cloudbase';const tip=cloud?'恢复后会覆盖云端工作区，所有同事看到的数据都会被替换为这份快照。建议先点“备份数据”留一份当前数据。':'恢复后将替换当前浏览器的数据。建议先点击右上角“备份数据”。';confirmDialog('恢复数据备份',tip,async()=>{OrderExcel.downloadBlob(new Blob([JSON.stringify({...state,backupAt:new Date().toISOString()},null,2)],{type:'application/json'}),`丰涵代发_恢复前快照_${stamp()}.json`);state=v;invalidate();await save();render();toast('已恢复备份；恢复前的数据也已自动下载一份。');});}catch(err){toast(err.message,'warning');}e.target.value='';};
    document.addEventListener('keydown',e=>{if(e.key==='Escape')closeModal();if(e.key==='Tab'&&$('#modal-root .modal')){const a=$$('button,input,select,textarea,[tabindex="0"]',$('#modal-root')).filter(x=>!x.disabled);if(!a.length)return;const first=a[0],last=a[a.length-1];if(e.shiftKey&&document.activeElement===first){last.focus();e.preventDefault();}else if(!e.shiftKey&&document.activeElement===last){first.focus();e.preventDefault();}}});
  }
  function validateBackup(v){
    if(!Array.isArray(v.customers))v.customers=[];
    if(!Array.isArray(v.recharges))v.recharges=[];
    if(v.version!==1||!Array.isArray(v.suppliers)||!Array.isArray(v.products)||!Array.isArray(v.orders)||!Array.isArray(v.batches)||!v.profiles||typeof v.profiles!=='object')throw Error('这不是有效的序单数据备份。');
    if(v.orders.length>30000||v.products.length>30000)throw Error('备份记录过多（最多30,000行）。');
    const ids=a=>a.every(x=>x&&typeof x.id==='string')&&new Set(a.map(x=>x.id)).size===a.length;
    if(!ids(v.suppliers)||!ids(v.products)||!ids(v.orders)||!ids(v.batches)||v.products.some(p=>!v.suppliers.some(s=>s.id===p.supplierId)||!Array.isArray(p.aliases))||v.suppliers.some(s=>s.template&&(!Array.isArray(s.template.columns)||s.template.columns.length>100)))throw Error('备份记录结构或关联关系不完整。');
    v.history=Array.isArray(v.history)?v.history:[];
    if(v.activeBatchIds!==undefined&&(!Array.isArray(v.activeBatchIds)||v.activeBatchIds.some(id=>typeof id!=='string'||!v.batches.some(b=>b.id===id))))throw Error('备份中的本次处理批次无效。');
    migrateScope(v);
  }
  function openModal(title,body,footer='',wide=false) {
    modalReturn=document.activeElement;
    $('#modal-root').innerHTML=`<div class="modal-backdrop"><section class="modal ${wide?'wide':''}" role="dialog" aria-modal="true" aria-labelledby="dialog-title"><div class="modal-header"><h2 id="dialog-title">${esc(title)}</h2><button class="icon-btn" data-close aria-label="关闭对话框">×</button></div><div class="modal-body">${body}</div>${footer?`<div class="modal-footer">${footer}</div>`:''}</section></div>`;
    $('[data-close]').onclick=closeModal;
    $$('.modal [data-cancel]').forEach(b=>b.onclick=closeModal);
    setTimeout(()=>$('input:not([type=hidden]),select,textarea,button',$('#modal-root .modal'))?.focus(),0);
  }
  function closeModal(){$('#modal-root').innerHTML='';modalReturn?.focus?.();if(window.__reopenManager){const f=window.__reopenManager;window.__reopenManager=null;setTimeout(f,0);}}
  function confirmDialog(title,text,action){openModal(title,`<p>${esc(text)}</p>`,`<button class="btn secondary" data-cancel>取消</button><button class="btn ${/删除|清空/.test(title)?'danger':''}" id="confirm-action">${/删除/.test(title)?'确认删除':'确认'}</button>`);$('#confirm-action').onclick=async()=>{closeModal();await action();};}
  function field(label,name,value='',options={}){return `<label class="field ${options.full?'full':''}"><span>${esc(label)}${options.required?' <i class="req" aria-hidden="true">*</i>':''}</span>${options.textarea?`<textarea name="${name}" rows="${options.rows||3}" ${options.required?'required':''}>${esc(value)}</textarea>`:`<input name="${name}" value="${esc(value)}" ${options.required?'required':''} ${options.type?`type="${options.type}"`:''} ${options.placeholder?`placeholder="${esc(options.placeholder)}"`:''}>`}${options.hint?`<small>${esc(options.hint)}</small>`:''}</label>`;}
  function selectField(label,name,options,value='',full=false){return `<label class="field ${full?'full':''}"><span>${esc(label)}</span><select name="${name}">${options.map(([v,l])=>`<option value="${esc(v)}" ${String(v)===String(value)?'selected':''}>${esc(l)}</option>`).join('')}</select></label>`;}
    function normCode(v){return String(v==null?'':v).replace(/\D/g,'');}
  function isBarcodeLike(v){const d=normCode(v);return d.length>=8&&d.length<=14;}
  function bigrams(s){const out=[];for(let i=0;i<s.length-1;i++)out.push(s.slice(i,i+2));return out;}
  function diceSim(a,b){if(!a||!b)return 0;if(a===b)return 1;const A=bigrams(a),B=bigrams(b);if(!A.length||!B.length)return 0;const m=new Map();for(const g of A)m.set(g,(m.get(g)||0)+1);let inter=0;for(const g of B){const c=m.get(g)||0;if(c){inter++;m.set(g,c-1);}}return (2*inter)/(A.length+B.length);}
  function stripSpecText(v) {
    return String(v == null ? '' : v).toLowerCase().replace(/[\s,，、;；/\\|·\-—_（）()【】\[\]]+/g, '');
  }
  function splitNameSpec(name) {
    const raw = String(name == null ? '' : name).trim();
    if (!raw) return { name: '', spec: '' };
    const m = raw.match(/(?:商品规格|规格)\s*[:：]\s*(.+)$/);
    if (m) return { name: raw.slice(0, m.index).trim() || raw, spec: m[1].trim() };
    return { name: raw, spec: '' };
  }
  function specKey(v) {
    const t = String(v == null ? '' : v).toLowerCase().replace(/[\s,，、;；/\\|·\-—_（）()【】\[\]]+/g, ' ').trim();
    if (!t) return '';
    return t.split(' ').filter(Boolean).sort().join('|');
  }
  // 会改变商品身份的「系列词」：商品名里有、订单名里没有（或反之）就不自动匹配，
  // 避免「儿童蛋」被判给不带儿童的同规格商品。
  const NAME_TOKENS = ['儿童', '婴儿', '宝宝', '孕妇', '老年', '减胆固醇', '低胆固醇'];
  function nameTokens(text) {
    const t = String(text == null ? '' : text).toLowerCase();
    return NAME_TOKENS.filter(k => t.includes(k));
  }
  function tokenConflict(product, rowName) {
    const pt = nameTokens(product && product.name);
    const rt = nameTokens(rowName);
    const missing = pt.filter(k => rt.indexOf(k) < 0);
    const extra = rt.filter(k => pt.indexOf(k) < 0);
    return { missing, extra, bad: missing.length > 0 || extra.length > 0 };
  }
  // 名称很像、规格相同、但系列词不同的商品：手工核对时要重点看这一组。
  function confusableSiblings(product) {
    if (!product) return [];
    const key = specKey(product.spec), mine = nameTokens(product.name).join('|');
    return state.products.filter(x => x && x.id !== product.id
      && specKey(x.spec) === key
      && nameTokens(x.name).join('|') !== mine
      && diceSim(norm(x.name), norm(product.name)) >= 0.55);
  }
  function matchProducts(row){
    const bc=normCode(row.barcode)||(isBarcodeLike(row.sourceSku)?normCode(row.sourceSku):'');
    if(bc){const hits=state.products.filter(p=>normCode(p.barcode)===bc);if(hits.length===1)return{product:hits[0],via:'barcode'};if(hits.length>1)return{candidates:hits,via:'barcode'};}
    const code=norm(row.sourceSku);
    const aliasHits=state.products.filter(p=>p.aliases.some(a=>{
      if(a.customer&&norm(a.customer)!==norm(row.customer))return false;
      if(a.spec&&specKey(a.spec)!==specKey(row.sourceSpec))return false;
      if(a.code&&code&&norm(a.code)===code)return true;
      if(!a.name)return false;
      const na=stripSpecText(a.name),np=stripSpecText(row.productName),ns=stripSpecText(row.sourceSpec),as=stripSpecText(a.spec);
      if(!np)return false;
      return na===np||(ns&&na===np+ns)||(as&&na===np+as);
    }));
    if(aliasHits.length===1)return{product:aliasHits[0],via:'alias'};
    if(aliasHits.length>1)return{candidates:aliasHits,via:'alias'};
    const rowName=norm(row.productName),rowSpec=norm(row.sourceSpec);
    if(!rowName)return{};
    const scored=[];
    for(const p of state.products){
      const pName=norm(p.name);
      if(!pName)continue;
      if(specKey(row.sourceSpec)!==specKey(p.spec))continue;
      // 系列词不一致（订单写「儿童」而商品不是，或反过来）直接不参与自动匹配。
      if(tokenConflict(p,row.productName).bad)continue;
      let score=0;
      if(pName===rowName)score=100;
      else if(pName.includes(rowName)||rowName.includes(pName))score=85;
      else{const d=diceSim(pName,rowName);if(d>=0.55)score=Math.round(40+d*40);}
      if(score>0)scored.push({p,score});
    }
    if(!scored.length)return{};
    scored.sort((a,b)=>b.score-a.score);
    const top=scored[0].score;
    // 分差很小就不再“猜一个”，交给人工确认。
    const near=scored.filter(x=>top-x.score<=6).map(x=>x.p);
    return near.length>1?{candidates:near,via:'name'}:{product:scored[0].p,via:'name'};
  }
  function findProducts(row){
    const m=matchProducts(row);
    return m.product?[m.product]:(m.candidates||[]);
  }
  function suggestion(row){
    const c=OrderSeed.candidates.find(c=>norm(c.name)===norm(row.productName)&&(!c.sourceSku||norm(c.sourceSku)===norm(row.sourceSku)));
    if(c&&pById(c.productId))return pById(c.productId);
    return null;
  }
  function status(row) {
    if(row.excluded)return {key:'excluded',label:'已排除',type:'neutral',issues:[]};
    if(row.duplicateOf)return {key:'duplicate',label:'重复 / 修订待确认',type:'warning',issues:['与已有订单明细重复，请选择保留版本']};
    const issues=[];
    if(!row.productName)issues.push('缺少商品名称');
    if(!Number.isFinite(Number(row.quantity))||Number(row.quantity)<=0)issues.push('数量必须大于0');
    if(!row.recipient)issues.push('缺少收货人');
    if(!row.phone)issues.push('缺少电话');
    if(!row.address)issues.push('缺少收货地址');
    let products=row.productId&&row.manual?[pById(row.productId)].filter(Boolean):findProducts(row);
    if(products.length>1)issues.push('多个商品匹配，请人工选择');
    if(!products.length)issues.push(row.productId?'映射商品已失效':'尚未关联商品与供应商');
    const product=products.length===1?products[0]:null;
    if(product&&!sById(product.supplierId))issues.push('供应商已失效');
    if(product&&!String(product.supplierSku||'').trim())issues.push('缺少供应商商品编码');
    // 名称里的「N 枚」和商品规格不一致时拦一下：多半是拿错了包装规格。
    const nameCount=(String(row.productName||'').match(/(\d+)\s*枚/)||[])[1];
    const specCount=(String(product&&product.spec||'').match(/(\d+)\s*枚/)||[])[1];
    if(product&&nameCount&&specCount&&nameCount!==specCount)issues.push(`名称里是 ${nameCount} 枚，商品规格是 ${specCount} 枚，请核对`);
    if(issues.length)return {key:product?'invalid':'unmatched',label:product?'字段待完善':products.length>1?'映射冲突':'待确认映射',type:'warning',issues,product};
    return {key:'ready',label:'匹配完成',type:'success',issues:[],product};
  }
  const summary=()=>activeRows().reduce((a,r)=>{const s=status(r);a[s.key]=(a[s.key]||0)+1;a.total++;if(s.key!=='excluded')a.quantity+=Number(r.quantity)||0;return a;},{total:0,ready:0,unmatched:0,invalid:0,duplicate:0,excluded:0,quantity:0});
  function badge(s){return `<span class="pill ${s.type}" title="${esc(s.issues?.join('；')||'')}">${s.type==='success'?icon('check'):''}${esc(s.label)}</span>`;}
    function stats(){const s=summary();return `<div class="stats-grid">${[['file','已采集订单',s.total,`本次 ${state.activeBatchIds.length} 个批次 · 历史 ${state.batches.length} 个`,'blue'],['check','匹配完成',s.ready,s.total?`${Math.round(s.ready/s.total*100)}% 的明细已就绪`:'导入订单后自动检查','green'],['clock','待处理',s.unmatched+s.invalid+s.duplicate,'映射与字段异常','amber'],['box','供应商库',state.products.length,`${state.suppliers.length} 家供应商`,'purple']].map(([ic,l,v,n,c])=>`<article class="stat-card"><div class="stat-icon ${c}">${icon(ic)}</div><div><div class="stat-label">${l}</div><div class="stat-value">${v}<span>条</span></div><div class="stat-note">${n}</div></div></article>`).join('')}</div>`;}
  // 只在“云端读取失败”时给出阻断提示；不再主动弹“把本机数据导入云端”，
  // 迁移改为「恢复数据」里的显式操作，避免把错误的本地数据盖到线上。
  function cloudStatusBanner() {
    if (OrderStore.mode !== 'cloudbase') return '';
    if (cloudBoot.ok) return '';
    return `<div class="alert warning cloud-not-ready">${icon('shield')}<span><strong>云端数据没有读取成功</strong>（${esc(cloudBoot.error || '未知原因')}）。当前显示的是空白工作区，请不要录入或导入数据，以免覆盖线上数据；先刷新页面或重新登录。</span><button class="btn secondary small" id="cloud-retry">重新读取</button></div>`;
  }
  function render(){
    const titles={suppliers:['供应商库','维护供应商、标准商品与客户商品别名'],import:['订单采集与匹配','把不同客户的订单，整理成可交付的数据'],export:['供应商格式','一家供应商一套格式，匹配后直接导出'],customers:['客户库','维护给我们下订单的客户'],shipment:['运单回填','把快递单号表的订单号补上'],recon:['对账','按客户汇总订单、商品与金额']};
    $('#page-title').textContent=titles[view][0];$('#page-subtitle').textContent=titles[view][1];
    $$('[data-view]').forEach(b=>{b.classList.toggle('active',b.dataset.view===view);b.setAttribute('aria-current',b.dataset.view===view?'page':'false');});
    const localBanner = cloudStatusBanner();
    $('#content').innerHTML=localBanner+((view==='import'||view==='export')?renderImport():view==='suppliers'?renderLibrary():view==='customers'?renderCustomers():view==='shipment'?renderShipment():renderRecon());
    const cloudRetry = $('#cloud-retry'); if (cloudRetry) cloudRetry.onclick = () => location.reload();
    $$('[data-go]').forEach(b=>b.onclick=()=>{view=b.dataset.go;query='';page=1;render();});
    bindView();
    if (view === 'recon') maybeShowBalanceNotice();
  }
  function bindExportControls(refresh) {
    $$('[data-export-group]').forEach(b => b.onclick = () => { selectedExport = b.dataset.exportGroup; refresh(); });
    $('#export-current')?.addEventListener('click', () => guardAsync(() => exportOne(exportGroups().find(g => g.supplier.id === selectedExport))));
    $('#format-manager-2')?.addEventListener('click', openFormatManager);
    $('#export-from')?.addEventListener('change', e => { exportFrom = e.target.value; exportPreset = 'custom'; refresh(); });
    $('#export-to')?.addEventListener('change', e => { exportTo = e.target.value; exportPreset = 'custom'; refresh(); });
    $('#export-preset')?.addEventListener('change', e => { applyExportPreset(e.target.value); refresh(); });
  }
  function openExportModal() {
    const draw = () => {
      openModal('按供应商导出', renderFormatSection({ compact: true }), `<button class="btn secondary" id="modal-manage-format">供应商格式管理</button><button class="btn secondary" id="modal-batch-export">批量导出 ZIP</button><button class="btn" data-cancel>关闭</button>`, true);
      const body = $('#modal-root .modal-body');
      if (body) {
        const bar = document.createElement('div');
        bar.innerHTML = exportDateBar();
        body.insertBefore(bar.firstElementChild, body.firstElementChild);
      }
      bindExportControls(draw);
      $('#modal-batch-export')?.addEventListener('click', () => guardAsync(exportAll));
      $('#modal-manage-format')?.addEventListener('click', () => { openFormatManager(); });
    };
    draw();
  }
  const ROLE_OPTIONS = [['admin', '管理员'], ['clerk', '客服'], ['warehouse', '仓库'], ['finance', '财务']];
  // 本机单机版数据的规模，只用于展示；读不到就返回 null，不当成“空数据”。
  async function readLocalMigrateInfo() {
    try {
      const local = await OrderStore.readLocal();
      const st = local && local.state;
      if (!st) return null;
      const orders = Array.isArray(st.orders) ? st.orders.length : 0;
      if (!orders) return null;
      return {
        orders,
        batches: Array.isArray(st.batches) ? st.batches.length : 0,
        customers: Array.isArray(st.customers) ? st.customers.length : 0,
        suppliers: Array.isArray(st.suppliers) ? st.suppliers.length : 0,
        products: Array.isArray(st.products) ? st.products.length : 0
      };
    } catch (_) { return null; }
  }
  async function migrateLocalModal() {
    const info = localMigrateInfo || await readLocalMigrateInfo();
    if (!info) { toast('这台电脑上没有可迁移的单机版数据。', 'warning'); return; }
    openModal('从本机数据迁移（覆盖云端）', `
      <div class="alert warning">${icon('shield')}<span><strong>这一步会用本机浏览器里的数据整份替换云端工作区</strong>，不会合并、也不会保留云端现有内容。只要有一点点不确定，就先不要继续。</span></div>
      <div class="stats-grid compact">${[['订单明细', info.orders, '条'], ['批次', info.batches, '个'], ['客户', info.customers, '个'], ['供应商', info.suppliers, '家'], ['商品', info.products, '个']].map(([l, v, u]) => `<article class="stat-card"><div class="stat-label">${l}</div><div class="stat-value">${v}<span>${u}</span></div></article>`).join('')}</div>
      <p class="muted">如果这份本机数据是旧测试数据、或者同事已经在云端录入了正式数据，请点「取消」，改用「备份数据 / 恢复备份」按需处理。</p>
      <label class="checkbox-row"><input type="checkbox" id="migrate-confirm"><span>我确认这份本机数据是正确的最新数据，并同意覆盖云端工作区</span></label>
    `, `<button class="btn secondary" data-cancel>取消</button><button class="btn danger" id="migrate-run" disabled>覆盖云端并迁移</button>`, true);
    const cb = $('#migrate-confirm'), run = $('#migrate-run');
    if (cb && run) cb.onchange = () => { run.disabled = !cb.checked; };
    if (run) run.onclick = () => guardAsync(async () => {
      run.disabled = true; run.textContent = '迁移中…';
      // 写之前再确认一次云端仍然是空的：期间有人录入过就立刻停手。
      let fresh = null;
      try { fresh = await OrderStore.load(); } catch (e) { closeModal(); toast('读不到云端数据，已取消迁移：' + ((e && e.message) || '请刷新后重试。'), 'warning'); return; }
      const remote = fresh && fresh.state;
      const remoteBusy = !remote ? false : ['orders', 'batches', 'customers'].some(k => Array.isArray(remote[k]) && remote[k].length);
      if (remoteBusy) { closeModal(); toast('云端工作区已经有数据，已停止迁移，避免覆盖正式数据。', 'warning'); return; }
      const local = await OrderStore.readLocal();
      if (!local || !local.state) { closeModal(); toast('读取本机数据失败，已取消迁移。', 'warning'); return; }
      state = local.state;
      try { migrateScope(state); } catch (e) { console.warn('[OrderFlow] 迁移数据补全失败', e); }
      window.__localImportDone = true;
      try { await OrderStore.save(copy(state)); }
      catch (e) { closeModal(); toast('写入云端失败：' + ((e && e.message) || '请刷新后重试。'), 'warning'); return; }
      closeModal(); render();
      toast(`已把本机数据写入云端（${(state.orders || []).length} 条订单）。`);
    });
  }
  async function openRestoreDialog() {
    let snaps = [];
    try { snaps = OrderStore.snapshots ? await OrderStore.snapshots() : []; } catch (e) { snaps = []; }
    const rows = snaps.slice(0, 12).map(x => `<tr><td class="mono">${esc(new Date(x.key).toLocaleString('zh-CN'))}</td><td class="numeric">${x.orders}</td><td class="numeric">${x.batches}</td><td><button type="button" class="text-link" data-snap="${esc(x.key)}">恢复</button></td></tr>`).join('');
    openModal('恢复数据', `
      <p class="muted">优先从本机自动快照恢复（每次保存都会留一份，最多 30 份）；没有合适的快照再选择导出的 JSON 文件。</p>
      ${rows ? `<div class="table-wrap"><table class="data-table"><thead><tr><th>保存时间</th><th>订单</th><th>批次</th><th>操作</th></tr></thead><tbody>${rows}</tbody></table></div>` : '<div class="alert info">本机还没有自动快照。</div>'}
    `, `<button class="btn secondary" data-cancel>关闭</button><button class="btn secondary" id="restore-from-file">选择备份文件…</button>`, true);
    $('#restore-from-file').onclick = () => $('#restore-input').click();
    if (OrderStore.mode === 'cloudbase') {
      const box = document.createElement('div');
      box.className = 'alert warning';
      box.style.marginTop = '14px';
      box.innerHTML = `<div>${icon('shield')}<span><strong>从本机单机版数据迁移</strong><small>用本机数据整份覆盖云端工作区，只在确实要把旧电脑的数据搬到云端时使用。</small></span></div>`
        + (localMigrateInfo ? `<button type="button" class="btn danger small" id="migrate-local">查看并迁移（本机 ${localMigrateInfo.orders} 条订单）</button>` : '<small class="muted">这台电脑上没有可用的单机版数据。</small>');
      const body = $('#modal-root .modal-body');
      if (body) body.append(box);
      const mBtn = box.querySelector('#migrate-local');
      if (mBtn) mBtn.onclick = () => migrateLocalModal();
    }
    $('[data-snap]').forEach(b => b.onclick = async () => {
      const snap = await OrderStore.restoreSnapshot(b.dataset.snap);
      if (!snap) { toast('快照读取失败。', 'warning'); return; }
      confirmDialog('用这个快照恢复', `将用 ${new Date(b.dataset.snap).toLocaleString('zh-CN')} 的快照覆盖当前数据（${snap.orders ? snap.orders.length : 0} 条订单）。`, async () => {
        OrderExcel.downloadBlob(new Blob([JSON.stringify({ ...state, backupAt: new Date().toISOString() }, null, 2)], { type: 'application/json' }), `丰涵代发_恢复前快照_${stamp()}.json`);
        state = snap; invalidate(); await save(); render(); closeModal();
        toast('已从本机快照恢复。');
      });
    });
  }

  async function membersModal() {
    if (!window.OrderAuth || !window.OrderAuth.app) { toast('云端模式才能管理成员。', 'warning'); return; }
    const db = window.OrderAuth.app.rdb();
    let rows = [];
    try {
      const r = await db.from('app_users').select('*');
      if (r.error) throw new Error(r.error.message);
      rows = Array.isArray(r.data) ? r.data : [];
    } catch (e) { toast('读取成员失败：' + (e && e.message ? e.message : e), 'warning'); return; }
    const me = (window.OrderAuth.user || {}).uid || '';
    const hasMe = rows.some(r => r.uid === me);
    const body = `<p class="muted">角色只影响界面显示与之后的权限控制；账号本身要在云开发控制台的「身份认证 → 用户管理」里创建，创建后在这里分配角色。</p>
      ${!hasMe ? `<div class="alert info">${icon('user')}<span>当前登录账号（uid <code>${esc(me)}</code>）还没有成员记录。</span><button class="btn secondary small" id="add-me">用我的账号建一条</button></div>` : ''}
      <div class="table-wrap"><table class="data-table"><thead><tr><th>姓名</th><th>手机号</th><th>uid</th><th>角色</th></tr></thead><tbody>
      ${rows.map(r => `<tr><td>${esc(r.name || '—')}</td><td class="mono">${esc(r.phone || '—')}</td><td class="mono">${esc(r.uid)}</td><td><select data-role-uid="${esc(r.uid)}">${ROLE_OPTIONS.map(([v, l]) => `<option value="${v}" ${r.role === v ? 'selected' : ''}>${l}</option>`).join('')}</select></td></tr>`).join('') || '<tr><td colspan="4" class="empty-cell">还没有成员记录</td></tr>'}
      </tbody></table></div>`;
    openModal('成员与角色', body, `<button class="btn secondary" data-cancel>关闭</button><button class="btn" id="save-members">保存角色</button>`, true);
    $('#add-me')?.addEventListener('click', async () => {
      const u = window.OrderAuth.user || {};
      const { error } = await db.from('app_users').upsert({ uid: me, name: u.username || u.phone || '我', phone: u.phone || '', role: 'admin' });
      if (error) { toast('创建失败：' + error.message, 'warning'); return; }
      toast('已用当前账号创建成员记录，角色设为管理员。');
      membersModal();
    });
    $('#save-members').onclick = async () => {
      const picks = [...document.querySelectorAll('[data-role-uid]')].map(sel => ({ uid: sel.dataset.roleUid, role: sel.value }));
      let done = 0;
      for (const p of picks) {
        const row = rows.find(r => r.uid === p.uid) || {};
        const { error } = await db.from('app_users').upsert({ uid: p.uid, name: row.name || '', phone: row.phone || '', role: p.role });
        if (!error) done++;
      }
      toast(`已保存 ${done} 个成员的角色。`);
      closeModal();
    };
  }
  function openFormatManager() {
    window.__reopenManager = null;
    const rows = state.suppliers.map(s => {
      const b = builtinTemplateFor(s.name);
      const need = !!b && s.template?.name !== b.name;
      return `<div class="sf-row"><span class="sf-name"><strong>${esc(s.name)}</strong><small>${esc(effectiveTemplateName(s))}</small></span><span class="template-actions">${need ? `<button class="btn ghost small" data-apply-preset="${esc(s.id)}">套用${esc(b.name)}</button>` : ''}<button class="btn secondary small" data-manage-template="${esc(s.id)}">设置格式</button></span></div>`;
    }).join('') || '<p class="muted">还没有供应商，先到供应商库新增。</p>';
    openModal('供应商格式管理', `<p class="muted">每家供应商一套导出格式；未配置时使用同名预设或默认格式。设好后再回页面下方「按供应商导出」。</p><div class="sf-list">${rows}</div>`, '<button class="btn" data-cancel>关闭</button>');
    $$('[data-manage-template]').forEach(btn => btn.onclick = () => {
      window.__reopenManager = openFormatManager;
      templateModal(btn.dataset.manageTemplate);
    });
    $$('[data-apply-preset]').forEach(btn => btn.onclick = async () => {
      const sup = sById(btn.dataset.applyPreset);
      const tpl = builtinTemplateFor(sup.name);
      if (!tpl) return;
      sup.template = copy(tpl);
      await save();
      openFormatManager();
      render();
      toast(`已套用「${tpl.name}」预设格式。`);
    });
  }
  function renderImport(){const s=summary();return `<div class="page-intro"><div><div class="eyebrow">DAILY ORDER WORKSPACE</div><h1>今天的订单，从这里开始</h1><p>批量导入客户表格，确认商品映射，再按供应商格式导出。</p></div><div class="intro-actions"><button class="btn secondary" id="format-manager">供应商格式管理</button><button class="btn" id="open-export">按供应商导出 ${icon('arrow')}</button></div></div>${stats()}
      <div class="workspace-grid"><section class="card"><div class="card-header"><div><h2>${icon('upload')} 导入客户订单</h2><p class="muted">支持 .xlsx / CSV，自动识别表头 · 来源客户需先在客户库登记 <button type="button" class="text-link" data-go="customers">去客户库新增 →</button></p></div><span class="pill neutral">批量</span></div><div class="card-body"><div class="dropzone" id="dropzone" tabindex="0" role="button" aria-label="选择或拖入客户订单文件"><div class="upload-icon">${icon('upload')}</div><div class="dz-text"><h3>拖入订单表格，或 <span class="text-link">选择文件</span></h3><p>支持 .xlsx / UTF-8 CSV，单文件不超过 15 MB · 自动识别表头</p></div></div><input id="order-files" type="file" accept=".xlsx,.xls,.csv" multiple hidden></div></section>
      
      <section class="card order-panel"><div class="card-header"><div><h2>订单明细 <span class="count">${s.total}</span></h2><p class="muted">本次 ${state.activeBatchIds.length} 个批次 · ${s.total?`共 ${s.quantity} 件，${s.excluded} 条已排除。未处理明细会阻止生成。`:'导入后可逐行核对匹配结果和来源。'}</p></div>${state.orders.length?`<button class="btn ghost small" id="export-unified">导出统一订单</button><button class="btn ghost small danger-ghost" id="clear-orders">清空订单</button>`:''}${state.batches.length?'<button class="btn ghost small" id="batches-btn">选择本次批次 / 历史</button>':''}</div><div class="toolbar"><div class="tabs">${[['all','全部',s.total],['ready','已匹配',s.ready],['pending','待处理',s.unmatched+s.invalid+s.duplicate],['excluded','已排除',s.excluded]].map(([k,t,n])=>`<button class="tab ${filter===k?'active':''}" data-filter="${k}">${t}<span>${n}</span></button>`).join('')}</div><label class="date-filter"><span>日期</span><select id="date-filter"><option value="all">全部（${s.total}）</option>${DATE_RANGES.map(([k,label])=>`<option value="${k}" ${dateFilter===k?'selected':''}>${label} ${rangeText(k)}（${activeRows().filter(r=>inDateFilter(orderImportDate(r),k)||inDateFilter(orderSheetDate(r),k)).length}）</option>`).join('')}<option value="----" disabled>──────</option>${orderDateOptions().map(([d,n])=>`<option value="${esc(d)}" ${dateFilter===d?'selected':''}>${esc(d)}（${n}）</option>`).join('')}</select></label><label class="search-wrap">${icon('search')}<input class="search-input" id="order-search" value="${esc(query)}" placeholder="搜索订单号、商品或客户" aria-label="搜索订单"></label></div><div id="orders-table">${orderTable()}</div></section>
      <p class="page-footnote">${icon('link')} 商品别名确认后可复用；不使用订单明细 ID 作为商品编码。</p>`;}
  function orderImportDate(r){const b=r.batchId?state.batches.find(x=>x.id===r.batchId):null;if(!b||!b.createdAt)return '未知导入日期';const t=new Date(b.createdAt);return isNaN(t.getTime())?'未知导入日期':dateKey(t);}
  function orderSheetDate(r) {
    const raw = String(r && r.date != null ? r.date : '').trim();
    if (!raw) return '';
    const m = raw.match(/(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
    if (m) return m[1] + '-' + String(m[2]).padStart(2, '0') + '-' + String(m[3]).padStart(2, '0');
    const t = new Date(raw);
    return isNaN(t.getTime()) ? '' : dateKey(t);
  }
  function dateKey(d){return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');}
  function dateRange(key){const now=new Date();const t=dateKey(now);if(key==='yesterday'){const y=new Date(now);y.setDate(now.getDate()-1);const k=dateKey(y);return [k,k];}const day=(now.getDay()+6)%7;const monday=new Date(now);monday.setDate(now.getDate()-day);const sunday=new Date(monday);sunday.setDate(monday.getDate()+6);const lastMon=new Date(monday);lastMon.setDate(monday.getDate()-7);const lastSun=new Date(monday);lastSun.setDate(monday.getDate()-1);const monthStart=new Date(now.getFullYear(),now.getMonth(),1);const prevStart=new Date(now.getFullYear(),now.getMonth()-1,1);const prevEnd=new Date(now.getFullYear(),now.getMonth(),0);if(key==='today')return [t,t];if(key==='thisWeek')return [dateKey(monday),t];if(key==='lastWeek')return [dateKey(lastMon),dateKey(lastSun)];if(key==='thisMonth')return [dateKey(monthStart),t];if(key==='lastMonth')return [dateKey(prevStart),dateKey(prevEnd)];return null;}
  const DATE_RANGES=[['today','今天'],['yesterday','昨天'],['thisWeek','本周'],['lastWeek','上周'],['thisMonth','本月'],['lastMonth','上月']];
  function labelRange(key){const now=new Date();const day=(now.getDay()+6)%7;const mon=new Date(now);mon.setDate(now.getDate()-day);const sun=new Date(mon);sun.setDate(mon.getDate()+6);const lm=new Date(mon);lm.setDate(mon.getDate()-7);const ls=new Date(mon);ls.setDate(mon.getDate()-1);if(key==='thisWeek')return[dateKey(mon),dateKey(sun)];if(key==='lastWeek')return[dateKey(lm),dateKey(ls)];return dateRange(key);}
  function rangeText(key){const r=labelRange(key);if(!r)return '';if(key==='thisMonth'||key==='lastMonth')return r[0].slice(0,7);return r[0]===r[1]?r[0]:r[0].slice(5)+'~'+r[1].slice(5);}
  function inDateFilter(d,key){if(!key||key==='all')return true;const r=dateRange(key);if(r)return d>=r[0]&&d<=r[1];return d===key;}
  function orderDateOptions(){const m=new Map();for(const r of activeRows()){for(const d of new Set([orderImportDate(r),orderSheetDate(r)])){if(!d)continue;m.set(d,(m.get(d)||0)+1);}}return [...m.entries()].sort((a,b)=>a[0]<b[0]?1:-1);}
  function visibleOrders(){return activeRows().filter(r=>{const s=status(r);return (filter==='all'||filter==='pending'&&!['ready','excluded'].includes(s.key)||filter===s.key)&&(!dateFilter||dateFilter==='all'||inDateFilter(orderImportDate(r),dateFilter)||inDateFilter(orderSheetDate(r),dateFilter))&&(!query||norm([r.orderNo,r.customer,r.productName,r.recipient].join(' ')).includes(norm(query)));});}
  function shortText(v, n) {
    const t = String(v == null ? '' : v).trim();
    if (!t) return '';
    return t.length > n ? t.slice(0, n) + '…' : t;
  }
  function exportBlockReason(r) {
    const stt = status(r);
    if (stt.key !== 'ready' || !stt.product) return '';
    const sup = sById(stt.product.supplierId);
    if (!sup) return '供应商已失效';
    const tpl = effectiveTemplate(sup);
    if (!tpl || !(tpl.columns || []).length) return '该供应商还没有设置导单格式';
    const issues = exportIssues({ supplier: sup, rows: [exportRow(r, stt.product)] });
    return issues.length ? issues[0] : '';
  }
  function exportBadge(r) {
    const t = r.exportedAt ? new Date(r.exportedAt) : null;
    if (!t || isNaN(t.getTime())) {
      const reason = exportBlockReason(r);
      if (reason) return `<span class="pill warning" title="${esc(reason)}">待导出</span><small class="export-time">${esc(String(reason).slice(0, 14))}</small>`;
      return '<span class="pill neutral">未导出</span>';
    }
    const p = n => String(n).padStart(2, '0');
    return `<span class="pill success">已导出</span><small class="export-time">${p(t.getMonth() + 1)}-${p(t.getDate())} ${p(t.getHours())}:${p(t.getMinutes())}</small>`;
  }
  function hiddenBatches() {
    const ids = new Set(state.activeBatchIds || []);
    return (state.batches || []).filter(b => !ids.has(b.id)).map(b => ({ b, n: state.orders.filter(o => o.batchId === b.id && !o.excluded).length })).filter(x => x.n > 0);
  }
  function orderTable() {
    const rows = visibleOrders();
    const pages = Math.max(1, Math.ceil(rows.length / 30));
    if (page > pages) page = pages;
    const slice = rows.slice((page - 1) * 30, page * 30);
    const offset = (page - 1) * 30;
    const cell = v => v === '' || v == null ? '<span class="muted">—</span>' : esc(v);
    return slice.length ? `${(() => { const hb=hiddenBatches(); if(!hb.length) return ''; const n=hb.reduce((a,x)=>a+x.n,0); return `<div class="alert info batch-hint">${icon('file')}<span>还有 <strong>${hb.length}</strong> 个历史批次（<strong>${n}</strong> 条订单）不在本次范围里，所以看不到。</span><button type="button" class="btn secondary small" id="load-all-batches">全部显示</button></div>`; })()}<div class="table-wrap"><table class="data-table"><thead><tr><th>序号</th><th>供应商名称</th><th>订单号</th><th>订单商品名称</th><th>商品名称</th><th>69码</th><th>数量</th><th>收件人</th><th>电话</th><th>详细地址</th><th>物流公司</th><th>快递单号</th><th>导出</th><th>状态</th><th class="sticky-action">操作</th></tr></thead><tbody>${slice.map((r, i) => {
      const s = status(r), p = s.product, c = suggestion(r);
      const supplier = p ? (sById(p.supplierId)?.name || '') : '';
      return `<tr class="${s.key === 'excluded' ? 'row-excluded' : ''}"><td class="numeric">${offset + i + 1}</td><td>${cell(supplier)}</td><td class="mono">${cell(r.orderNo)}<small>${esc(r.customer)} · ${esc(r.sourceSheet)} 第 ${r.sourceRow} 行</small></td><td class="product-cell"><span class="name-wrap">${esc(r.productName || '未填写')}</span><small>${esc(r.sourceSpec || r.sourceSku || '')}</small></td><td class="product-cell">${p ? `<span class="name-wrap">${esc(p.name)}</span><small>${esc(p.spec || '')}${p.supplierSku ? ' · ' + esc(p.supplierSku) : ''}</small>` : `<span class="muted">未匹配</span>${c ? `<small class="name-wrap">建议：${esc(c.name)}</small>` : ''}`}</td><td class="mono">${cell(p ? p.barcode : '')}</td><td class="numeric">${esc(r.quantity)}</td><td>${cell(r.recipient)}</td><td class="mono">${cell(r.phone)}</td><td><span class="addr" title="${esc(r.address || '')}">${cell(shortText(r.address, 12))}</span></td><td>${cell(r.carrier)}</td><td class="mono">${cell(r.trackingNo)}</td><td>${exportBadge(r)}</td><td>${badge(s)}</td><td class="sticky-action"><button class="text-link" data-edit-order="${esc(r.id)}">${s.key === 'ready' ? '查看 / 编辑' : '处理'}</button> <button class="text-link danger" data-del-order="${esc(r.id)}">删除</button></td></tr>`;
    }).join('')}</tbody></table></div>${pagination(rows.length)}` : `<div class="empty-state">${icon('file')}<h3>${activeRows().length ? (dateFilter==='all' ? '没有符合条件的明细' : '该日期没有上传订单') : '本次还没有订单'}</h3><p>${activeRows().length ? (dateFilter==='all' ? '尝试调整筛选条件或搜索内容。' : '日期筛选只按上传当天匹配，切换到「全部」或其他日期查看。') : '导入新订单，或在“选择本次批次 / 历史”中勾选历史批次。'}</p></div>`;
  }
  async function exportUnifiedOrders() {
    if (!(await confirmExportIssues())) return;
    const rows = activeRows().filter(r => !r.excluded);
    if (!rows.length) { toast('本次没有可导出的订单。', 'warning'); return; }
    const headers = ['序号', '供应商名称', '订单号', '商品名称', '69码', '数量', '收件人', '电话', '详细地址', '物流公司', '快递单号', '导入时间', '是否处理'];
    const data = rows.map((r, i) => {
      const st = status(r), p = st.product;
      const batch = state.batches.find(x => x.id === r.batchId);
      return [i + 1, p ? (sById(p.supplierId)?.name || '') : '', r.orderNo || '', p ? p.name : (r.productName || ''), p ? (p.barcode || '') : '', Number(r.quantity) || r.quantity, r.recipient || '', r.phone || '', r.address || '', r.carrier || '', r.trackingNo || '', batch ? String(batch.createdAt || '').slice(0, 10) : '', st.key === 'ready' ? '是' : '否'];
    });
    await OrderExcel.downloadWorkbook({ headers, rows: data, sheetName: '统一订单', filename: `统一订单_${stamp()}.xlsx` });
    toast(`已导出 ${data.length} 条统一订单。`);
  }
  function pagination(total){return `<div class="pagination"><span>共 ${total} 条 · 每页 30 条</span><div><button class="btn ghost small" data-page="${page-1}" ${page<=1?'disabled':''}>上一页</button><span>${page} / ${Math.max(1,Math.ceil(total/30))}</span><button class="btn ghost small" data-page="${page+1}" ${page*30>=total?'disabled':''}>下一页</button></div></div>`;}
  function supplierMetrics() {
    const m = new Map(state.suppliers.map(s => [s.id, { count: 0, brands: new Map(), min: null, max: null }]));
    for (const p of state.products) {
      const st = m.get(p.supplierId); if (!st) continue;
      st.count++;
      if (p.brand) st.brands.set(p.brand, (st.brands.get(p.brand) || 0) + 1);
      const c = Number(p.cost);
      if (Number.isFinite(c) && c > 0) { st.min = st.min == null ? c : Math.min(st.min, c); st.max = st.max == null ? c : Math.max(st.max, c); }
    }
    return m;
  }
  function supplierRail() {
    const metrics = supplierMetrics();
    const tiles = [{ id: 'all', name: '全部供应商', count: state.products.length }, ...state.suppliers.map(s => ({ id: s.id, name: s.name, derived: s.derived, metrics: metrics.get(s.id), count: metrics.get(s.id)?.count || 0 }))];
    return `<div class="supplier-rail" role="tablist" aria-label="按供应商查看商品">${tiles.map(t => {
      const active = supplierFilter === t.id;
      const brands = t.metrics ? [...t.metrics.brands.entries()].sort((a, b) => b[1] - a[1]).slice(0, 3).map(([b]) => b) : [];
      const range = t.metrics && t.metrics.min != null ? `供价 ¥${t.metrics.min}${t.metrics.max > t.metrics.min ? '–' + t.metrics.max : ''}` : (t.id === 'all' ? `${state.suppliers.length} 家供应商` : '暂无供价');
      return `<article class="supplier-tile ${active ? 'active' : ''}" data-supplier-tile="${esc(t.id)}" role="tab" tabindex="0" aria-selected="${active}" title="点击查看该供应商的商品"><span class="tile-avatar">${esc(t.name.slice(0, 1))}</span><span class="tile-body"><strong>${esc(t.name)}</strong><small>${t.count} 个商品 · ${esc(range)}</small>${brands.length ? `<span class="tile-brands">${brands.map(b => `<i>${esc(b)}</i>`).join('')}</span>` : ''}</span>${t.derived ? '<span class="tile-flag">品牌推断</span>' : ''}${t.id !== 'all' ? `<button type="button" class="tile-edit" data-edit-supplier="${esc(t.id)}">编辑</button>` : ''}</article>`;
    }).join('')}</div>`;
  }
  let customerQuery = '';
  const CUSTOMER_FIELDS = [
    ['name', '公司简称', { hint: '订单上显示的名字，例如「成都丰涵」' }],
    ['companyName', '公司名称', {}],
    ['creditCode', '社会信用代码', {}],
    ['companyAddress', '公司地址', { full: true }],
    ['contact', '联系人姓名', {}],
    ['phone', '联系人电话', {}],
    ['bankName', '开户银行', {}],
    ['bankBranch', '所在支行', {}],
    ['bankCode', '银行联行号', {}],
    ['bankAccount', '银行账号', {}],
    ['license', '营业执照', {}],
    ['businessScope', '经营范围', { textarea: true, full: true }]
  ];
  const customerByName = name => state.customers.find(c => norm(c.name) === norm(name));
  function ensureCustomer(name) {
    const n = String(name || '').trim();
    if (!n) return null;
    let c = customerByName(n);
    if (!c) {
      c = { id: uid(), createdAt: new Date().toISOString(), note: '', deposit: '' };
      for (const [k] of CUSTOMER_FIELDS) c[k] = '';
      c.name = n;
      state.customers.push(c);
    }
    return c;
  }
  function customerOrderCount(name) {
    const key = norm(name);
    return state.orders.filter(o => norm(o.customer) === key).length;
  }
  function customerModal(id) {
    const editing = !!id;
    const base = state.customers.find(x => x.id === id) || { id: uid(), createdAt: new Date().toISOString(), note: '', deposit: '' };
    const c = copy(base);
    for (const [k] of CUSTOMER_FIELDS) if (c[k] === undefined) c[k] = '';
    openModal(editing ? '编辑客户' : '新增客户', `<form id="customer-form"><div class="form-grid">${CUSTOMER_FIELDS.map(([k, label, opts]) => field(label, k, c[k] || '', { ...opts, required: k === 'name' })).join('')}${field('备注', 'note', c.note, { textarea: true, full: true })}${editing ? `<div class="field full"><span>总充值金额</span><div class="read-count">¥${reconMoney(reconDeposit(c.name))} · 在对账页充值与查看记录</div></div>` : ''}</div><p class="form-error" id="customer-error"></p></form>`, `<button class="btn secondary" data-cancel>取消</button>${editing ? '<button class="btn danger" id="delete-customer">删除客户</button>' : ''}<button class="btn" id="save-customer">保存客户</button>`, true);
    $('#save-customer').onclick = async () => {
      const f = new FormData($('#customer-form'));
      for (const [k] of CUSTOMER_FIELDS) c[k] = String(f.get(k) || '').trim();
      c.note = String(f.get('note') || '').trim();
      if (!c.name) { $('#customer-error').textContent = '请填写公司简称。'; return; }
      if (state.customers.some(x => x.id !== c.id && norm(x.name) === norm(c.name))) { $('#customer-error').textContent = '公司简称已存在。'; return; }
      const idx = state.customers.findIndex(x => x.id === c.id);
      idx < 0 ? state.customers.push(c) : state.customers.splice(idx, 1, c);
      await save(); closeModal(); render(); toast('客户已保存。');
    };
    $('#delete-customer')?.addEventListener('click', () => {
      const used = customerOrderCount(c.name);
      confirmDialog('删除客户', used ? `「${c.name}」还有 ${used} 条订单记录，删除客户不会删除订单，订单上的客户名称会保留。` : `确认删除「${c.name}」？`, async () => {
        state.customers = state.customers.filter(x => x.id !== c.id);
        state.recharges = state.recharges.filter(r => norm(r.customer) !== norm(c.name));
        await save(); render(); toast('客户已删除。');
      });
    });
  }
  function customerResultsHtml() {
    const q = norm(customerQuery);
    const rows = state.customers
      .filter(c => !q || norm(CUSTOMER_FIELDS.map(([k]) => c[k]).concat([c.note]).join(' ')).includes(q))
      .map(c => ({ ...c, orders: customerOrderCount(c.name) }))
      .sort((a, b) => b.orders - a.orders || a.name.localeCompare(b.name, 'zh-CN'));
    const cell = v => v === '' || v == null ? '<span class="muted">—</span>' : esc(v);
    return rows.length ? `<div class="table-wrap"><table class="data-table pool-table"><thead><tr><th>供应商名称（公司简称）</th><th>公司名称</th><th>社会信用代码</th><th>公司地址</th><th>联系人姓名</th><th>联系人电话</th><th>开户银行</th><th>所在支行</th><th>银行联行号</th><th>银行账号</th><th>营业执照</th><th>经营范围</th><th>订单数</th><th>操作</th></tr></thead><tbody>${rows.map(c => `<tr><td class="product-cell"><strong>${esc(c.name)}</strong><small>${esc((c.createdAt || '').slice(0, 10))}</small></td><td>${cell(c.companyName)}</td><td class="mono">${cell(c.creditCode)}</td><td>${cell(c.companyAddress)}</td><td>${cell(c.contact)}</td><td class="mono">${cell(c.phone)}</td><td>${cell(c.bankName)}</td><td>${cell(c.bankBranch)}</td><td class="mono">${cell(c.bankCode)}</td><td class="mono">${cell(c.bankAccount)}</td><td>${cell(c.license)}</td><td>${cell(c.businessScope)}</td><td class="numeric">${c.orders}</td><td><button class="text-link" data-edit-customer="${esc(c.id)}">编辑</button></td></tr>`).join('')}</tbody></table></div>` : `<div class="empty-state">${icon('box')}<h3>${state.customers.length ? '没有匹配的客户' : '还没有客户'}</h3><p>${state.customers.length ? '换个关键词试试。' : '导入订单时会按客户名自动登记；也可以点右上角「新增客户」先建好。'}</p></div>`;
  }
  function renderCustomers() {
    return `<div class="page-intro"><div><div class="eyebrow">CUSTOMER LIBRARY</div><h1>谁给我们下的单</h1><p>按「客户信息表」的口径维护客户主体、联系人与银行资料；导入订单时按公司简称自动挂上。</p></div><div class="intro-actions"><button class="btn secondary" id="export-customers">${icon('download')} 导出客户信息表</button><button class="btn secondary" id="import-customers">${icon('upload')} 导入客户信息表</button><input type="file" id="customer-file" accept=".xlsx,.xls,.csv" hidden><button class="btn" id="new-customer">${icon('plus')} 新增客户</button></div></div>
      ${state.customers.length ? `<div class="stats-grid">${[['box', '客户数', state.customers.length, '已登记客户', '个'], ['file', '有订单的客户', state.customers.filter(c => customerOrderCount(c.name) > 0).length, '至少下过一单', '个'], ['check', '订单总数', state.orders.length, '含历史批次', '条']].map(([ic, l, v, n, u]) => `<article class="stat-card"><div class="stat-icon blue">${icon(ic)}</div><div><div class="stat-label">${l}</div><div class="stat-value">${v}<span>${u}</span></div><div class="stat-note">${n}</div></div></article>`).join('')}</div>` : ''}
      <section class="card"><div class="card-header"><div><h2>客户库 <span class="count">${state.customers.length}</span></h2><p class="muted">列与「客户信息表」表头一致：简称、公司名称、信用代码、联系人、电话、订单数；其余字段在编辑里。</p></div><div class="intro-actions"><button class="btn ghost small" id="sync-customers">从历史订单补登记</button></div></div>
      <div class="toolbar toolbar-end"><label class="search-wrap">${icon('search')}<input id="customer-search" class="search-input" value="${esc(customerQuery)}" placeholder="搜索简称、公司、信用代码、联系人" aria-label="搜索客户"></label></div>
      <div id="customer-results">${customerResultsHtml()}</div></section>`;
  }
  async function importCustomers(file) {
    if (!file) return;
    await guardAsync(async () => {
      const book = await OrderExcel.read(file);
      let si = book.sheets.findIndex(s => s.rows.some(r => (r || []).some(c => poolNorm(c).includes('公司'))));
      if (si < 0) si = book.sheets.findIndex(s => s.rows.length > 2);
      if (si < 0) si = 0;
      const rows = book.sheets[si].rows;
      const header = OrderExcel.detectHeader(rows);
      const headers = rows[header] || [];
      const map = {};
      for (const [k, label] of CUSTOMER_FIELDS) {
        const target = poolNorm(label);
        let idx = headers.findIndex(h => poolNorm(h) === target);
        if (idx < 0) idx = headers.findIndex(h => poolNorm(h) && (poolNorm(h).includes(target) || target.includes(poolNorm(h))));
        map[k] = idx;
      }
      if (map.name < 0) { toast('没有找到「公司简称」列，请确认使用客户信息表模板。', 'warning'); return; }
      const get = (r, k) => { const i = map[k]; if (i < 0) return ''; const v = r[i]; return v == null ? '' : String(v).trim(); };
      const items = [];
      for (let i = header + 1; i < rows.length; i++) {
        const r = rows[i] || [];
        if (!get(r, 'name')) continue;
        items.push({ row: i + 1, raw: r, name: get(r, 'name') });
      }
      if (!items.length) { toast('表里没有可导入的客户行。', 'warning'); return; }
      const updates = items.filter(it => customerByName(it.name)).length;
      openModal('导入客户信息表', `
        <div class="alert info">${icon('file')}<span>已读取 <strong>${esc(file.name)}</strong> · 识别 <strong>${items.length}</strong> 个客户。</span></div>
        <div class="stats-grid compact">${[['新增客户', items.length - updates, '公司简称不存在'], ['更新客户', updates, '按公司简称匹配，覆盖非空字段']].map(([l, v, n]) => `<article class="stat-card"><div class="stat-label">${l}</div><div class="stat-value">${v}<span>个</span></div><div class="stat-note">${esc(n)}</div></article>`).join('')}</div>
        <p class="muted">按「公司简称」匹配；空单元格不会覆盖已有值。</p>
        <div class="table-wrap"><table class="data-table"><thead><tr><th>行</th><th>公司简称</th><th>公司名称</th><th>联系人</th><th>电话</th></tr></thead><tbody>${items.slice(0, 6).map(it => `<tr><td class="numeric">${it.row}</td><td>${esc(it.name)}</td><td>${esc(get(it.raw, 'companyName') || '—')}</td><td>${esc(get(it.raw, 'contact') || '—')}</td><td class="mono">${esc(get(it.raw, 'phone') || '—')}</td></tr>`).join('')}</tbody></table></div>
      `, `<button class="btn secondary" data-cancel>取消</button><button class="btn" id="customer-import-confirm">确认导入</button>`, true);
      $('#customer-import-confirm').onclick = async () => {
        let added = 0, updated = 0;
        for (const it of items) {
          const r = it.raw;
          let c = customerByName(it.name);
          if (!c) { c = { id: uid(), createdAt: new Date().toISOString(), note: '', deposit: '' }; for (const [k] of CUSTOMER_FIELDS) c[k] = ''; c.name = it.name; state.customers.push(c); added++; } else updated++;
          for (const [k] of CUSTOMER_FIELDS) {
            const v = get(r, k);
            if (v !== '') c[k] = v;
          }
        }
        await save(); closeModal(); render();
        toast(`客户信息表导入完成：新增 ${added} 个、更新 ${updated} 个。`);
      };
    });
  }
  async function exportCustomers() {
    const headers = ['供应商名称（公司简称）', '公司名称', '社会信用代码', '公司地址', '联系人姓名', '联系人电话', '开户银行', '所在支行', '银行联行号', '银行账号', '营业执照', '经营范围'];
    const rows = state.customers.map(c => CUSTOMER_FIELDS.map(([k]) => c[k] ?? ''));
    if (!rows.length) { toast('还没有客户可导出。', 'warning'); return; }
    await OrderExcel.downloadWorkbook({ headers, rows, sheetName: '客户信息表', filename: `客户信息表_${stamp()}.xlsx` });
    toast(`已导出 ${rows.length} 个客户。`);
  }
  function bindCustomers() {
    const bindCustomerEdits = () => $$('[data-edit-customer]').forEach(b => b.onclick = () => customerModal(b.dataset.editCustomer));
    bindCustomerEdits();
    $('#new-customer')?.addEventListener('click', () => customerModal());
    $('#export-customers')?.addEventListener('click', () => guardAsync(exportCustomers));
    $('#import-customers')?.addEventListener('click', () => $('#customer-file').click());
    $('#customer-file')?.addEventListener('change', e => { const fl = e.target.files && e.target.files[0]; e.target.value = ''; if (fl) importCustomers(fl); });
    $('#customer-search')?.addEventListener('input', e => {
      customerQuery = e.target.value;
      const box = $('#customer-results');
      if (box) { box.innerHTML = customerResultsHtml(); bindCustomerEdits(); }
    });
    $('#sync-customers')?.addEventListener('click', async () => {
      let added = 0;
      const before = state.customers.length;
      for (const o of state.orders) if (String(o.customer || '').trim() && !customerByName(o.customer)) ensureCustomer(o.customer);
      added = state.customers.length - before;
      if (added) { await save(); render(); toast(`已从历史订单补登记 ${added} 个客户。`); }
      else toast('历史订单里的客户都已登记。');
    });
  }
  let reconGroup = '';
  let reconGroupQuery = '';
  let reconSort = 'orders';
  let reconScope = 'all';
  let reconMode = 'customer';
  let reconPeriodMode = 'day';
  let reconPeriod = '';
  let reconSummaryOpen = false;
  // 取价用的日期：优先订单自带的下单时间，其次该批次的导入日期。
  function orderPriceDate(o) {
    const d = orderSheetDate(o);
    if (d) return d;
    const b = state.batches.find(x => x.id === o.batchId);
    if (b && b.createdAt) { const t = new Date(b.createdAt); if (!isNaN(t.getTime())) return dateKey(t); }
    return '';
  }
  // 对账用的订单范围：全部/本次批次，未排除。
  function reconScopeRows() {
    return (reconScope === 'active' ? activeRows() : state.orders).filter(o => !o.excluded);
  }
  function reconPeriodOf(o) {
    const d = orderPriceDate(o);
    if (!d) return '未知日期';
    return reconPeriodMode === 'month' ? d.slice(0, 7) : d;
  }
  function reconPeriodMatch(o) {
    if (!reconPeriod) return true;
    return reconPeriodOf(o) === reconPeriod;
  }
  function reconBase() {
    return reconScopeRows().filter(reconPeriodMatch);
  }
  // 日/月汇总：按日期或月份把当前口径的明细汇总成一行。
  function reconSummary(rows, mode) {
    const map = new Map();
    for (const o of rows) {
      const line = reconLine(o, mode);
      const key = reconPeriodOf(o);
      if (!map.has(key)) map.set(key, { key, count: 0, qty: 0, amount: 0, noPrice: 0 });
      const item = map.get(key);
      item.count++;
      item.qty += line.qty;
      if (line.amount == null) item.noPrice++;
      else item.amount += line.amount;
    }
    return [...map.values()].sort((a, b) => {
      if (a.key === '未知日期') return 1;
      if (b.key === '未知日期') return -1;
      return b.key.localeCompare(a.key);
    });
  }
  // 日/月汇总卡片：默认收起，点「展开汇总」再看明细表；点一行只看该日/该月。
  function reconSummarySection(mode, pick, isSup) {
    const keyOf = o => mode === 'supplier' ? reconLine(o, mode).supplierKey : reconLine(o, mode).customer;
    const all = reconScopeRows();
    const sumRows = pick ? all.filter(o => keyOf(o) === pick) : all;
    const sum = reconSummary(sumRows, mode);
    const totalCount = sum.reduce((n, x) => n + x.count, 0);
    const totalQty = sum.reduce((n, x) => n + x.qty, 0);
    const totalAmount = sum.reduce((n, x) => n + x.amount, 0);
    const totalNoPrice = sum.reduce((n, x) => n + x.noPrice, 0);
    const isMonth = reconPeriodMode === 'month';
    const unit = isMonth ? '月' : '日';
    const open = !!reconSummaryOpen;
    const compact = `${totalCount} 条明细 · ${totalQty} 件 · ${isSup ? '应付' : '应收'} ¥${reconMoney(totalAmount)}${totalNoPrice ? ` · 缺${isSup ? '供价' : '单价'} ${totalNoPrice}` : ''}${reconPeriod ? ` · 当前只看 ${esc(reconPeriod)}` : ''}`;
    const table = `<div class="table-wrap"><table class="data-table recon-summary-table"><thead><tr><th>${isMonth ? '月份' : '日期'}</th><th>订单明细</th><th>商品件数</th><th>${isSup ? '应付金额' : '应收金额'}</th><th>缺${isSup ? '供价' : '单价'}</th><th>操作</th></tr></thead><tbody>${sum.map(s => `<tr class="${reconPeriod === s.key ? 'row-selected' : ''}"><td>${esc(s.key)}</td><td class="numeric">${s.count}</td><td class="numeric">${s.qty}</td><td class="numeric">¥${reconMoney(s.amount)}</td><td class="numeric">${s.noPrice ? s.noPrice : '—'}</td><td><button type="button" class="text-link" data-recon-period="${esc(s.key)}">${reconPeriod === s.key ? '取消筛选' : '只看这个' + unit}</button></td></tr>`).join('') || '<tr><td colspan="6" class="empty-cell">没有可汇总的订单</td></tr>'}</tbody><tfoot><tr><td><strong>合计</strong></td><td class="numeric">${totalCount}</td><td class="numeric">${totalQty}</td><td class="numeric"><strong>¥${reconMoney(totalAmount)}</strong></td><td class="numeric">${totalNoPrice || '—'}</td><td></td></tr></tfoot></table></div>`;
    return `<section class="card recon-summary ${open ? '' : 'collapsed'}"><div class="card-header"><div><h2>${isMonth ? '月汇总' : '日汇总'} <span class="count">${sum.length}</span></h2><p class="muted">${pick ? esc(pick) + ' · ' : ''}${open ? `按${isMonth ? '月份' : '日期'}汇总${reconPeriod ? `，当前只看 ${esc(reconPeriod)}` : `，选择日期或点一行只看该${unit}`}。` : compact}</p></div><div class="intro-actions"><label class="date-filter"><span>${isMonth ? '选择月份' : '选择日期'}</span><input type="${isMonth ? 'month' : 'date'}" id="recon-period-pick" value="${esc(reconPeriod && reconPeriod !== '未知日期' ? reconPeriod : '')}" aria-label="${isMonth ? '选择月份' : '选择日期'}"></label><div class="tabs"><button class="tab ${!isMonth ? 'active' : ''}" data-recon-period-mode="day">日汇总</button><button class="tab ${isMonth ? 'active' : ''}" data-recon-period-mode="month">月汇总</button></div>${reconPeriod ? '<button class="btn ghost small" id="recon-period-reset">查看全部时间</button>' : ''}<button type="button" class="btn ghost small" id="recon-summary-toggle">${open ? '收起' : '展开汇总'}</button></div></div>${open ? table : ''}</section>`;
  }
  function reconLine(o, mode) {
    const st = status(o), p = st.product || null;
    const qty = Number(o.quantity) || 0;
    const customer = String(o.customer || '').trim() || '未命名客户';
    const supplier = p ? (sById(p.supplierId)?.name || '') : '';
    let price = null;
    let priceFrom = '';
    let priceSource = '';
    if (mode === 'supplier') {
      const day = p ? orderPriceDate(o) : '';
      const hit = p ? costHit(p, day) : null;
      const cost = hit ? Number(hit.price) : (p && p.cost !== '' && p.cost != null ? Number(p.cost) : NaN);
      price = Number.isFinite(cost) ? cost : null;
      priceFrom = hit ? String(hit.from || '') : '';
      priceSource = 'cost';
    } else {
      // 客户价按订单日期取「当时生效」的那一条：调价只影响生效日之后，历史账单不受影响。
      const day = p ? orderPriceDate(o) : '';
      const hit = p ? quoteHit(p, customer, day) : null;
      const raw = o.unitPrice === '' || o.unitPrice == null ? '' : String(o.unitPrice).trim();
      if (hit) { price = Number(hit.price); priceFrom = String(hit.from || ''); priceSource = 'quote'; }
      else { price = raw === '' ? null : (Number(raw) || 0); priceSource = raw === '' ? '' : 'unitPrice'; }
      if (!Number.isFinite(price)) price = null;
    }
    return {
      customer, supplier: supplier || '未分配供应商', supplierKey: supplier || '未分配供应商',
      orderNo: String(o.orderNo || ''), date: String(o.date || ''),
      product: p ? p.name : String(o.productName || ''), spec: p ? (p.spec || '') : String(o.sourceSpec || ''),
      sku: p ? (p.supplierSku || '') : '', barcode: p ? (p.barcode || '') : '', orderId: o.id, invoiced: !!o.invoiced, qty, price, priceFrom, priceSource,
      carrier: o.carrier || '', trackingNo: o.trackingNo || '', remark: o.remark || '', reconStatus: o.reconStatus || '', payStatus: o.payStatus || '', payee: o.payee || '', payMethod: o.payMethod || '', paidAt: o.paidAt || '', supReconStatus: o.supReconStatus || '', supPayStatus: o.supPayStatus || '', supPayee: o.supPayee || '', supPayMethod: o.supPayMethod || '', supPaidAt: o.supPaidAt || '', freight: Number(o.shippingFee) || 0, taxCode: p ? (p.taxCode || '') : '', taxRate: p ? (p.taxRate || '') : '',
      amount: price == null ? null : Math.round(price * qty * 100) / 100,
      recipient: o.recipient || '', phone: o.phone || '', address: o.address || '', status: st.label
    };
  }
  const rechargeKind = r => r.kind || 'customer';
  const rechargeName = r => r.name || r.customer || '';
  const rechargeLabel = kind => kind === 'supplier' ? '供应商' : '客户';
  function rechargeRecords(name, kind = 'customer') {
    const key = norm(name);
    return state.recharges
      .filter(r => rechargeKind(r) === kind && norm(rechargeName(r)) === key)
      .sort((a, b) => String(b.date).localeCompare(String(a.date)) || String(b.createdAt).localeCompare(String(a.createdAt)));
  }
  function reconDeposit(name, kind = 'customer') {
    return rechargeRecords(name, kind).reduce((n, r) => n + (Number(r.amount) || 0), 0);
  }
  function partyExists(kind, name) {
    return kind === 'supplier'
      ? state.suppliers.some(s => norm(s.name) === norm(name))
      : !!customerByName(name);
  }
  function rechargeModal(name, kind = 'customer') {
    if (!partyExists(kind, name)) { toast(`先选择${rechargeLabel(kind)}。`, 'warning'); return; }
    const hint = kind === 'supplier' ? '本次实际付给该供应商的金额' : '本次实际到账金额';
    openModal(`充值 · ${name}`, `<form id="recharge-form"><div class="form-grid">${field('充值金额', 'amount', '', { type: 'number', required: true, hint })}${field('充值日期', 'date', stamp(), { type: 'date', required: true, hint: '默认今天，可改' })}${field('备注', 'note', '', { textarea: true, full: true })}</div><p class="form-error" id="recharge-error"></p></form>`, `<button class="btn secondary" data-cancel>取消</button><button class="btn" id="save-recharge">保存充值</button>`);
    $('#save-recharge').onclick = async () => {
      const form = new FormData($('#recharge-form'));
      const amount = Number(form.get('amount'));
      const date = String(form.get('date') || '').trim();
      if (!Number.isFinite(amount) || amount <= 0) { $('#recharge-error').textContent = '请输入大于 0 的充值金额。'; return; }
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) { $('#recharge-error').textContent = '请选择充值日期。'; return; }
      state.recharges.push({ id: uid(), kind, name, customer: kind === 'customer' ? name : '', amount: Math.round(amount * 100) / 100, date, note: String(form.get('note') || '').trim(), createdAt: new Date().toISOString() });
      await save(); closeModal(); render();
      toast(`已记录「${name}」充值 ¥${reconMoney(amount)}，总充值 ¥${reconMoney(reconDeposit(name, kind))}。`);
    };
  }
  function rechargeListModal(name, kind = 'customer') {
    const list = rechargeRecords(name, kind);
    const total = list.reduce((n, r) => n + (Number(r.amount) || 0), 0);
    openModal(`充值记录 · ${name}`, `<p class="muted">共 ${list.length} 笔，累计 ¥${reconMoney(total)}。</p>${list.length ? `<div class="table-wrap"><table class="data-table"><thead><tr><th>日期</th><th>金额</th><th>备注</th><th>操作</th></tr></thead><tbody>${list.map(r => `<tr><td>${esc(r.date)}</td><td class="numeric">¥${reconMoney(r.amount)}</td><td>${esc(r.note || '—')}</td><td><button class="text-link danger" data-del-recharge="${esc(r.id)}">删除</button></td></tr>`).join('')}</tbody></table></div>` : '<div class="empty-state"><h3>还没有充值记录</h3><p>点下方「新增充值」记录第一笔。</p></div>'}`, `<button class="btn secondary" data-cancel>关闭</button><button class="btn" id="add-recharge">新增充值</button>`, true);
    $('#add-recharge').onclick = () => { closeModal(); rechargeModal(name, kind); };
    $$('[data-del-recharge]').forEach(b => b.onclick = () => {
      const rec = state.recharges.find(r => r.id === b.dataset.delRecharge);
      confirmDialog('删除充值记录', `确认删除 ${rec.date} 的 ¥${reconMoney(rec.amount)} 充值记录？`, async () => {
        state.recharges = state.recharges.filter(r => r.id !== rec.id);
        await save(); render(); rechargeListModal(name, kind); toast('充值记录已删除。');
      });
    });
  }
  // 充值是否落在当前选中的日/月内。
  function rechargePeriodMatch(r) {
    if (!reconPeriod) return true;
    const d = String(r.date || '').trim();
    if (!d) return false;
    if (reconPeriodMode === 'month') return d.slice(0, 7) === reconPeriod.slice(0, 7);
    return d === reconPeriod;
  }
  function reconDepositInPeriod(name, kind = 'customer') {
    return rechargeRecords(name, kind).filter(rechargePeriodMatch).reduce((n, r) => n + (Number(r.amount) || 0), 0);
  }
  function reconAccount(name, kind = 'customer', opts = {}) {
    let total = 0, noPrice = 0, count = 0;
    const rows = opts.allOrders ? state.orders : reconBase();
    for (const o of rows) {
      if (o.excluded) continue;
      const line = reconLine(o, kind === 'supplier' ? 'supplier' : 'customer');
      const owner = kind === 'supplier' ? line.supplierKey : line.customer;
      if (owner !== name) continue;
      count++;
      if (line.amount == null) noPrice++;
      else total += line.amount;
    }
    const deposit = opts.allOrders ? reconDeposit(name, kind) : reconDepositInPeriod(name, kind);
    return { deposit, total: Math.round(total * 100) / 100, balance: Math.round((deposit - total) * 100) / 100, noPrice, count };
  }
  const RECON_BILL_HEADERS = ['订单编号', '收件人', '收件人电话', '收件人地址', '发货状态', '发货时间', '物流公司', '物流单号', '客户名称', '商品名称', '商品单价', '商品数量', '商品金额（商品单价*商品数量）', '订单金额（含运费）', '运费', '退款说明', '售后凭证', '订单状态', '下单时间', '付款时间', '账期类型', '对账状态', '收款状态', '收款人', '收款方式', '收款时间', '税收编码', '税率', '是否开票', '是否 完成对账备注'];
    function reconBillValues(l, mode) {
    const money = v => v == null ? '' : Math.round(v * 100) / 100;
    const freight = Number(l.freight) || 0;
    const total = l.amount == null ? '' : Math.round((l.amount + freight) * 100) / 100;
    const sup = mode === 'supplier';
    return [
      l.orderNo || '', l.recipient, l.phone, l.address,
      l.trackingNo ? '已发货' : '待发货', '', l.carrier, l.trackingNo,
      sup ? l.supplierKey : l.customer, l.product,
      money(l.price), l.qty, money(l.amount), total, freight || 0,
      '', '', l.trackingNo ? '已发货' : '待发货', l.date, '',
      '', sup ? (l.supReconStatus || '') : (l.reconStatus || ''), sup ? (l.supPayStatus || '') : (l.payStatus || ''),
      sup ? (l.supPayee || '') : (l.payee || ''), sup ? (l.supPayMethod || '') : (l.payMethod || ''), sup ? (l.supPaidAt || '') : (l.paidAt || ''),
      l.taxCode, l.taxRate, l.invoiced ? '是' : '否', l.remark || ''
    ];
  }
  function reconGroups(rows, mode) {
    const map = new Map();
    for (const o of rows) {
      const line = reconLine(o, mode);
      const key = mode === 'supplier' ? line.supplierKey : line.customer;
      if (!map.has(key)) map.set(key, { name: key, count: 0, amount: 0, noPrice: 0 });
      const item = map.get(key);
      item.count++;
      if (line.amount == null) item.noPrice++;
      else item.amount += line.amount;
    }
    // 客户库 / 供应商库里的对象全部列出，没有订单也显示为 0 条、0 元。
    const library = mode === 'supplier' ? state.suppliers.map(s => s.name) : state.customers.map(c => c.name);
    for (const raw of library) {
      const name = String(raw || '').trim();
      if (!name || map.has(name)) continue;
      map.set(name, { name, count: 0, amount: 0, noPrice: 0 });
    }
    const kind = mode === 'supplier' ? 'supplier' : 'customer';
    const list = [...map.values()];
    for (const g of list) { const acc = reconAccount(g.name, kind); g.deposit = acc.deposit; g.balance = acc.balance; g.total = acc.total; }
    const metric = g => reconSort === 'deposit' ? (g.deposit || 0) : reconSort === 'balance' ? (g.balance || 0) : g.count;
    list.sort((a, b) => metric(b) - metric(a) || b.count - a.count || String(a.name).localeCompare(String(b.name), 'zh-CN'));
    return list;
  }
  const reconMoney = v => v == null ? '' : (Math.round(v * 100) / 100).toFixed(2);
  let reconNoticeShown = false;
  function balanceNoticeItems() {
    const out = [];
    for (const c of state.customers) {
      const acc = reconAccount(c.name, 'customer', { allOrders: true });
      if ((acc.count > 0 || acc.deposit > 0) && acc.balance <= 0) out.push({ name: c.name, deposit: acc.deposit, total: acc.total, balance: acc.balance });
    }
    return out.sort((a, b) => a.balance - b.balance);
  }
  function maybeShowBalanceNotice() {
    if (reconNoticeShown) return;
    reconNoticeShown = true;
    if (state.reconNoticeDate === stamp()) return;
    const items = balanceNoticeItems();
    if (!items.length) return;
    openModal('客户余额提醒', `<p class="muted">以下客户的账户余额已用完或欠款，建议先充值再继续发货：</p><div class="table-wrap"><table class="data-table"><thead><tr><th>客户</th><th>总充值</th><th>应收</th><th>余额</th></tr></thead><tbody>${items.map(i => `<tr><td>${esc(i.name)}</td><td class="numeric">¥${reconMoney(i.deposit)}</td><td class="numeric">¥${reconMoney(i.total)}</td><td class="numeric"><strong class="neg">¥${reconMoney(i.balance)}</strong></td></tr>`).join('')}</tbody></table></div>`, `<button class="btn secondary" data-cancel>知道了</button><button class="btn" id="mute-balance-notice">今天不再提示</button>`);
    $('#mute-balance-notice').onclick = async () => { state.reconNoticeDate = stamp(); await save(); closeModal(); toast('今天不再提醒客户余额。'); };
  }
  function renderRecon() {
    const mode = reconMode;
    const rows = reconBase();
    const groups = reconGroups(rows, mode);
    const pick = reconGroup && groups.some(g => g.name === reconGroup) ? reconGroup : '';
    const keyOf = o => mode === 'supplier' ? reconLine(o, mode).supplierKey : reconLine(o, mode).customer;
    const own = pick ? rows.filter(o => keyOf(o) === pick) : rows;
    const lines = own.map(o => reconLine(o, mode)).sort((a, b) => String(a.date).localeCompare(String(b.date)) || a.orderNo.localeCompare(b.orderNo));
    const units = lines.reduce((n, l) => n + l.qty, 0);
    const amount = lines.reduce((n, l) => n + (l.amount || 0), 0);
    const noPrice = lines.filter(l => l.amount == null).length;
    const isSup = mode === 'supplier';
    const groupLabel = isSup ? '供应商' : '客户';
    const accKind = isSup ? 'supplier' : 'customer';
    const account = pick ? reconAccount(pick, accKind) : {
      deposit: groups.reduce((n, g) => n + (g.deposit || 0), 0),
      total: groups.reduce((n, g) => n + (g.total || 0), 0),
      balance: groups.reduce((n, g) => n + (g.balance || 0), 0),
      noPrice: groups.reduce((n, g) => n + (g.noPrice || 0), 0)
    };
    const scopeRows = reconScopeRows();
    const summaryLabel = (reconPeriod || reconScope === 'active') ? '当前范围' : '全部';
    const gq = norm(reconGroupQuery);
    const groupVisible = g => !gq || norm(g.name).includes(gq);
    const anyGroupVisible = groups.some(groupVisible);
    return `<div class="page-intro"><div><div class="eyebrow">RECONCILIATION</div><h1>谁的单，多少钱，一页看清</h1><p>${isSup ? '按供应商汇总应付款：商品、数量、供价、金额。' : '按客户汇总应收款：商品、数量、单价、金额；填了充值金额还能看账户余额。'}已排除的明细不计入。</p></div><div class="intro-actions"><div class="tabs"><button class="tab ${isSup ? '' : 'active'}" data-recon-mode="customer">客户对账</button><button class="tab ${isSup ? 'active' : ''}" data-recon-mode="supplier">供应商对账</button></div>${rows.length ? `<button class="btn secondary" id="recon-import">${icon('upload')} 导入${groupLabel}对账</button><button class="btn secondary" id="recon-export">${icon('download')} 导出${groupLabel}对账单</button>` : ''}<input type="file" id="recon-file" accept=".xlsx,.xls,.csv" hidden></div></div>
      ${groups.length || scopeRows.length ? reconSummarySection(mode, pick, isSup) : ''}
      ${!groups.length && !rows.length ? `<section class="card"><div class="empty-state">${icon('file')}<h3>还没有可对账的订单</h3><p>先到「订单采集与匹配」导入并匹配订单，或在「${groupLabel}库」新增${groupLabel}。</p><button class="btn" data-go="${isSup ? 'suppliers' : 'customers'}">前往${groupLabel}库</button></div></section>` : `
      <div class="stats-grid">${[['box', groupLabel + '数', groups.length, `含未下单${groupLabel}`, '家'], ['file', '订单明细', lines.length, pick || `全部${groupLabel}`, '条'], ['check', '商品件数', units, '按订单数量累计', '件'], ['clock', isSup ? '应付合计' : '应收合计', reconMoney(amount), noPrice ? `还有 ${noPrice} 条缺${isSup ? '供价' : '客户报价'}` : `按${isSup ? '供价' : '客户报价'}计算`, '元']].map(([ic, l, v, n, u]) => `<article class="stat-card"><div class="stat-icon blue">${icon(ic)}</div><div><div class="stat-label">${l}</div><div class="stat-value">${v}<span>${u}</span></div><div class="stat-note">${n}</div></div></article>`).join('')}</div>
      <section class="card recon-account"><div class="recon-account-row">
        <div class="recon-field"><span>${pick ? esc(pick) + ' ' + (summaryLabel === '全部' ? (isSup ? '已充值金额' : '总充值金额') : '当前范围充值') : `${summaryLabel}${groupLabel}${isSup ? '已充值' : '充值'}合计`}</span><strong>¥${reconMoney(account.deposit)}</strong></div>
        ${pick ? `<div class="recon-actions"><button class="btn secondary small" id="recon-recharge">${icon('plus')} 充值</button><button class="btn ghost small" id="recon-recharge-list">充值记录</button></div>` : `<div class="recon-hint">在左侧选一个${groupLabel}后可充值、查看充值记录</div>`}
        <div class="recon-field"><span>${summaryLabel === '全部' ? '全部订单' : '当前范围'}${isSup ? '应付' : '应收'}</span><strong>¥${reconMoney(account.total)}</strong></div>
        <div class="recon-field"><span>账户余额</span><strong class="${account.balance < 0 ? 'neg' : 'pos'}">¥${reconMoney(account.balance)}</strong></div>
        ${account.noPrice ? `<div class="recon-hint">${account.noPrice} 条明细缺${isSup ? '供价' : '单价'}，未计入${isSup ? '应付' : '应收'}</div>` : ''}
      </div></section>
      <div class="export-layout"><aside class="card export-list"><div class="card-header"><h2>${groupLabel} <span class="count">${groups.length}</span></h2></div>
        <div class="recon-group-tools"><input id="recon-group-search" type="search" class="search-input recon-group-search" value="${esc(reconGroupQuery)}" placeholder="搜索${groupLabel}" autocomplete="off" aria-label="搜索${groupLabel}"><select id="recon-group-sort" class="recon-group-sort" aria-label="排序方式"><option value="orders" ${reconSort === 'orders' ? 'selected' : ''}>按订单数</option><option value="deposit" ${reconSort === 'deposit' ? 'selected' : ''}>按充值金额</option><option value="balance" ${reconSort === 'balance' ? 'selected' : ''}>按余额</option></select></div>
        <button class="export-group ${pick === '' ? 'active' : ''}" data-recon-group="" ${gq ? 'hidden' : ''}><span class="supplier-avatar">全</span><span><strong>全部${groupLabel}</strong><small>${rows.length} 条明细</small></span>${icon('arrow')}</button>
        ${groups.map(g => `<button class="export-group ${pick === g.name ? 'active' : ''}" data-recon-group="${esc(g.name)}" ${groupVisible(g) ? '' : 'hidden'}><span class="supplier-avatar">${esc(g.name.slice(0, 1))}</span><span><strong>${esc(g.name)}</strong><small>${g.count} 条明细 · ¥${reconMoney(g.amount)}${!isSup && g.deposit ? ` · 余额 ¥${reconMoney(g.balance)}` : ''}</small></span>${icon('arrow')}</button>`).join('')}
        <div class="muted" id="recon-group-empty" style="padding:12px 16px" ${anyGroupVisible ? 'hidden' : ''}>没有匹配的${groupLabel}</div>
      </aside><section class="card export-preview"><div class="card-header"><div><h2>${pick ? esc(pick) : `全部${groupLabel}`} · 订单明细</h2><p class="muted">${reconScope === 'active' ? '仅本次勾选的批次' : '含历史批次'}${reconPeriod ? ' · 时间：' + esc(reconPeriod) : ''} · ${lines.length} 条 · ${isSup ? '应付' : '应收'}合计 ¥${reconMoney(amount)}${noPrice ? ` · ${noPrice} 条缺${isSup ? '供价' : '单价'}` : ''}</p></div><div class="intro-actions"><div class="tabs"><button class="tab ${reconScope === 'all' ? 'active' : ''}" data-recon-scope="all">全部订单</button><button class="tab ${reconScope === 'active' ? 'active' : ''}" data-recon-scope="active">仅本次批次</button></div></div></div>
        ${lines.length ? `<div class="recon-bulk"><span class="muted" id="recon-pick-count">已选 0 条</span><button type="button" class="btn ghost small danger-ghost" id="recon-bulk-del" disabled>删除所选</button></div>` : ''}${noPrice ? `<div class="alert warning">${icon('shield')}<span>${noPrice} 条明细没有${isSup ? '供价（商品档案未填）' : '单价（源表未提供）'}，金额不计入合计；导出后可在 Excel 里补。</span></div>` : ''}
        ${lines.length ? `<div class="table-wrap"><table class="data-table pool-table"><thead><tr><th class="pick-col"><input type="checkbox" id="recon-pick-all" aria-label="全选"></th>${RECON_BILL_HEADERS.map(h => `<th>${h}</th>`).join('')}<th class="pick-col">操作</th></tr></thead><tbody>${lines.slice(0, 200).map(l => `<tr><td class="pick-col"><input type="checkbox" data-recon-pick="${esc(l.orderId)}" aria-label="选择"></td>${reconBillValues(l, isSup ? 'supplier' : 'customer').map((v, i) => i === 28 ? `<td><label class="checkbox-row"><input type="checkbox" data-invoice="${esc(l.orderId)}" ${l.invoiced ? 'checked' : ''}><span>${l.invoiced ? '已开票' : '未开票'}</span></label></td>` : `<td class="${typeof v === 'number' ? 'numeric' : ''}"${i === 10 && l.priceFrom ? ` title="按 ${esc(l.priceFrom)} 起生效的价格"` : ''}>${v === '' ? '<span class="muted">—</span>' : esc(v)}</td>`).join('')}<td class="pick-col"><button type="button" class="text-link danger" data-recon-del="${esc(l.orderId)}">删除</button></td></tr>`).join('')}</tbody></table></div>
        <div class="pagination"><span>预览前 ${Math.min(lines.length, 200)} 条，导出包含全部 ${lines.length} 条。</span></div>` : `<div class="empty-state">${icon('file')}<h3>${reconPeriod && !rows.length ? esc(reconPeriod) + ' 没有订单' : pick ? '「' + esc(pick) + '」当前没有订单' : '还没有订单明细'}</h3><p>${reconPeriod && !rows.length ? '当前只显示 ' + esc(reconPeriod) + ' 的对账数据，其他日期还有订单。' : !rows.length ? '有订单后这里会按对账格式展示明细；上方客户列表仍可查看每个客户的余额。' : '这个对象在所选范围内没有订单。'}</p>${reconPeriod && !rows.length ? '<button class="btn" id="recon-period-reset-empty">查看全部时间</button>' : ''}</div>`}</section></div>`}`;
  }
    async function importRecon(file) {
    if (!file) return;
    await guardAsync(async () => {
      const mode = reconMode === 'supplier' ? 'supplier' : 'customer';
      const book = await OrderExcel.read(file);
      let si = book.sheets.findIndex(s => s.rows.some(r => (r || []).some(c => poolNorm(c) === '是否开票')));
      if (si < 0) si = 0;
      const rows = book.sheets[si].rows;
      const header = OrderExcel.detectHeader(rows);
      const headers = rows[header] || [];
      const find = label => {
        const target = poolNorm(label);
        let idx = headers.findIndex(h => poolNorm(h) === target);
        if (idx < 0) idx = headers.findIndex(h => poolNorm(h) && poolNorm(h).includes(target));
        return idx;
      };
      const productCol = find('商品名称') >= 0 ? find('商品名称') : find('产品名称');
      const cols = {
        orderNo: find('订单编号'), date: find('下单时间') >= 0 ? find('下单时间') : find('日期'), customer: find('客户名称'),
        product: productCol, qty: find('商品数量') >= 0 ? find('商品数量') : find('数量'),
        price: find('商品单价') >= 0 ? find('商品单价') : find('单价'), invoice: find('是否开票'),
        recon: find('对账状态'), pay: find('收款状态'), payee: find('收款人'), method: find('收款方式'), paidAt: find('收款时间')
      };
      if (cols.product < 0) { toast('没有找到「商品名称」列，请使用对账格式表头。', 'warning'); return; }
      if (cols.invoice < 0 && cols.recon < 0 && cols.pay < 0) { toast('表里没有「是否开票 / 对账状态 / 收款状态」列，无法回填。', 'warning'); return; }
      const get = (r, i) => { if (i < 0) return ''; const v = r[i]; return v == null ? '' : String(v).trim(); };
      const truthy = v => /^(是|已开票|开票|y|yes|true|1)$/i.test(v);
      const falsy = v => /^(否|未开票|不开票|n|no|false|0)$/i.test(v);
      const partyOf = l => mode === 'supplier' ? l.supplierKey : l.customer;
      const lines = reconScopeRows().map(o => reconLine(o, mode));
      const byNo = new Map();
      for (const l of lines) if (l.orderNo) byNo.set(norm(l.orderNo), (byNo.get(norm(l.orderNo)) || []).concat(l));
      const byKey = new Map();
      for (const l of lines) {
        const k = [norm(partyOf(l)), String(l.date).slice(0, 10), norm(l.product), String(l.qty), String(l.price == null ? '' : l.price)].join('|');
        byKey.set(k, (byKey.get(k) || []).concat(l));
      }
      const items = [];
      for (let i = header + 1; i < rows.length; i++) {
        const r = rows[i] || [];
        const product = get(r, cols.product);
        if (!product) continue;
        const markStr = get(r, cols.invoice);
        const want = markStr ? (truthy(markStr) ? true : falsy(markStr) ? false : null) : null;
        const recon = get(r, cols.recon);
        const pay = get(r, cols.pay);
        const payee = get(r, cols.payee);
        const method = get(r, cols.method);
        const paidAt = get(r, cols.paidAt);
        if (want === null && !recon && !pay && !payee && !method && !paidAt) continue;
        const date = String(get(r, cols.date)).slice(0, 10);
        const no = get(r, cols.orderNo);
        const k = [norm(get(r, cols.customer)), date, norm(product), String(get(r, cols.qty)), String(get(r, cols.price))].join('|');
        const cands = (no && byNo.get(norm(no))) || byKey.get(k) || [];
        items.push({ row: i + 1, product, party: get(r, cols.customer), date, want, recon, pay, payee, method, paidAt, orderId: cands.length === 1 ? cands[0].orderId : '', reason: cands.length === 1 ? '' : (cands.length ? '匹配到多条明细，已跳过' : '未找到对应订单明细') });
      }
      if (!items.length) { toast('表里没有可回填的对账/收款数据。', 'warning'); return; }
      const ok = items.filter(it => it.orderId);
      const bad = items.filter(it => !it.orderId);
      const label = mode === 'supplier' ? '供应商' : '客户';
      openModal(`导入${label}对账`, `
        <div class="alert info">${icon('file')}<span>已读取 <strong>${esc(file.name)}</strong> · ${items.length} 行可回填（按<span class="pill neutral">${label}</span>口径匹配）。</span></div>
        <div class="stats-grid compact">${[['可回填', ok.length, `按订单编号，或${label}+日期+商品+数量+单价唯一匹配`], ['未匹配', bad.length, '明细对不上，跳过']].map(([l, v, n]) => `<article class="stat-card"><div class="stat-label">${l}</div><div class="stat-value">${v}<span>条</span></div><div class="stat-note">${esc(n)}</div></article>`).join('')}</div>
        <p class="muted">只回填对账状态、收款信息与开票标记，不改单价与金额。${label}口径的记录不会写到另一种口径上。</p>
        ${bad.length ? `<div class="table-wrap"><table class="data-table"><thead><tr><th>行</th><th>${label}</th><th>日期</th><th>商品</th><th>原因</th></tr></thead><tbody>${bad.slice(0, 5).map(it => `<tr><td class="numeric">${it.row}</td><td>${esc(it.party)}</td><td>${esc(it.date)}</td><td>${esc(it.product)}</td><td>${esc(it.reason)}</td></tr>`).join('')}</tbody></table></div>` : ''}
      `, `<button class="btn secondary" data-cancel>取消</button><button class="btn" id="recon-import-confirm" ${ok.length ? '' : 'disabled'}>确认回填</button>`, true);
      const btn = $('#recon-import-confirm');
      if (!ok.length) return;
      btn.onclick = async () => {
        let changed = 0;
        for (const it of ok) {
          const o = state.orders.find(x => x.id === it.orderId);
          if (!o) continue;
          const before = JSON.stringify([o.invoiced, o.reconStatus, o.payStatus, o.payee, o.payMethod, o.paidAt, o.supReconStatus, o.supPayStatus, o.supPayee, o.supPayMethod, o.supPaidAt]);
          if (mode === 'customer') {
            if (it.want !== null) o.invoiced = it.want;
            if (it.recon) o.reconStatus = it.recon;
            if (it.pay) o.payStatus = it.pay;
            if (it.payee) o.payee = it.payee;
            if (it.method) o.payMethod = it.method;
            if (it.paidAt) o.paidAt = it.paidAt;
          } else {
            if (it.recon) o.supReconStatus = it.recon;
            if (it.pay) o.supPayStatus = it.pay;
            if (it.payee) o.supPayee = it.payee;
            if (it.method) o.supPayMethod = it.method;
            if (it.paidAt) o.supPaidAt = it.paidAt;
          }
          if (JSON.stringify([o.invoiced, o.reconStatus, o.payStatus, o.payee, o.payMethod, o.paidAt, o.supReconStatus, o.supPayStatus, o.supPayee, o.supPayMethod, o.supPaidAt]) !== before) changed++;
        }
        await save(); closeModal(); render();
        toast(`已回填 ${changed} 条${label}对账信息${bad.length ? `，${bad.length} 行未匹配跳过` : ''}。`);
      };
    });
  }
  async function exportRecon() {
    const mode = reconMode;
    const rows = reconBase();
    const groups = reconGroups(rows, mode);
    const pick = reconGroup && groups.some(g => g.name === reconGroup) ? reconGroup : '';
    const keyOf = o => mode === 'supplier' ? reconLine(o, mode).supplierKey : reconLine(o, mode).customer;
    const own = pick ? rows.filter(o => keyOf(o) === pick) : rows;
    const lines = own.map(o => reconLine(o, mode));
    if (!lines.length) { toast('当前范围没有可导出的对账明细。', 'warning'); return; }
    const isSup = mode === 'supplier';
    const headers = RECON_BILL_HEADERS;
    const data = lines.map(l => reconBillValues(l, mode));
    const name = pick ? `${pick}_${isSup ? '供应商' : '客户'}对账` : `全部${isSup ? '供应商' : '客户'}_对账`;
    const periodTag = reconPeriod ? `_${reconPeriod}` : '';
    await OrderExcel.downloadWorkbook({ headers, rows: data, sheetName: '对账单明细', filename: `${name}${periodTag}_${stamp()}.xlsx` });
    if (!isSup) {
      const acc = pick ? reconAccount(pick) : groups.reduce((a, g) => ({ deposit: a.deposit + (g.deposit || 0), total: a.total + (g.total || 0), balance: a.balance + (g.balance || 0) }), { deposit: 0, total: 0, balance: 0 });
      toast(`已导出 ${data.length} 条客户对账；充值 ¥${reconMoney(acc.deposit)} · 应收 ¥${reconMoney(acc.total)} · 余额 ¥${reconMoney(acc.balance)}。`);
    } else {
      toast(`已导出 ${data.length} 条供应商对账明细。`);
    }
  }
  function bindRecon() {
    $$('[data-recon-mode]').forEach(b => b.onclick = () => { if (reconMode !== b.dataset.reconMode) { reconMode = b.dataset.reconMode; reconGroup = ''; reconGroupQuery = ''; render(); } });
    $$('[data-recon-group]').forEach(b => b.onclick = () => { reconGroup = b.dataset.reconGroup; render(); });
    $('#recon-group-search')?.addEventListener('input', e => {
      reconGroupQuery = e.target.value;
      const q = norm(reconGroupQuery);
      let shown = 0;
      $$('[data-recon-group]').forEach(b => {
        const name = b.dataset.reconGroup || '';
        if (!name) { b.hidden = !!q; return; }
        const hit = !q || norm(name).includes(q);
        b.hidden = !hit;
        if (hit) shown++;
      });
      const empty = $('#recon-group-empty');
      if (empty) empty.hidden = shown > 0;
    });
    $('#recon-group-sort')?.addEventListener('change', e => {
      reconSort = String(e.target.value || 'orders');
      if (!['orders', 'deposit', 'balance'].includes(reconSort)) reconSort = 'orders';
      render();
    });
    $$('[data-recon-scope]').forEach(b => b.onclick = () => { reconScope = b.dataset.reconScope; render(); });
    $$('[data-recon-period-mode]').forEach(b => b.onclick = () => {
      const m = b.dataset.reconPeriodMode;
      if (reconPeriodMode !== m) { reconPeriodMode = m; reconPeriod = ''; render(); }
    });
    $$('[data-recon-period]').forEach(b => b.onclick = () => {
      const k = b.dataset.reconPeriod;
      reconPeriod = reconPeriod === k ? '' : k;
      render();
    });
    $('#recon-period-reset')?.addEventListener('click', () => { reconPeriod = ''; render(); });
    $('#recon-period-reset-empty')?.addEventListener('click', () => { reconPeriod = ''; render(); });
    $('#recon-period-pick')?.addEventListener('change', e => {
      const v = String(e.target.value || '').trim();
      reconPeriod = v || '';
      render();
    });
    $('#recon-summary-toggle')?.addEventListener('click', () => { reconSummaryOpen = !reconSummaryOpen; render(); });
    $('#recon-export')?.addEventListener('click', () => guardAsync(exportRecon));
    $('#recon-import')?.addEventListener('click', () => $('#recon-file').click());
    $('#recon-file')?.addEventListener('change', e => { const fl = e.target.files && e.target.files[0]; e.target.value = ''; if (fl) importRecon(fl); });
    const excludeRecon = ids => {
      const set = new Set(ids.filter(Boolean));
      if (!set.size) return;
      confirmDialog('从账单移除', `将从账单移除 ${set.size} 条明细。订单本身不会删除，可在订单页的「已排除」里恢复。`, async () => {
        let n = 0;
        for (const o of state.orders) if (set.has(o.id) && !o.excluded) { o.excluded = true; n++; }
        try { refreshBatchExportFlags(); } catch (e) {}
        invalidate(); await save(); render();
        toast(`已从账单移除 ${n} 条明细。`);
      });
    };
    const syncPick = () => {
      const picks = $$('[data-recon-pick]');
      const checked = picks.filter(cb => cb.checked);
      const cnt = $('#recon-pick-count'), bulk = $('#recon-bulk-del'), all = $('#recon-pick-all');
      if (cnt) cnt.textContent = `已选 ${checked.length} 条`;
      if (bulk) bulk.disabled = !checked.length;
      if (all) { all.checked = picks.length > 0 && checked.length === picks.length; all.indeterminate = checked.length > 0 && checked.length < picks.length; }
    };
    $('#recon-pick-all')?.addEventListener('change', e => {
      $$('[data-recon-pick]').forEach(cb => cb.checked = e.target.checked);
      syncPick();
    });
    $$('[data-recon-pick]').forEach(cb => cb.onchange = syncPick);
    $$('[data-recon-del]').forEach(b => b.onclick = () => excludeRecon([b.dataset.reconDel]));
    $('#recon-bulk-del')?.addEventListener('click', () => excludeRecon($$('[data-recon-pick]').filter(cb => cb.checked).map(cb => cb.dataset.reconPick)));
    $$('[data-invoice]').forEach(cb => cb.onchange = async () => {
      const o = state.orders.find(x => x.id === cb.dataset.invoice);
      if (!o) return;
      o.invoiced = cb.checked;
      await save(); render(); toast(cb.checked ? '已标记为已开票。' : '已标记为未开票。');
    });
    const rk = () => reconMode === 'supplier' ? 'supplier' : 'customer';
    $('#recon-recharge')?.addEventListener('click', () => rechargeModal(reconGroup, rk()));
    $('#recon-recharge-list')?.addEventListener('click', () => rechargeListModal(reconGroup, rk()));
  }
  const POOL_FIELDS = [
    ['category', '类别'], ['supplier', '供应商名称'], ['brand', '品牌'], ['name', '品名'], ['image', '图片'],
    ['spec', '内容物配置'], ['netContent', '净含量'], ['groupPrice', '集采价'], ['minQty', '集采起订量'],
    ['cost', '一件代发价格'], ['suggestPrice', '零售价'], ['shipping', '快递'], ['taxRate', '税率'],
    ['taxCode', '税收编码'], ['internalSku', '内部编码'], ['supplierSku', '供应商编码'], ['barcode', '条码'],
    ['shelfLife', '保质期'], ['origin', '产地'], ['shipFrom', '发货地'], ['size', '产品尺寸'],
    ['remoteExcluded', '偏远不发'], ['link', '京东/天猫链接'], ['payAccount', '供应商付款账号'],
    ['bankCode', '供应商开户行行号'], ['bankAccount', '供应商银行账号'], ['bankName', '供应商银行名称'],
    ['createdAt', '建档时间'], ['status', '合作状态']
  ];
  const poolNorm = v => String(v == null ? '' : v).replace(/\s+/g, '').replace(/[（）()]/g, '');
  function poolHeaderMap(headers) {
    const map = {};
    for (const [k, label] of POOL_FIELDS) {
      const target = poolNorm(label);
      let idx = headers.findIndex(h => poolNorm(h) === target);
      if (idx < 0) idx = headers.findIndex(h => poolNorm(h) && (poolNorm(h).includes(target) || target.includes(poolNorm(h))));
      map[k] = idx;
    }
    return map;
  }
  function supplierByName(name) {
    return state.suppliers.find(s => norm(s.name) === norm(name));
  }
  async function poolImport(file) {
    if (!file) return;
    await guardAsync(async () => {
      const book = await OrderExcel.read(file);
      let si = book.sheets.findIndex(s => s.rows.some(r => (r || []).some(c => poolNorm(c) === '品名')));
      if (si < 0) si = book.sheets.findIndex(s => s.rows.length > 2);
      if (si < 0) si = 0;
      const rows = book.sheets[si].rows;
      const header = OrderExcel.detectHeader(rows);
      const headers = rows[header] || [];
      const map = poolHeaderMap(headers);
      if (map.name < 0) { toast('没有找到「品名」列，请确认使用的是商品池模板。', 'warning'); return; }
      const get = (r, k) => { const i = map[k]; if (i < 0) return ''; const v = r[i]; return v == null ? '' : String(v).trim(); };
      const items = [];
      for (let i = header + 1; i < rows.length; i++) {
        const r = rows[i] || [];
        if (!get(r, 'name')) continue;
        items.push({ row: i + 1, raw: r });
      }
      if (!items.length) { toast('表里没有可导入的商品行。', 'warning'); return; }
      const existing = items.filter(it => {
        const sku = get(it.raw, 'internalSku');
        const supName = get(it.raw, 'supplier');
        if (sku && state.products.some(p => norm(p.internalSku) === norm(sku))) return true;
        const sup = supName ? supplierByName(supName) : null;
        const supSku = get(it.raw, 'supplierSku');
        return !!(sup && supSku && state.products.some(p => p.supplierId === sup.id && norm(p.supplierSku) === norm(supSku)));
      }).length;
      const newSupNames = [...new Set(items.map(it => get(it.raw, 'supplier')).filter(Boolean))]
        .filter(name => !supplierByName(name));
      openModal('导入商品表', `
        <div class="alert info">${icon('file')}<span>已读取 <strong>${esc(file.name)}</strong> · 工作表「${esc(book.sheets[si].name)}」· 识别 <strong>${items.length}</strong> 条商品。</span></div>
        <div class="stats-grid compact">${[['新增商品', items.length - existing, '按内部编码 / 供应商编码匹配不到'], ['更新商品', existing, '编码已存在，按表内数据覆盖'], ['新建供应商', newSupNames.length, newSupNames.slice(0, 3).join('、') || '无需新建']].map(([l, v, n]) => `<article class="stat-card"><div class="stat-label">${l}</div><div class="stat-value">${v}<span>条</span></div><div class="stat-note">${esc(n)}</div></article>`).join('')}</div>
        <p class="muted">匹配顺序：先按「内部编码」，再按同一供应商下的「供应商编码」；都匹配不到就新增。空单元格不会覆盖已有值。</p>
        <div class="table-wrap"><table class="data-table"><thead><tr><th>行</th><th>品名</th><th>供应商</th><th>内部编码</th><th>一件代发价格</th></tr></thead><tbody>${items.slice(0, 6).map(it => `<tr><td class="numeric">${it.row}</td><td>${esc(get(it.raw, 'name'))}</td><td>${esc(get(it.raw, 'supplier') || '—')}</td><td class="mono">${esc(get(it.raw, 'internalSku') || '自动生成')}</td><td class="numeric">${esc(get(it.raw, 'cost') || '—')}</td></tr>`).join('')}</tbody></table></div>
        ${items.length > 6 ? `<p class="muted">仅预览前 6 条，实际导入 ${items.length} 条。</p>` : ''}
      `, `<button class="btn secondary" data-cancel>取消</button><button class="btn" id="pool-confirm">确认导入</button>`, true);
      $('#pool-confirm').onclick = async () => {
        let added = 0, updated = 0, supAdded = 0;
        for (const it of items) {
          const r = it.raw;
          const supName = get(r, 'supplier');
          let sup = supName ? supplierByName(supName) : null;
          if (supName && !sup) {
            sup = { id: uid(), name: supName, contact: '', phone: '', note: '', template: null, derived: false, bankName: '', bankCode: '', bankAccount: '', payAccount: '' };
            state.suppliers.push(sup);
            supAdded++;
          }
          if (sup) {
            for (const k of ['bankName', 'bankCode', 'bankAccount', 'payAccount']) {
              const v = get(r, k === 'bankName' ? 'bankName' : k);
              if (v) sup[k] = v;
            }
          }
          const sku = get(r, 'internalSku');
          const supSku = get(r, 'supplierSku');
          let prod = sku ? state.products.find(p => norm(p.internalSku) === norm(sku)) : null;
          if (!prod && sup && supSku) prod = state.products.find(p => p.supplierId === sup.id && norm(p.supplierSku) === norm(supSku));
          if (!prod) {
            prod = { id: uid(), internalSku: sku || nextProductSku(), name: '', spec: '', netContent: '', image: '', unit: '盒', supplierId: sup ? sup.id : '', supplierSku: supSku || sku || '', barcode: '', brand: '', category: '', cost: '', groupPrice: '', broadcastPrice: '', suggestPrice: '', marginOwn: '', marginBroadcast: '', jdPrice: '', link: '', aliases: [], note: '', shipping: '', taxRate: '', taxCode: '', shelfLife: '', origin: '', shipFrom: '', size: '', remoteExcluded: '否', status: '合作中', minQty: '', createdAt: '' };
            state.products.push(prod);
            added++;
          } else updated++;
          for (const [k] of POOL_FIELDS) {
            if (['supplier', 'payAccount', 'bankCode', 'bankAccount', 'bankName'].includes(k)) continue;
            const v = get(r, k);
            if (v !== '') prod[k] = v;
          }
          if (sup) prod.supplierId = sup.id;
          if (!prod.supplierSku) prod.supplierSku = prod.internalSku;
          syncCostToday(prod);
          if (!prod.createdAt) prod.createdAt = get(r, 'createdAt') || new Date().toISOString();
          if (!prod.status) prod.status = '合作中';
        }
        let qCount = 0, qMiss = 0;
        const qSheet = (book.sheets || []).find(sh => /报价/.test(String(sh.name || '')) || (sh.rows || []).some(r => (r || []).map(poolNorm).includes('客户') && (r || []).some(c => /报价/.test(String(c || '')))));
        if (qSheet) {
          const qRows = qSheet.rows || [];
          let qh = qRows.findIndex(r => (r || []).map(poolNorm).includes('客户') && (r || []).some(c => /报价/.test(String(c || ''))));
          if (qh < 0) qh = 0;
          const h2 = qRows[qh] || [];
          const idxOf = key => h2.findIndex(c => { const t = poolNorm(c); return !!t && t.includes(poolNorm(key)); });
          const iName = idxOf('品名'), iSku = idxOf('内部编码'), iSupSku = idxOf('供应商编码'), iSpec = idxOf('内容物配置'), iCust = idxOf('客户'), iPrice = idxOf('报价');
          for (let i2 = qh + 1; i2 < qRows.length; i2++) {
            const r2 = qRows[i2] || [];
            const cust = String(iCust >= 0 ? (r2[iCust] == null ? '' : r2[iCust]) : '').trim();
            if (!cust) continue;
            const pv = String(iPrice >= 0 ? (r2[iPrice] == null ? '' : r2[iPrice]) : '').replace(/[^0-9.\-]/g, '');
            const price = pv === '' ? null : Number(pv);
            let prod = iSku >= 0 ? state.products.find(p => norm(p.internalSku) === norm(r2[iSku])) : null;
            if (!prod && iSupSku >= 0) prod = state.products.find(p => norm(p.supplierSku) === norm(r2[iSupSku]));
            if (!prod && iName >= 0) {
              const nm = norm(r2[iName]), sp = iSpec >= 0 ? norm(r2[iSpec]) : '';
              prod = state.products.find(p => norm(p.name) === nm && (!sp || norm(p.spec) === sp));
            }
            if (!prod) { qMiss++; continue; }
            if (!Array.isArray(prod.quotes)) prod.quotes = [];
            const val = price == null || !Number.isFinite(price) ? 0 : price;
            setQuote(prod, cust, val, '');
            qCount++;
          }
        }
        await save(); closeModal(); render();
        toast(`商品表导入完成：新增 ${added} 个商品、更新 ${updated} 个${supAdded ? `，新建 ${supAdded} 个供应商` : ''}${qCount ? `；已还原 ${qCount} 条客户报价` : ''}${qMiss ? `（${qMiss} 条报价没找到对应商品）` : ''}。`);
      };
    });
  }
  async function exportProductPool() {
    const list = visibleProducts();
    if (!list.length) { toast('还没有商品可导出。', 'warning'); return; }
    const headers = ['序号', '类别', '供应商名称', '品牌', '品名', '图片', '内容物配置', '净含量', '集采价', '集采起订量', '一件代发价格', '零售价', '快递', '税率', '税收编码', '内部编码', '供应商编码', '条码', '保质期', '产地', '发货地', '产品尺寸', '偏远不发', '京东/天猫链接', '供应商付款账号', '供应商开户行行号', '供应商银行账号', '供应商银行名称', '建档时间', '合作状态'];
    const rows = list.map((p, i) => {
      const s = sById(p.supplierId) || {};
      return [
        i + 1, p.category || '', s.name || '', p.brand || '', p.name || '', p.image || '', p.spec || '', p.netContent || '',
        p.groupPrice || '', p.minQty || '', p.cost || '', p.suggestPrice || '', p.shipping || '', p.taxRate || '', p.taxCode || '',
        p.internalSku || '', p.supplierSku || '', p.barcode || '', p.shelfLife || '', p.origin || '', p.shipFrom || '', p.size || '',
        p.remoteExcluded || '否', p.link || '', s.payAccount || s.bankAccount || '', s.bankCode || '', s.bankAccount || '', s.bankName || '',
        (p.createdAt || '').slice(0, 10), p.status || '合作中'
      ];
    });
    const scope = supplierFilter === 'all' ? '全部供应商' : (sById(supplierFilter)?.name || '供应商');
    const quoteRows = [['供应商名称', '品名', '内容物配置', '内部编码', '供应商编码', '客户', '报价（元）', '生效日期']];
    const todayKey = stamp();
    for (const p of list) {
      const sup = sById(p.supplierId) || {};
      const names = [...new Set((p.quotes || []).filter(q => q && q.customer).map(q => q.customer))];
      for (const name of names) {
        const hit = quoteHit(p, name, todayKey);
        if (!hit) continue;
        quoteRows.push([sup.name || '', p.name || '', p.spec || '', p.internalSku || '', p.supplierSku || '', name, hit.price == null ? '' : hit.price, hit.from || '']);
      }
    }
    if (quoteRows.length > 1 && window.XLSX) {
      const wb = window.XLSX.utils.book_new();
      window.XLSX.utils.book_append_sheet(wb, window.XLSX.utils.aoa_to_sheet([headers, ...rows]), '商品池');
      window.XLSX.utils.book_append_sheet(wb, window.XLSX.utils.aoa_to_sheet(quoteRows), '报价单');
      const out = window.XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      OrderExcel.downloadBlob(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `商品表_${scope}_${stamp()}.xlsx`);
      toast(`已导出 ${rows.length} 个商品，含 ${quoteRows.length - 1} 条客户报价。`);
      return;
    }
    await OrderExcel.downloadWorkbook({ headers, rows, sheetName: '商品池', filename: `商品表_${scope}_${stamp()}.xlsx` });
    toast(`已导出 ${rows.length} 个商品（${scope}）。`);
  }
  function renderLibrary() {
    if (supplierFilter !== 'all' && !sById(supplierFilter)) supplierFilter = 'all';
    const sel = supplierFilter === 'all' ? null : sById(supplierFilter);
    const count = visibleProducts().length;
    return `<div class="page-intro"><div><div class="eyebrow">SUPPLIER LIBRARY</div><h1>一次建立，日常复用</h1><p>导入商品表（30 列标准模板）维护商品池；旧格式报价单也可导入，点击上方供应商可切换查看其商品。</p></div><div class="intro-actions"><button class="btn secondary" id="new-supplier">${icon('plus')} 新增供应商</button><button class="btn secondary" id="export-pool-top">${icon('download')} 导出商品表</button><button class="btn" id="import-pool-top">${icon('upload')} 导入商品表</button></div></div>
      ${supplierRail()}
      ${OrderSeed.candidates.some(c => !state.products.find(p => p.id === c.productId)?.aliases.some(a => norm(a.name) === norm(c.name))) ? `<div class="alert info candidate-alert"><div>${icon('link')}<span><strong>样表中发现 3 条商品别名建议</strong><small>已区分儿童款与普通款。确认后才会用于订单匹配。</small></span></div><button class="btn secondary small" id="review-candidates">查看并确认</button></div>` : ''}
      <section class="card"><div class="card-header"><div><h2>${sel ? esc(sel.name) : '供应商库'} <span class="count" id="product-count">${count}</span></h2><p class="muted">${sel ? (sel.derived ? '该供应商由报价单品牌自动推断，请核对实际供货主体。' : `点击其他供应商可切换视图。`) : `共 ${state.suppliers.length} 家供应商`}</p></div><div class="intro-actions"><button class="btn ghost small" id="pool-cols">${poolColumnLabel()}</button><input type="file" id="pool-file" accept=".xlsx,.xls,.csv" hidden><button class="btn ghost small" id="import-quote">导入报价单（旧格式）</button><button class="btn ghost small" id="import-catalog">简易导入（编码+名称）</button><input type="file" id="catalog-file" accept=".xlsx,.xls,.csv" hidden><input type="file" id="quote-file" accept=".xlsx,.xls,.csv" hidden><button class="btn small" id="new-product">${icon('plus')} 新增商品</button></div></div>
      <div class="toolbar toolbar-end"><label class="search-wrap">${icon('search')}<input id="product-search" class="search-input" value="${esc(query)}" placeholder="搜索商品名称、品牌、69码、编码" aria-label="搜索商品"></label></div><div id="products-table">${productsTable()}</div></section>`;
  }
  function visibleProducts() {
    const q = norm(query);
    return state.products.filter(p => (supplierFilter === 'all' || p.supplierId === supplierFilter) && (!q || norm([p.name, p.supplierSku, p.internalSku, p.brand, p.barcode, p.category, ...p.aliases.map(a => a.name || a.code)].join(' ')).includes(q)));
  }
  function attachCustomerPicker(names) {
    const input = $('#customer-input');
    const list = $('#customer-list');
    const toggle = $('#customer-toggle');
    if (!input || !list) return;
    const known = names.slice();
    if (input.value && !known.some(n => norm(n) === norm(input.value))) input.value = '';
    let active = -1;
    let shown = [];
    const renderList = () => {
      const q = norm(input.value);
      shown = known.filter(n => !q || norm(n).includes(q));
      active = -1;
      list.innerHTML = shown.length
        ? shown.map((n, i) => `<button type="button" class="combo-item" data-combo-index="${i}">${esc(n)}</button>`).join('')
        : '<div class="combo-empty">没有匹配的客户</div>';
      list.querySelectorAll('[data-combo-index]').forEach(btn => {
        btn.addEventListener('mousedown', ev => { ev.preventDefault(); pick(Number(btn.dataset.comboIndex)); });
      });
    };
    const open = () => { renderList(); list.hidden = false; };
    const close = () => { list.hidden = true; active = -1; };
    const pick = i => {
      const name = shown[i];
      if (!name) return;
      input.value = name;
      close();
      input.focus();
    };
    const highlight = () => {
      const items = [...list.querySelectorAll('.combo-item')];
      items.forEach((el, i) => el.classList.toggle('active', i === active));
      if (items[active]) items[active].scrollIntoView({ block: 'nearest' });
    };
    input.addEventListener('focus', open);
    input.addEventListener('click', open);
    input.addEventListener('input', open);
    toggle && toggle.addEventListener('click', ev => { ev.preventDefault(); list.hidden ? (input.focus(), open()) : close(); });
    input.addEventListener('keydown', ev => {
      if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
        if (list.hidden) { open(); return; }
        ev.preventDefault();
        if (!shown.length) return;
        active = ev.key === 'ArrowDown' ? Math.min(active + 1, shown.length - 1) : Math.max(active - 1, 0);
        highlight();
      } else if (ev.key === 'Enter') {
        if (!list.hidden && active >= 0) { ev.preventDefault(); pick(active); }
      } else if (ev.key === 'Escape') {
        if (!list.hidden) { ev.stopPropagation(); close(); }
      }
    });
    document.addEventListener('mousedown', ev => {
      if (!ev.target.closest('.combo')) close();
    });
  }
  const QUOTE_END_DEFAULT = '2030-12-31';
  const QUOTE_START_DEFAULT = '2025-01-01';
  // 旧数据里没有开始日期的报价：「最早」改成实际日期。
  function quoteStartFallback(list, i) {
    const next = list[i + 1];
    const m = next && String(next.from || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) {
      const d = new Date(+m[1] - 1, +m[2] - 1, +m[3]);
      const p = n => String(n).padStart(2, '0');
      return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
    }
    return QUOTE_START_DEFAULT;
  }
  // 某个客户在某商品上的全部价格记录，按生效日期升序；from 为空表示「最早」。
  function prevDateKey(iso) {
    const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) return '';
    const d = new Date(+m[1], +m[2] - 1, +m[3]);
    d.setDate(d.getDate() - 1);
    const p = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
  }
  function quoteEntries(product, customerName) {
    if (!product || !Array.isArray(product.quotes)) return [];
    return product.quotes
      .filter(q => norm(q.customer) === norm(customerName))
      .sort((a, b) => String(a.from || '').localeCompare(String(b.from || '')));
  }
  // 取在 dateKey 当天生效的那条价格；dateKey 为空时取最新一条。带 to 的条目只在区间内生效，未填 to 按默认截止 2030-12-31。
  function quoteHit(product, customerName, dateKey) {
    const list = quoteEntries(product, customerName);
    if (!list.length) return null;
    const day = String(dateKey || '');
    if (!day) return list[list.length - 1] || null;
    let hit = null;
    for (const q of list) {
      const from = String(q.from || '');
      const to = String(q.to || QUOTE_END_DEFAULT);
      if ((!from || from <= day) && (!to || day <= to)) hit = q;
    }
    return hit || null;
  }
  function quotePrice(product, customerName, dateKey) {
    const hit = quoteHit(product, customerName, dateKey);
    if (!hit) return null;
    const n = Number(hit.price);
    return Number.isFinite(n) ? n : null;
  }
  // 写入一条价格：同客户 + 同开始日期视为覆盖；to 为空表示长期有效。
  function setQuote(product, customerName, price, from, to) {
    if (!Array.isArray(product.quotes)) product.quotes = [];
    const day = String(from || '');
    const end = String(to || '');
    const hit = product.quotes.find(q => norm(q.customer) === norm(customerName) && String(q.from || '') === day);
    if (hit) {
      hit.price = price;
      if (end) hit.to = end; else delete hit.to;
    } else {
      const entry = { customer: customerName, price, from: day };
      if (end) entry.to = end;
      product.quotes.push(entry);
    }
    product.quotesInit = true;
  }
  // 供应商供价（一件代发价）同样按生效日期留档：product.costHistory = [{ price, from }]
  function costEntries(product) {
    return (product && Array.isArray(product.costHistory) ? product.costHistory : [])
      .slice()
      .sort((a, b) => String(a.from || '').localeCompare(String(b.from || '')));
  }
  function costHit(product, dateKey) {
    const list = costEntries(product);
    if (!list.length) return null;
    const day = String(dateKey || '');
    let hit = null;
    for (const c of list) {
      const from = String(c.from || '');
      if (!day || !from || from <= day) hit = c;
    }
    return hit || null;
  }
  function costPrice(product, dateKey) {
    const hit = costHit(product, dateKey);
    if (!hit) return null;
    const n = Number(hit.price);
    return Number.isFinite(n) ? n : null;
  }
  function setCost(product, price, from) {
    if (!Array.isArray(product.costHistory)) product.costHistory = [];
    const n = Math.round(Number(price) * 100) / 100;
    if (!Number.isFinite(n) || n <= 0) return;
    const day = String(from || '');
    const hit = product.costHistory.find(c => String(c.from || '') === day);
    if (hit) hit.price = n; else product.costHistory.push({ price: n, from: day });
    const now = costPrice(product, stamp());
    product.cost = now == null ? n : now;
  }
  // 表单或导入改了 p.cost 之后调用：把变化记成一条生效记录，不覆盖历史。
  function syncCostToday(product) {
    const n = Number(product && product.cost);
    if (!Number.isFinite(n) || n <= 0) return;
    const cur = costPrice(product, stamp());
    if (cur != null && Math.abs(cur - n) < 0.005) return;
    setCost(product, n, costEntries(product).length ? stamp() : '');
  }
  function quoteModal(pid) {
    const p = pById(pid);
    if (!p) return;
    const today = stamp();
    const custs = state.customers.map(c => c.name);
    if (!Array.isArray(p.quotes)) p.quotes = [];
    const hasQuote = name => quoteEntries(p, name).length > 0;
    const rowHtml = name => {
      const price = quotePrice(p, name, today);
      const from = (quoteHit(p, name, today) || {}).from || '';
      const entryCount = quoteEntries(p, name).length;
      const shown = price == null
        ? '<span class="muted">未定价</span>'
        : `¥${reconMoney(price)}${from ? `<small class="muted"> 自 ${esc(from)}</small>` : ''}${entryCount > 1 ? `<small class="muted"> · ${entryCount} 段价格</small>` : ''}`;
      const init = JSON.stringify({ price: price == null ? '' : price, from: today, to: QUOTE_END_DEFAULT });
      return `<tr data-qrow="${esc(name)}" data-init="${esc(init)}"><td>${esc(name)}</td><td class="numeric">${shown}</td><td><input type="number" min="0" step="0.01" data-qprice value="${esc(price == null ? '' : price)}" aria-label="${esc(name)} 价格"></td><td><input type="date" data-qfrom value="${today}" aria-label="${esc(name)} 开始日期"> <span class="muted">~</span> <input type="date" data-qto value="${QUOTE_END_DEFAULT}" aria-label="${esc(name)} 结束日期"></td><td><button type="button" class="text-link" data-qhist>时间段</button> <button type="button" class="text-link danger" data-qdel>移除</button></td></tr>`;
    };
    openModal(`报价单 · ${p.name}`, `
      <p class="muted">勾选客户、填写价格并选择生效区间（开始 ~ 结束；结束日期默认 2030-12-31，可修改）。保存后按订单日期取区间内的价格；要给同一个客户设置多段不同时间段的价格，点该行的「时间段」添加/查看。</p>
      ${custs.length ? `<div class="quote-filter"><input id="q-filter" type="search" placeholder="输入客户名快速筛选，例如 广州" autocomplete="off"><span class="muted" id="q-filter-count">共 ${custs.length} 个客户</span></div><div class="quote-checks">${custs.map(n => `<label class="quote-check"><input type="checkbox" data-qpick="${esc(n)}" ${hasQuote(n) ? 'checked' : ''}><span>${esc(n)}</span></label>`).join('')}</div>` : '<div class="alert info">客户库还没有客户，请先到客户库新增。</div>'}
      <div class="table-wrap" style="margin-top:12px"><table class="data-table quote-table"><thead><tr><th>客户</th><th>当前生效价</th><th>价格（元）</th><th>生效区间（开始 ~ 结束）</th><th>操作</th></tr></thead><tbody id="q-body">
        ${custs.filter(hasQuote).map(n => rowHtml(n)).join('')}
      </tbody></table></div>
      <p class="muted" id="q-empty" style="margin-top:10px;${custs.some(hasQuote) ? 'display:none' : ''}">上面勾选客户后，这里会列出报价行。</p>
    `, `<button class="btn secondary" data-cancel>关闭</button><button class="btn" id="q-save">保存报价</button>`, true);

    const body = $('#q-body');
    const emptyHint = $('#q-empty');
    const refreshEmpty = () => { if (emptyHint) emptyHint.style.display = body.querySelector('tr[data-qrow]') ? 'none' : ''; };
    const bindRow = tr => {
      tr.querySelector('[data-qdel]').onclick = () => {
        const name = tr.dataset.qrow;
        tr.remove();
        const cb = [...document.querySelectorAll('[data-qpick]')].find(c => c.dataset.qpick === name);
        if (cb) cb.checked = false;
        refreshEmpty();
      };
      tr.querySelector('[data-qhist]').onclick = () => quoteHistoryModal(pid, tr.dataset.qrow);
    };
    body.querySelectorAll('tr[data-qrow]').forEach(bindRow);

    $('#q-filter')?.addEventListener('input', e => {
      const q = norm(e.target.value);
      let shown = 0;
      $$('.quote-check').forEach(label => {
        const hit = !q || norm(label.textContent).includes(q);
        label.hidden = !hit;
        if (hit) shown++;
      });
      const cnt = $('#q-filter-count');
      if (cnt) cnt.textContent = q ? `匹配 ${shown} 个客户` : `共 ${state.customers.length} 个客户`;
    });
    $$('[data-qpick]').forEach(cb => cb.onchange = () => {
      const name = cb.dataset.qpick;
      const existing = body.querySelector(`tr[data-qrow="${name.replace(/"/g, '\\"')}"]`);
      if (cb.checked) {
        if (!existing) {
          const tr = document.createElement('tbody');
          tr.innerHTML = rowHtml(name);
          const node = tr.firstElementChild;
          body.appendChild(node);
          bindRow(node);
          node.querySelector('[data-qprice]').focus();
        }
      } else if (existing) {
        existing.remove();
      }
      refreshEmpty();
    });

    $('#q-save').onclick = async () => {
      let added = 0, changed = 0, bad = 0;
      const keep = new Set();
      body.querySelectorAll('tr[data-qrow]').forEach(tr => {
        const name = tr.dataset.qrow;
        keep.add(norm(name));
        const raw = String(tr.querySelector('[data-qprice]').value || '').trim();
        if (raw === '') return;
        const price = Math.round(Number(raw) * 100) / 100;
        if (!Number.isFinite(price) || price < 0) { bad++; return; }
        const from = String(tr.querySelector('[data-qfrom]').value || '').trim() || today;
        const to = String(tr.querySelector('[data-qto]').value || '').trim();
        let init = {};
        try { init = JSON.parse(tr.dataset.init || '{}'); } catch (_) { init = {}; }
        const initPrice = String(init.price == null ? '' : init.price);
        if (raw === initPrice && from === String(init.from || '') && to === String(init.to || '')) return;
        if (to && to < from) { bad++; return; }
        const had = quoteEntries(p, name).length > 0;
        setQuote(p, name, price, from, to);
        had ? changed++ : added++;
      });
      // 取消勾选 / 移除的客户：连同历史一起删掉
      p.quotes = p.quotes.filter(q => keep.has(norm(q.customer)));
      await save(); closeModal(); render();
      const parts = [];
      if (added) parts.push(`新增 ${added} 个价格段`);
      if (changed) parts.push(`更新 ${changed} 段价格`);
      if (bad) parts.push(`${bad} 个区间/价格无效已忽略`);
      toast(parts.length ? `已保存：${parts.join('，')}。` : '没有需要保存的价格变化。');
    };
  }
  function quoteHistoryModal(pid, customerName) {
    const p = pById(pid);
    if (!p) return;
    const list = quoteEntries(p, customerName);
    const rows = list.length
      ? list.map((q, i) => {
          const next = list[i + 1];
          const startVal = q.from || quoteStartFallback(list, i);
          const end = q.to ? esc(q.to) : (next && next.from ? esc(prevDateKey(next.from)) : esc(QUOTE_END_DEFAULT));
          return `<tr><td><input type="date" class="q-period-start" data-qedit-start="${esc(String(q.from || ''))}" value="${esc(startVal)}" aria-label="生效日期"></td><td>${end}</td><td class="numeric">¥${reconMoney(q.price)}</td><td><button type="button" class="text-link danger" data-del-quote="${esc(String(q.from || ''))}">删除</button></td></tr>`;
        }).join('')
      : '<tr><td colspan="4" class="empty-cell">还没有价格记录</td></tr>';
    openModal(`价格时间段 · ${customerName}`, `
      <p class="muted">${esc(p.name)} 给「${esc(customerName)}」的价格时间段。对账时按订单日期取当天所在的区间；生效日期可直接点选修改，修改后自动保存。结束日期默认 2030-12-31。</p>
      <div class="table-wrap"><table class="data-table"><thead><tr><th>生效日期</th><th>截止日期</th><th>价格</th><th>操作</th></tr></thead><tbody>${rows}</tbody></table></div>
      <div class="form-grid" style="margin-top:14px">
        ${field('新价格（元）', 'qhist-price', '', { type: 'number', hint: '例如 58.00' })}
        ${field('开始日期', 'qhist-from', stamp(), { type: 'date', hint: '选择新价格开始的那一天' })}
        ${field('结束日期', 'qhist-to', QUOTE_END_DEFAULT, { type: 'date', hint: '默认 2030-12-31，可修改' })}
      </div>
      <p class="muted">删除某条后，从该日期起会改用上一条价格；这会影响该日期之后重新生成的对账单，请谨慎。</p>
    `, `<button class="btn secondary" id="q-hist-back">返回报价单</button><button class="btn secondary" data-cancel>关闭</button><button class="btn" id="q-hist-add">保存这个时间段</button>`, true);
    $('#q-hist-back').onclick = () => { closeModal(); quoteModal(pid); };
    $('#q-hist-add').onclick = async () => {
      const raw = String($('[name="qhist-price"]').value || '').trim();
      const price = Math.round(Number(raw) * 100) / 100;
      if (!Number.isFinite(price) || price < 0) { toast('请输入有效的新价格。', 'warning'); return; }
      const from = String($('[name="qhist-from"]').value || '').trim();
      if (!from) { toast('请选择开始日期。', 'warning'); return; }
      const to = String($('[name="qhist-to"]').value || '').trim();
      if (to && to < from) { toast('结束日期不能早于开始日期。', 'warning'); return; }
      setQuote(p, customerName, price, from, to);
      await save();
      toast(`已保存：${from}${to ? ' ~ ' + to : ' 起'} ¥${reconMoney(price)}。`);
      quoteHistoryModal(pid, customerName);
    };
    $$('[data-qedit-start]').forEach(inp => inp.onchange = async () => {
      const oldFrom = inp.dataset.qeditStart;
      const newFrom = String(inp.value || '').trim();
      if (!newFrom || newFrom === oldFrom) return;
      const entry = p.quotes.find(q => norm(q.customer) === norm(customerName) && String(q.from || '') === oldFrom);
      if (!entry) return;
      if (p.quotes.some(q => q !== entry && norm(q.customer) === norm(customerName) && String(q.from || '') === newFrom)) {
        toast('该生效日期已有一段价格，请先删除或调整另一段。', 'warning');
        quoteHistoryModal(pid, customerName);
        return;
      }
      entry.from = newFrom;
      await save();
      toast(`生效日期已改为 ${newFrom}。`);
      quoteHistoryModal(pid, customerName);
    });
    $$('[data-del-quote]').forEach(b => b.onclick = async () => {
      const from = b.dataset.delQuote;
      p.quotes = p.quotes.filter(q => !(norm(q.customer) === norm(customerName) && String(q.from || '') === from));
      await save();
      toast('已删除该条价格记录。');
      quoteHistoryModal(pid, customerName);
    });
  }
  function costHistoryModal(pid) {
    const p = pById(pid);
    if (!p) return;
    const list = costEntries(p);
    const rows = list.length
      ? list.map(c => `<tr><td>${c.from ? esc(c.from) : '最早（未标注日期）'}</td><td class="numeric">¥${reconMoney(c.price)}</td><td><button type="button" class="text-link danger" data-del-cost="${esc(String(c.from || ''))}">删除</button></td></tr>`).join('')
      : '<tr><td colspan="3" class="empty-cell">还没有供价记录</td></tr>';
    openModal(`供价历史 · ${p.name}`, `
      <p class="muted">供应商对账按下单日期取当天生效的供价。改价就新增一条，旧月份的对账单不会变。</p>
      <div class="table-wrap"><table class="data-table"><thead><tr><th>生效日期</th><th>一件代发价</th><th>操作</th></tr></thead><tbody>${rows}</tbody></table></div>
      <div class="form-grid" style="margin-top:14px">
        ${field('新供价（元）', 'cost-new', '', { type: 'number', hint: '例如 20.5' })}
        ${field('生效日期', 'cost-from', stamp(), { type: 'date', hint: '默认今天' })}
      </div>
      <p class="muted">删除某条后，从该日期起会改用上一条供价。</p>
    `, `<button class="btn secondary" data-cancel>关闭</button><button class="btn" id="cost-add">保存供价</button>`, true);
    $('#cost-add').onclick = async () => {
      const price = Number($('[name="cost-new"]').value);
      const from = String($('[name="cost-from"]').value || '').trim() || stamp();
      if (!Number.isFinite(price) || price <= 0) { toast('请输入大于 0 的供价。', 'warning'); return; }
      setCost(p, price, from);
      await save();
      toast(`已记录供价 ¥${reconMoney(price)}（自 ${from} 起）。`);
      costHistoryModal(pid);
    };
    $$('[data-del-cost]').forEach(b => b.onclick = async () => {
      const from = b.dataset.delCost;
      p.costHistory = (p.costHistory || []).filter(c => String(c.from || '') !== from);
      const now = costPrice(p, stamp());
      if (now != null) p.cost = now;
      await save();
      toast('已删除该条供价。');
      costHistoryModal(pid);
    });
  }
  const POOL_COMMON = ['no', 'supplier', 'name', 'spec', 'netContent', 'cost', 'suggestPrice', 'internalSku', 'supplierSku', 'barcode', 'status'];
  const poolCell = v => v === '' || v == null ? '<span class="muted">—</span>' : esc(v);
  const poolLink = v => v ? `<a class="text-link" href="${esc(v)}" target="_blank" rel="noopener">链接</a>` : '<span class="muted">—</span>';
  const POOL_COLUMNS = [
    { key: 'no', label: '序号', cell: (p, i) => String(i + 1), cls: 'numeric' },
    { key: 'category', label: '类别', cell: p => poolCell(p.category) },
    { key: 'supplier', label: '供应商名称', cell: (p, i, s) => poolCell(s.name) },
    { key: 'brand', label: '品牌', cell: p => poolCell(p.brand) },
    { key: 'name', label: '品名', cell: p => `<strong>${esc(p.name)}</strong>`, cls: 'product-cell' },
    { key: 'image', label: '图片', cell: p => poolLink(p.image) },
    { key: 'spec', label: '内容物配置', cell: p => poolCell(p.spec) },
    { key: 'netContent', label: '净含量', cell: p => poolCell(p.netContent) },
    { key: 'groupPrice', label: '集采价', cell: p => poolCell(p.groupPrice), cls: 'numeric' },
    { key: 'minQty', label: '集采起订量', cell: p => poolCell(p.minQty), cls: 'numeric' },
    { key: 'cost', label: '一件代发价格', cell: p => poolCell(p.cost), cls: 'numeric' },
    { key: 'suggestPrice', label: '零售价', cell: p => poolCell(p.suggestPrice), cls: 'numeric' },
    { key: 'shipping', label: '快递', cell: p => poolCell(p.shipping) },
    { key: 'taxRate', label: '税率', cell: p => poolCell(p.taxRate) },
    { key: 'taxCode', label: '税收编码', cell: p => poolCell(p.taxCode), cls: 'mono' },
    { key: 'internalSku', label: '内部编码', cell: p => poolCell(p.internalSku), cls: 'mono' },
    { key: 'supplierSku', label: '供应商编码', cell: p => poolCell(p.supplierSku), cls: 'mono' },
    { key: 'barcode', label: '条码', cell: p => poolCell(p.barcode), cls: 'mono' },
    { key: 'shelfLife', label: '保质期', cell: p => poolCell(p.shelfLife) },
    { key: 'origin', label: '产地', cell: p => poolCell(p.origin) },
    { key: 'shipFrom', label: '发货地', cell: p => poolCell(p.shipFrom) },
    { key: 'size', label: '产品尺寸', cell: p => poolCell(p.size) },
    { key: 'remoteExcluded', label: '偏远不发', cell: p => poolCell(p.remoteExcluded || '否') },
    { key: 'link', label: '京东/天猫链接', cell: p => poolLink(p.link) },
    { key: 'payAccount', label: '供应商付款账号', cell: (p, i, s) => poolCell(s.payAccount || s.bankAccount), cls: 'mono' },
    { key: 'bankCode', label: '供应商开户行行号', cell: (p, i, s) => poolCell(s.bankCode), cls: 'mono' },
    { key: 'bankAccount', label: '供应商银行账号', cell: (p, i, s) => poolCell(s.bankAccount), cls: 'mono' },
    { key: 'bankName', label: '供应商银行名称', cell: (p, i, s) => poolCell(s.bankName) },
    { key: 'createdAt', label: '建档时间', cell: p => poolCell((p.createdAt || '').slice(0, 10)) },
    { key: 'status', label: '合作状态', cell: p => poolCell(p.status || '合作中') }
  ];
  function poolColumnKeys() {
    try {
      const saved = localStorage.getItem('orderflow.poolColumns');
      if (saved === 'all') return POOL_COLUMNS.map(c => c.key);
      if (saved) {
        const arr = JSON.parse(saved);
        const valid = arr.filter(k => POOL_COLUMNS.some(c => c.key === k));
        if (valid.length) return valid;
      }
    } catch (_) { }
    return POOL_COMMON.slice();
  }
  function poolColumnLabel() {
    const keys = poolColumnKeys();
    if (keys.length === POOL_COLUMNS.length) return '列：全部';
    if (keys.length === POOL_COMMON.length && POOL_COMMON.every(k => keys.includes(k))) return '列：常用';
    return `列：自定义(${keys.length})`;
  }
  function openColumnPicker() {
    const current = new Set(poolColumnKeys());
    openModal('显示哪些列', `<p class="muted">勾选要在商品表里显示的列；表格列再多都只是展示，导出始终是完整 30 列。</p>`
      + `<div class="col-grid">${POOL_COLUMNS.map(c => `<label class="col-item"><input type="checkbox" value="${c.key}" ${current.has(c.key) ? 'checked' : ''}><span>${c.label}</span></label>`).join('')}</div>`,
      `<button class="btn secondary" data-cancel>取消</button><button class="btn secondary" id="cols-common">常用列</button><button class="btn secondary" id="cols-all">全部列</button><button class="btn" id="cols-apply">应用</button>`, true);
    const boxes = () => [...document.querySelectorAll('#modal-root .col-item input')];
    $('#cols-common').onclick = () => boxes().forEach(b => { b.checked = POOL_COMMON.includes(b.value); });
    $('#cols-all').onclick = () => boxes().forEach(b => { b.checked = true; });
    $('#cols-apply').onclick = () => {
      const keys = boxes().filter(b => b.checked).map(b => b.value);
      if (!keys.length) { toast('至少保留一列。', 'warning'); return; }
      localStorage.setItem('orderflow.poolColumns', keys.length === POOL_COLUMNS.length ? 'all' : JSON.stringify(keys));
      closeModal();
      const box = $('#products-table');
      if (box) box.innerHTML = productsTable();
      bindProductActions();
      const btn = $('#pool-cols');
      if (btn) btn.textContent = poolColumnLabel();
    };
  }
  function productsTable() {
    const ps = visibleProducts();
    const pages = Math.max(1, Math.ceil(ps.length / 40));
    if (productPage > pages) productPage = pages;
    const slice = ps.slice((productPage - 1) * 40, productPage * 40);
    const offset = (productPage - 1) * 40;
    const cols = poolColumnKeys().map(k => POOL_COLUMNS.find(c => c.key === k)).filter(Boolean);
    return `<div class="table-wrap"><table class="data-table pool-table"><thead><tr>${cols.map(c => `<th>${c.label}</th>`).join('')}<th>操作</th></tr></thead><tbody>${slice.map((p, i) => {
      const s = sById(p.supplierId) || {};
      return `<tr>${cols.map(c => `<td class="${c.cls || ''}">${c.cell(p, offset + i, s)}</td>`).join('')}<td><button class="text-link" data-quote-product="${esc(p.id)}">报价单</button> <button class="text-link" data-cost-product="${esc(p.id)}">供价</button> <button class="text-link" data-edit-product="${esc(p.id)}">编辑</button></td></tr>`;
    }).join('') || `<tr><td colspan="${cols.length + 1}" class="empty-cell">没有找到商品，请导入报价单或调整筛选。</td></tr>`}</tbody></table></div><div class="pagination"><span>共 ${ps.length} 个商品 · 每页 40 个</span><div><button class="btn ghost small" data-ppage="${productPage - 1}" ${productPage <= 1 ? 'disabled' : ''}>上一页</button><span>${productPage} / ${pages}</span><button class="btn ghost small" data-ppage="${productPage + 1}" ${productPage >= pages ? 'disabled' : ''}>下一页</button></div></div>`;
  }
  function exportRow(order, product) {
    const sup = sById(product.supplierId);
    return {
      ...order,
      sourceProductName: order.productName,
      productName: product.name,
      internalSku: product.internalSku,
      spec: product.spec,
      unit: product.unit,
      supplierId: product.supplierId,
      supplierName: sup ? sup.name : '',
      supplierSku: product.supplierSku,
      quantity: Number(order.quantity) || order.quantity,
      unitPrice: order.unitPrice === '' ? '' : (Number(order.unitPrice) || order.unitPrice),
      amount: (() => { const q = Number(order.quantity), u = Number(order.unitPrice); return Number.isFinite(q) && Number.isFinite(u) && order.unitPrice !== '' ? Math.round(q * u * 100) / 100 : ''; })(),
      carrier: order.carrier || '',
      trackingNo: order.trackingNo || '',
      postcode: order.postcode || '',
      cod: order.cod || '',
      codAmount: order.codAmount || '',
      buyerMessage: order.buyerMessage || '',
      freight: order.freight || '',
      paidAt: order.paidAt || '',
      paidAmount: order.paidAmount || '',
      productType: order.productType || '',
      erpCode: order.erpCode || order.barcode || '',
      importedAt: (() => { const bt = state.batches.find(x => x.id === order.batchId); if (!bt || !bt.createdAt) return ''; const d = new Date(bt.createdAt); return isNaN(d.getTime()) ? '' : dateKey(d); })(),
      handled: status(order).key === 'ready' ? '是' : '否'
    };
  }
  // 导出时间范围：按批次导入时间过滤（没有批次记录时才退回订单时间）。
  function parseDateTime(text) {
    const s = String(text == null ? '' : text).trim();
    if (!s) return null;
    const m = s.match(/(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
    if (m) {
      const d = new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
      return isNaN(d.getTime()) ? null : d;
    }
    const t = new Date(s);
    return isNaN(t.getTime()) ? null : t;
  }
  function orderTimestamp(o) {
    const own = parseDateTime(o && o.date);
    if (own) return own;
    const b = state.batches.find(x => x.id === o.batchId);
    if (b && b.createdAt) { const t = new Date(b.createdAt); if (!isNaN(t.getTime())) return t; }
    return null;
  }
  function rangeInput(d) {
    if (!d) return '';
    const p = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}`;
  }
  function exportPresetRange(key) {
    const now = new Date();
    const day = (d, h, mi) => new Date(d.getFullYear(), d.getMonth(), d.getDate(), h, mi, 0);
    const monday = new Date(now); monday.setDate(now.getDate() - ((now.getDay() + 6) % 7));
    if (key === 'all') return ['', ''];
    if (key === 'today') return [rangeInput(day(now, 0, 0)), rangeInput(day(now, 23, 59))];
    if (key === 'yesterday') { const y = new Date(now); y.setDate(now.getDate() - 1); return [rangeInput(day(y, 0, 0)), rangeInput(day(y, 23, 59))]; }
    if (key === 'thisWeek') return [rangeInput(day(monday, 0, 0)), rangeInput(day(now, 23, 59))];
    if (key === 'lastWeek') { const a = new Date(monday); a.setDate(a.getDate() - 7); const b = new Date(monday); b.setDate(b.getDate() - 1); return [rangeInput(day(a, 0, 0)), rangeInput(day(b, 23, 59))]; }
    if (key === 'thisMonth') { const a = new Date(now.getFullYear(), now.getMonth(), 1); return [rangeInput(a), rangeInput(day(now, 23, 59))]; }
    if (key === 'lastMonth') { const a = new Date(now.getFullYear(), now.getMonth() - 1, 1); const b = new Date(now.getFullYear(), now.getMonth(), 0); return [rangeInput(a), rangeInput(day(b, 23, 59))]; }
    return ['', ''];
  }
  function applyExportPreset(key) {
    exportPreset = key || 'today';
    const r = exportPresetRange(exportPreset);
    exportFrom = r[0]; exportTo = r[1];
  }
  const EXPORT_PRESETS = [['today', '今天'], ['yesterday', '昨天'], ['thisWeek', '本周'], ['lastWeek', '上周'], ['thisMonth', '本月'], ['lastMonth', '上月'], ['all', '全部'], ['custom', '自定义']];
  function inExportRange(o) {
    if (!exportFrom && !exportTo) return true;
    const batch = state.batches.find(x => x.id === o.batchId);
    let t = null;
    if (batch && batch.createdAt) { const d = new Date(batch.createdAt); if (!isNaN(d.getTime())) t = d; }
    if (!t) t = orderTimestamp(o);
    if (!t) return false;
    const f = exportFrom ? new Date(exportFrom) : null;
    const e = exportTo ? new Date(exportTo) : null;
    if (f && !isNaN(f.getTime()) && t < f) return false;
    if (e && !isNaN(e.getTime()) && t > e) return false;
    return true;
  }
  function ensureExportRange() {
    if (!exportFrom && !exportTo && exportPreset && exportPreset !== 'all' && exportPreset !== 'custom') {
      applyExportPreset(exportPreset);
    }
  }
  function exportScopedRows() {
    ensureExportRange();
    return activeRows().filter(inExportRange);
  }
  function exportRangeLabel() {
    if (exportPreset && exportPreset !== 'custom') return (EXPORT_PRESETS.find(p => p[0] === exportPreset) || [])[1] || '当前范围';
    if (!exportFrom && !exportTo) return '全部时间';
    const f = exportFrom ? exportFrom.replace('T', ' ') : '最早';
    const t = exportTo ? exportTo.replace('T', ' ') : '现在';
    return `${f} ~ ${t}`;
  }
  function exportGroups() {
    const buckets = new Map();
    for (const order of exportScopedRows()) {
      const st = status(order);
      if (st.key !== 'ready' || !st.product) continue;
      const id = st.product.supplierId;
      if (!buckets.has(id)) buckets.set(id, []);
      buckets.get(id).push(exportRow(order, st.product));
    }
    return state.suppliers.map(s => ({ supplier: s, rows: buckets.get(s.id) || [] })).filter(g => g.rows.length);
  }
  function pendingExportCount() {
    return exportScopedRows().filter(r => { const k = status(r).key; return k !== 'ready' && k !== 'excluded'; }).length;
  }
  // 导出弹窗顶部的时间范围：起止时间可精确到分钟，另配快捷范围。
  function exportDateBar() {
    if (!exportFrom && !exportTo && exportPreset !== 'all') applyExportPreset(exportPreset);
    const opts = EXPORT_PRESETS.map(([k, l]) => `<option value="${k}" ${exportPreset === k ? 'selected' : ''}>${l}</option>`).join('');
    const ready = exportGroups().reduce((n, g) => n + g.rows.length, 0);
    return `<div class="toolbar export-date-bar">
      <label class="date-filter"><span>导出时间</span>
        <input type="datetime-local" id="export-from" value="${esc(exportFrom)}" aria-label="开始时间">
        <span class="muted">至</span>
        <input type="datetime-local" id="export-to" value="${esc(exportTo)}" aria-label="结束时间">
      </label>
      <select id="export-preset" aria-label="快捷时间范围">${opts}</select>
      <span class="muted" id="export-note">当前范围：${exportScopedRows().length} 条明细，其中可导出 ${ready} 条</span>
    </div>`;
  }
  function builtinTemplateFor(name) {
    const n = norm(name || '');
    if (!n) return null;
    return BUILTIN_TEMPLATES.find(t => n.includes(norm(t.name)) || norm(t.name).includes(n)) || null;
  }
  function effectiveTemplate(supplier) {
    if (supplier && supplier.template && Array.isArray(supplier.template.columns) && supplier.template.columns.length) return supplier.template;
    return builtinTemplateFor(supplier ? supplier.name : '') || OrderSeed.supplier.template;
  }
  function effectiveTemplateName(supplier) {
    if (supplier && supplier.template && supplier.template.columns && supplier.template.columns.length) return supplier.template.name;
    const b = builtinTemplateFor(supplier ? supplier.name : '');
    return b ? b.name + '（预设）' : '待配置';
  }
  function templateValue(row,col){if(col.field==='constant')return col.fallback||'';if(col.field==='blank')return '';let v=row[col.field];if((v===undefined||v===null||v==='')&&col.field==='buyerNickname')v=row.recipient;return v===undefined||v===null||v===''?col.fallback||'':v;}
  function exportIssues(g){const tpl=effectiveTemplate(g.supplier);if(!tpl?.columns.length)return ['尚未设置格式'];const cols=tpl.columns;const errs=[];for(const c of cols){if(c.field==='orderNo')continue;const n=c.required?g.rows.filter(r=>templateValue(r,c)==='').length:0;if(n)errs.push(`“${c.header}”有 ${n} 条为空`);}return errs;}
  function renderFormatSection(opts){const compact=!!(opts&&opts.compact);const gs=exportGroups();if(!gs.some(g=>g.supplier.id===selectedExport))selectedExport=gs[0]?.supplier.id||'';const g=gs.find(g=>g.supplier.id===selectedExport);const pending=pendingExportCount();const bare=state.suppliers.filter(s=>!effectiveTemplate(s)?.columns?.length);const blankOrder=g?g.rows.filter(r=>!String(r.orderNo||'').trim()).length:0;return `${compact?'':`<div class="format-head"><div><div class="eyebrow">SUPPLIER FORMAT</div><h2>按供应商导出</h2><p class="muted">先给每家供应商配好格式表，再把匹配好的订单按供应商输出。</p></div><div class="intro-actions"><button class="btn ghost small" id="format-manager-2">管理格式</button><button class="btn" id="export-all" ${!gs.length||gs.some(g=>exportIssues(g).length)?'disabled':''}>${icon('download')} 批量导出 ZIP</button></div></div>`}${bare.length?`<div class="alert warning">${icon('shield')}<span>${esc(bare.map(s=>s.name).join('、'))} 还没有格式模板，先点下方「设置格式」配好列顺序。</span></div>`:''}${pending?`<div class="alert info">${icon('clock')}<span>还有 ${pending} 条明细未完成匹配，本次不导出；已匹配的 ${gs.reduce((n,x)=>n+x.rows.length,0)} 条按供应商输出。</span></div>`:''}${!gs.length?`<section class="card"><div class="empty-state">${icon('box')}<h3>还没有可导出的订单</h3><p>导入订单并完成商品匹配后，这里会按供应商分组。</p><button class="btn" data-go="import">前往订单采集与匹配</button></div></section>`:`<div class="export-layout"><aside class="card export-list"><div class="card-header"><h2>供应商分组 <span class="count">${gs.length}</span></h2></div>${gs.map(g=>`<button class="export-group ${g.supplier.id===selectedExport?'active':''}" data-export-group="${esc(g.supplier.id)}"><span class="supplier-avatar">${esc(g.supplier.name[0])}</span><span><strong>${esc(g.supplier.name)}</strong><small>${g.rows.length} 条明细 · ${g.rows.reduce((n,r)=>n+Number(r.quantity),0)} 件</small></span>${icon('arrow')}</button>`).join('')}</aside><section class="card export-preview"><div class="card-header"><div><h2>${esc(g.supplier.name)} · 格式预览</h2><p class="muted">${esc(effectiveTemplateName(g.supplier) === '待配置' ? '尚未设置导单格式' : effectiveTemplateName(g.supplier))}</p></div><div class="intro-actions"><button class="btn secondary small" data-template="${esc(g.supplier.id)}">设置格式</button><button class="btn small" id="export-current" ${exportIssues(g).length?'disabled':''}>${icon('download')} 导出 Excel</button></div></div>${exportIssues(g).length?`<div class="alert warning">${esc(exportIssues(g).join('；'))}</div>`:effectiveTemplate(g.supplier).columns.some(c=>c.field==='buyerNickname'&&!c.required)?'<div class="alert info">源表没有买家昵称时自动填收货人；也可在格式设置里改取固定值。</div>':''}${blankOrder?`<div class="alert info">${icon('clock')}<span>有 ${blankOrder} 条明细没有订单号，该列将留空导出。</span></div>`:''}${templatePreview(g)}<div class="card-body export-summary"><span>${icon('check')} 仅导出本次选中批次的明细，样表原有示例订单不会混入。</span><span>预览前 10 行，完整导出 ${g.rows.length} 条。</span></div></section></div>`}`;}
  function templatePreview(g){const cols=effectiveTemplate(g.supplier).columns||[];return cols.length?`<div class="table-wrap"><table class="data-table"><thead><tr>${cols.map(c=>`<th>${esc(c.header)}</th>`).join('')}</tr></thead><tbody>${g.rows.slice(0,10).map(r=>`<tr>${cols.map(c=>`<td>${esc(templateValue(r,c))}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`:'';}
  function bindView(){
    $('#demo-btn')?.addEventListener('click',loadDemo);
    $('#dropzone')?.addEventListener('click',()=>$('#order-files').click());
    $('#dropzone')?.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();$('#order-files').click();}});
    $('#order-files')?.addEventListener('change',e=>queueFiles(e.target.files));
    const drop=$('#dropzone');if(drop){drop.ondragover=e=>{e.preventDefault();drop.classList.add('dragover');};drop.ondragleave=()=>drop.classList.remove('dragover');drop.ondrop=e=>{e.preventDefault();drop.classList.remove('dragover');queueFiles(e.dataTransfer.files);};}
    $('#format-manager')?.addEventListener('click',openFormatManager);
    $('#open-export')?.addEventListener('click',openExportModal);
    $('#format-manager-2')?.addEventListener('click',openFormatManager);
    $$('[data-scroll]').forEach(b=>b.onclick=()=>{const el=document.getElementById(b.dataset.scroll);if(el)el.scrollIntoView({behavior:'smooth',block:'start'});});
    $$('[data-filter]').forEach(b=>b.onclick=()=>{filter=b.dataset.filter;page=1;render();});
    $('#date-filter')?.addEventListener('change',e=>{dateFilter=e.target.value;page=1;$('#orders-table').innerHTML=orderTable();bindOrderActions();});
    $('#order-search')?.addEventListener('input',e=>{query=e.target.value;page=1;$('#orders-table').innerHTML=orderTable();bindOrderActions();});
    bindOrderActions();
    $('#batches-btn')?.addEventListener('click',manageBatches);
    $('#new-supplier')?.addEventListener('click',()=>supplierModal());
    $('#new-product')?.addEventListener('click',()=>productModal());
    $$('[data-edit-supplier]').forEach(b=>b.onclick=()=>supplierModal(b.dataset.editSupplier));
    bindProductActions();
    $('#product-search')?.addEventListener('input',e=>{query=e.target.value;productPage=1;$('#products-table').innerHTML=productsTable();const badge=$('#product-count');if(badge)badge.textContent=String(visibleProducts().length);bindProductActions();});
    $('#review-candidates')?.addEventListener('click',reviewCandidates);
    bindShipment();
    bindCustomers();
    bindRecon();
    $('#import-quote')?.addEventListener('click',()=>$('#quote-file').click());
    $('#quote-file')?.addEventListener('change',e=>{const f=e.target.files?.[0];e.target.value='';quoteImport(f);});
    $$('[data-supplier-tile]').forEach(t=>{const pick=()=>{supplierFilter=t.dataset.supplierTile;productPage=1;render();};t.addEventListener('click',e=>{if(e.target.closest('[data-edit-supplier]'))return;pick();});t.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();pick();}});});
    $('#pool-cols')?.addEventListener('click',openColumnPicker);
    $('#import-pool-top')?.addEventListener('click',()=>$('#pool-file').click());
    $('#export-pool-top')?.addEventListener('click',()=>guardAsync(exportProductPool));
    $('#export-pool')?.addEventListener('click',()=>guardAsync(exportProductPool));
    $('#import-pool')?.addEventListener('click',()=>$('#pool-file').click());
    $('#pool-file')?.addEventListener('change',e=>{const f=e.target.files&&e.target.files[0];e.target.value='';if(f)poolImport(f);});
    $('#import-catalog')?.addEventListener('click',()=>$('#catalog-file').click());
    $('#catalog-file')?.addEventListener('change',e=>catalogImport(e.target.files[0]));
    $$('[data-template]').forEach(b=>b.onclick=()=>templateModal(b.dataset.template));
    $$('[data-apply-preset]').forEach(b=>b.onclick=async()=>{const sup=sById(b.dataset.applyPreset);const tpl=builtinTemplateFor(sup.name);if(!tpl)return;sup.template=copy(tpl);await save();render();toast(`已套用「${tpl.name}」预设格式。`);});
    $('#load-all-batches')?.addEventListener('click', async () => {
      state.activeBatchIds = (state.batches || []).map(b => b.id);
      await save(); render();
      toast('已把全部历史批次加入本次范围。');
    });
    $('#export-unified')?.addEventListener('click', () => guardAsync(exportUnifiedOrders));
    $('#clear-orders')?.addEventListener('click',()=>confirmDialog('清空全部订单',`将删除 ${state.orders.length} 条明细和 ${state.batches.length} 个批次，供应商库不受影响。`,async()=>{await deleteOrders(state.orders.map(r=>r.id),'订单已清空。');}));
    $$('[data-export-group]').forEach(b=>b.onclick=()=>{selectedExport=b.dataset.exportGroup;render();});
    $('#export-current')?.addEventListener('click',()=>guardAsync(()=>exportOne(exportGroups().find(g=>g.supplier.id===selectedExport))));
    $('#export-all')?.addEventListener('click',()=>guardAsync(exportAll));
  }
  const guardAsync=async fn=>{try{await fn();}catch(e){toast(e.message||'操作失败，请重试。','warning');}};
  function bindOrderActions(){$$('[data-del-order]').forEach(b=>b.onclick=()=>confirmDialog('删除订单明细','确认删除这一条明细？删除后不可恢复。',async()=>{await deleteOrders([b.dataset.delOrder],'已删除 1 条明细。');}));$$('[data-edit-order]').forEach(b=>b.onclick=()=>orderModal(b.dataset.editOrder));$$('[data-page]').forEach(b=>b.onclick=()=>{page=Number(b.dataset.page);$('#orders-table').innerHTML=orderTable();bindOrderActions();});}
  function bindProductActions(){$$('[data-edit-product]').forEach(b=>b.onclick=()=>productModal(b.dataset.editProduct));$$('[data-quote-product]').forEach(b=>b.onclick=()=>quoteModal(b.dataset.quoteProduct));$$('[data-cost-product]').forEach(b=>b.onclick=()=>costHistoryModal(b.dataset.costProduct));$$('[data-ppage]').forEach(b=>b.onclick=()=>{productPage=Number(b.dataset.ppage);$('#products-table').innerHTML=productsTable();bindProductActions();});}
  async function queueFiles(files){if(!files?.length)return;
  if(OrderStore.mode==='cloudbase'&&!cloudBoot.ok){toast('云端数据没有读取成功，先刷新页面再导入，以免数据落到空白工作区。','warning');return;}
  if (OrderStore.mode === 'cloudbase') {
    try {
      const fresh = await OrderStore.load();
      if (fresh && fresh.state) {
        state = fresh.state;
        try { migrateScope(state); } catch (_) {}
        invalidate(); render();
      }
    } catch (e) { console.warn('[OrderFlow] 导入前同步最新数据失败', e); }
  }const list=Array.from(files);if(list.length>30){toast('每次最多导入30个文件。','warning');return;}let failed=0;for(const f of list){try{if(f.size>15*1024*1024)throw Error('文件超过15MB');const ab=await f.arrayBuffer();const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',ab))).map(v=>v.toString(16).padStart(2,'0')).join('');if(state.batches.some(b=>b.hash===hash)||pending.some(p=>p.hash===hash)){toast(`已跳过重复文件：${f.name}`,'warning');continue;}const book=await OrderExcel.read(f);pending.push({book,hash});}catch(e){failed++;toast(`${f.name}：${e.message}`,'warning');}}if(pending.length)nextImport();else if(!failed)toast('所选文件已导入过。','warning');}
  function inferCustomer(name){
    const base = String(name == null ? '' : name).replace(/\.(xlsx|xls|xlsm|csv|tsv|et)$/i, '');
    const t = norm(base);
    if (!t) return '';
    let best = '';
    for (const c of state.customers) {
      const n = norm(c.name);
      if (n && t.includes(n) && n.length > norm(best).length) best = c.name;
    }
    return best;
  }
  function autoMap(headers){
    const out={};
    for(const [key,,baseNames]of FIELDS){
      const extra=(state.fieldAliases&&state.fieldAliases[key])||[];
      const names=[...extra,...baseNames];
      let best=-1,bestScore=0;
      (headers||[]).forEach((h,i)=>{
        const t=norm(h);if(!t)return;
        for(const n of names){
          const na=norm(n);if(!na)continue;
          const single=[...na].length===1; // 单字别名（省/市/区）只接受完全相同，避免吞掉整段地址
          const base=t===na?3:(!single&&t.startsWith(na)?2:(!single&&t.includes(na)?1:0));
          const score=base?base*100+(names.length-names.indexOf(n)):0;
          if(score>bestScore){bestScore=score;best=i;}
        }
      });
      out[key]=best<0?'':String(best);
    }
    return out;
  }
  function nextImport(){if(!pending.length){render();return;}const p=pending[0];const s=p.book.sheets.find(s=>s.rows.length>1)||p.book.sheets[0];const idx=p.book.sheets.indexOf(s);const header=OrderExcel.detectHeader(s.rows);importDraft={...p,sheet:idx,header,customer:inferCustomer(p.book.name),map:{}};showImportModal(true);}
  function showImportModal(reset=false){const d=importDraft,s=d.book.sheets[d.sheet],headers=s.rows[d.header]||[];if(reset){const signature=headers.map(norm).join('|');const auto=autoMap(headers),saved=state.profiles[signature]||{};d.map={};for(const [k] of FIELDS)d.map[k]=(saved[k]===undefined||saved[k]==='')?auto[k]:saved[k];}
    openModal(`确认导入字段 · ${pending.length} 个文件待处理`,`<div class="alert info">${icon('file')} ${esc(d.book.name)} · 请选择来源客户及正确的表头行。客户需先在「客户库」里登记。</div>${d.customer?`<p class="muted form-hint-line">已按文件名自动匹配来源客户：<strong>${esc(d.customer)}</strong>，如有误可直接改。</p>`:state.customers.length?'<p class="muted form-hint-line">文件名里没有匹配到客户，请手动选择；下拉里也没有的话先去「客户库」新增。</p>':`<div class="alert warning">${icon('shield')}<span>客户库还是空的。请先到「客户库」新增客户，再回来上传订单。</span></div>`}<form id="import-form"><div class="form-grid">${(() => { const c=state.customers.map(x=>x.name); return `<div class="field"><label for="customer-input">来源客户</label><div class="combo"><input id="customer-input" name="customerName" autocomplete="nope" spellcheck="false" placeholder="点击选择客户，或输入关键字筛选" value="${esc(d.customer||'')}"><button type="button" class="combo-toggle" id="customer-toggle" aria-label="展开客户列表">${icon('arrow')}</button><div class="combo-list" id="customer-list" hidden></div></div><small class="muted">共 ${c.length} 个客户，可输入关键字筛选</small></div>`; })()}${selectField('工作表','sheet',d.book.sheets.map((s,i)=>[i,`${s.name}（${Math.max(0,s.rows.length-1)} 行）`]),d.sheet)}${field('表头在第几行','header',d.header+1,{type:'number',hint:'选择前20行内的表头'})}<div class="field"><span>预计读取</span><div class="read-count">${Math.max(0,s.rows.length-d.header-1)} 行数据</div></div></div>${(() => { const fa=state.fieldAliases||{}; const chips=Object.entries(fa).flatMap(([k,v])=>(v||[]).map(n=>{const label=(FIELDS.find(x=>x[0]===k)||[])[1]||k;return `<span class="cm-chip"><strong>${esc(n)}</strong> → ${esc(label)}<button type="button" data-cm-del="${esc(k)}|${esc(n)}" aria-label="删除">×</button></span>`;}));return `<details class="custom-map"><summary>自定义字段匹配规则<span class="muted">把来源表里的某个列名认成指定字段，例如「网单编号 → 订单号」</span></summary><div class="cm-body">${chips.length?`<div class="cm-chips">${chips.join('')}</div>`:'<p class="muted">还没有自定义规则。</p>'}<div class="cm-add"><select id="cm-field">${FIELDS.map(([k,l])=>`<option value="${k}">${esc(l)}</option>`).join('')}</select><input id="cm-names" placeholder="列名，多个用逗号分隔，如：网单编号,外部单号"><button type="button" class="btn secondary small" id="cm-add">添加规则</button></div><small class="muted">添加后，来源表里出现这些列名时会自动映射到该字段，下次导入继续有效。</small></div></details>`; })()}<h3 class="section-label">来源字段对应关系</h3><div class="form-grid">${FIELDS.map(([key,label])=>selectField(label,'map-'+key,[['','不读取 / 未提供'],...headers.map((h,i)=>[String(i),`${String.fromCharCode(65+Math.floor(i/26)-1).replace('@','')}${String.fromCharCode(65+i%26)} · ${h||'空白列'}`])],d.map[key]??'')).join('')}</div><div class="alert warning">“订单商品编号”是订单明细 ID。商品映射请使用“客户商品编码”或商品名称与规格。</div><h3 class="section-label">来源预览（前2行）</h3><div class="table-wrap compact"><table class="data-table"><thead><tr>${headers.map(h=>`<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${s.rows.slice(d.header+1,d.header+3).map(r=>`<tr>${headers.map((_,i)=>`<td>${esc(r[i])}</td>`).join('')}</tr>`).join('')}</tbody></table></div><p id="import-error" class="form-error" role="alert"></p></form>`,`<button class="btn secondary" id="skip-import">跳过此文件</button><button class="btn" id="confirm-import">确认导入并匹配</button>`,true);
    const capture=()=>{const el=$('#customer-input')||$('[name=customer]');d.customer=String(el&&el.value||'').trim();FIELDS.forEach(([k])=>d.map[k]=$(`[name="map-${k}"]`).value);};
    $('[name=sheet]').onchange=e=>{capture();d.sheet=Number(e.target.value);d.header=OrderExcel.detectHeader(d.book.sheets[d.sheet].rows);showImportModal(true);};
    $('[name=header]').onchange=e=>{capture();const n=Number(e.target.value);if(!Number.isInteger(n)||n<1||n>Math.min(20,s.rows.length)){toast('请输入有效表头行（1至20）。','warning');e.target.value=d.header+1;return;}d.header=n-1;showImportModal(true);};
    attachCustomerPicker(state.customers.map(c=>c.name));
    $('#cm-add')?.addEventListener('click', async () => {
      const field = $('#cm-field').value;
      const raw = String($('#cm-names').value || '').trim();
      if (!raw) { toast('请填写要识别的列名。', 'warning'); return; }
      const names = raw.split(/[,，、;；\s]+/).map(x => x.trim()).filter(Boolean);
      const list = state.fieldAliases[field] || (state.fieldAliases[field] = []);
      let added = 0;
      for (const n of names) { if (!list.some(x => norm(x) === norm(n))) { list.push(n); added++; } }
      if (!added) { toast('这些列名已经在规则里了。', 'warning'); return; }
      await save();
      showImportModal(true);
      toast(`已添加 ${added} 条匹配规则，已重新识别。`);
    });
    $$('[data-cm-del]').forEach(b => b.onclick = async () => {
      const [field, name] = b.dataset.cmDel.split('|');
      const list = state.fieldAliases[field] || [];
      state.fieldAliases[field] = list.filter(x => norm(x) !== norm(name));
      if (!state.fieldAliases[field].length) delete state.fieldAliases[field];
      await save();
      showImportModal(true);
      toast('已删除该规则。');
    });
    $('#skip-import').onclick=()=>{pending.shift();closeModal();nextImport();};
    $('#confirm-import').onclick=async()=>{capture();if(window.OrderStore&&OrderStore.pushSnapshot){try{OrderStore.pushSnapshot(copy(state));}catch(e){}}if(!d.customer){$('#import-error').textContent=state.customers.length?'请选择来源客户。':'客户库里还没有客户，请先到「客户库」新增客户，再回来上传订单。';return;}
      if(!state.customers.some(c=>norm(c.name)===norm(d.customer))){$('#import-error').textContent='客户库里没有「'+d.customer+'」，请先到客户库新增，或从下拉里选择已有客户。';return;}if(d.map.productName===''){ $('#import-error').textContent='请至少指定商品名称字段。';return;}if(d.map.sourceSku!==''&&norm(headers[Number(d.map.sourceSku)])===norm('订单商品编号')){$('#import-error').textContent='订单商品编号不能作为稳定商品编码，请改选或留空。';return;}
      const batchId=uid(),orders=[],get=(r,k)=>d.map[k]===''?'':String(r[Number(d.map[k])]??'').trim();
      s.rows.slice(d.header+1).forEach((raw,idx)=>{if(!raw.some(v=>String(v??'').trim()))return;if(headers.every((h,i)=>String(h??'')===String(raw[i]??'')))return;const row={id:uid(),batchId,customer:d.customer,sourceFile:d.book.name,sourceSheet:s.name,sourceRow:d.header+idx+2,excluded:false,manual:false,productId:''};for(const[k]of FIELDS)row[k]=get(raw,k);if(!String(row.sourceSpec||'').trim()){const sp=splitNameSpec(row.productName);if(sp.spec){row.sourceSpec=sp.spec;row.productName=sp.name;}}
    if(!String(row.buyerNickname||'').trim())row.buyerNickname=String(row.recipient||'').trim();row.phone=normalizePhone(row.phone);row.address=[row.province,row.city,row.district,row.address].filter(Boolean).join('');row.quantity=row.quantity===''?'':Number(row.quantity.replace(/,/g,''));if(!Number.isFinite(row.quantity))row.quantity='';if(/^\d{5}(\.\d+)?$/.test(String(row.date||'').trim()))row.date=excelSerialText(row.date);row.raw=Object.fromEntries(headers.map((h,i)=>[String(h||`列${i+1}`),String(raw[i]??'')]));const existing=[...state.orders,...orders].find(o=>!o.excluded&&duplicateKey(o)===duplicateKey(row));if(existing&&row.orderNo)row.duplicateOf=existing.id;orders.push(row);});
      if(!orders.length){$('#import-error').textContent='所选表头下没有可导入的数据。';return;}if(state.orders.length+orders.length>30000){$('#import-error').textContent='工作区最多保留30,000行，请先备份并清理旧批次。';return;}
      ensureCustomer(d.customer);state.orders.push(...orders);state.batches.push({id:batchId,name:d.book.name,hash:d.hash,customer:d.customer,createdAt:new Date().toISOString(),rowCount:orders.length,sheetName:s.name,headers:headers.map(h=>String(h==null?'':h))});includeNewBatch(batchId);state.profiles[headers.map(norm).join('|')]=copy(d.map);invalidate();history(`导入 ${orders.length} 行：${d.book.name}`);await save();pending.shift();closeModal();toast(`已导入 ${orders.length} 条订单明细。`);nextImport();};
  }
  function duplicateKey(r){return [norm(r.customer),String(r.orderNo||''),r.sourceLineId||[norm(r.sourceSku),norm(r.productName),norm(r.sourceSpec),norm(r.recipient),norm(r.phone),norm(r.address)].join('|'),r.duplicateDiscriminator||''].join('::');}
  function resolveDuplicateChoice(row,independent){
    const wasDuplicate=!!row.duplicateOf;
    if(independent)row.duplicateDiscriminator=row.duplicateDiscriminator||uid();else delete row.duplicateDiscriminator;
    if(row.excluded)return;
    const key=duplicateKey(row);
    if(wasDuplicate&&!independent){for(const other of state.orders)if(other.id!==row.id&&duplicateKey(other)===key)other.excluded=true;delete row.duplicateOf;}
    else if(independent)delete row.duplicateOf;
    else{const other=state.orders.find(r=>r.id!==row.id&&!r.excluded&&duplicateKey(r)===key);if(other)row.duplicateOf=other.id;}
  }
  function confusableAlert(product) {
    if (!product) return '';
    const sibs = confusableSiblings(product);
    if (!sibs.length) return '';
    const rows = [product].concat(sibs);
    return `<div class="alert warning confusable-warn"><div>${icon('shield')}<span><strong>「${esc(product.name)}」还有 ${sibs.length} 个同规格、名字很像的商品，请核对编码或 69 码再保存</strong><small>它们规格都是 ${esc(product.spec || '未填')}，只差系列词，选错会发错货。</small></span></div><div class="table-wrap"><table class="data-table"><thead><tr><th>商品</th><th>供应商编码</th><th>69码</th></tr></thead><tbody>${rows.map(x => `<tr><td>${x.id === product.id ? '<strong>当前选择</strong> · ' : ''}${esc(x.name)}</td><td class="mono">${esc(x.supplierSku || '—')}</td><td class="mono">${esc(x.barcode || '—')}</td></tr>`).join('')}</tbody></table></div></div>`;
  }
  function explainMatch(row) {    const bc = normCode(row.barcode) || (isBarcodeLike(row.sourceSku) ? normCode(row.sourceSku) : '');
    const rowName = norm(row.productName), rowSpec = norm(row.sourceSpec);
    const scored = state.products.map(p => {
      const pName = norm(p.name), pSpec = norm(p.spec);
      const specEq = rowSpec && pSpec ? specKey(row.sourceSpec) === specKey(p.spec) : (!rowSpec && !pSpec);
      const nameScore = pName === rowName ? 100 : (pName.includes(rowName) || rowName.includes(pName) ? 85 : Math.round(diceSim(pName, rowName) * 100));
      const bcHit = !!(bc && normCode(p.barcode) && normCode(p.barcode) === bc);
      return { p, nameScore, specEq, bcHit };
    }).sort((a, b) => (b.bcHit - a.bcHit) || (b.specEq - a.specEq) || (b.nameScore - a.nameScore));
    return { bc, top: scored.slice(0, 3) };
  }
  function orderModal(id){const row=state.orders.find(r=>r.id===id);if(!row)return;const s=status(row),p=s.product||suggestion(row);openModal('核对订单与商品映射',`<div class="order-source"><span class="pill neutral">${esc(row.customer)}</span><span>${esc(row.sourceFile)} · ${esc(row.sourceSheet)} 第 ${row.sourceRow} 行</span></div>${s.issues.length?`<div class="alert warning">${esc(s.issues.join('；'))}</div>`:''}${confusableAlert(p)}<form id="order-form"><div class="form-grid">${field('订单号（可空）','orderNo',row.orderNo)}${field('客户名称','customer',row.customer,{required:true})}${field('来源商品名称','productName',row.productName,{required:true,full:true})}${field('来源规格','sourceSpec',row.sourceSpec)}${field('客户商品编码','sourceSku',row.sourceSku)}${selectField('确认对应的标准商品及供应商','productId',[['','请选择商品'],...state.products.map(p=>[p.id,`${sById(p.supplierId)?.name} · ${p.supplierSku} · ${p.name}`])],p?.id||'',true)}${!s.product?(()=>{const ex=explainMatch(row);const reasons=[];if(ex.bc)reasons.push(`条码 <code>${esc(ex.bc)}</code> 在商品库里没有唯一对应`);if(row.sourceSpec)reasons.push(`来源规格「${esc(row.sourceSpec)}」需与商品规格完全一致`);if(!row.sourceSpec)reasons.push('来源表没有规格，只能靠名称判断');const nearExact=ex.top.find(t=>t.nameScore>=100&&!String(t.p.spec||'').trim());if(nearExact)reasons.push(`商品库里「${esc(nearExact.p.name)}」的规格是空的，补上规格后即可自动匹配`);reasons.push('即使品名完全一致，规格也必须一致才会自动匹配');const tk=nameTokens(row.productName);if(tk.length)reasons.push('订单名里有「'+esc(tk.join('、'))+'」，商品名里没有（或反过来）就不会自动匹配');
        return `<div class="field full match-debug"><div class="match-debug-head">${icon('search')} ${s.issues.some(x=>x.includes('多个商品'))?'匹配到多个商品，请人工确认':'为什么没有自动匹配'}</div><ul>${reasons.map(r=>`<li>${r}</li>`).join('')}</ul><table class="data-table"><thead><tr><th>候选商品</th><th>名称相似度</th><th>规格</th></tr></thead><tbody>${ex.top.map(t=>`<tr><td>${esc(t.p.name)}<small class="muted"> · ${esc(sById(t.p.supplierId)?.name || '—')}</small></td><td class="numeric">${t.nameScore}%</td><td>${t.specEq?'<span class="pill success">一致</span>':`<span class="pill warning">不一致</span> <small class="muted">${esc(t.p.spec || '空')}</small>`}</td></tr>`).join('')}</tbody></table></div>`;})():''}<label class="checkbox-row field full"><input type="checkbox" name="remember" checked><span>将此客户的商品名称与规格保存为映射，下次复用</span></label>${field('数量','quantity',row.quantity,{type:'number',required:true})}${field('收货人','recipient',row.recipient,{required:true})}${field('收货电话','phone',row.phone,{required:true})}${field('买家昵称（可空）','buyerNickname',row.buyerNickname)}${field('完整收货地址','address',row.address,{required:true,full:true})}${field('备注','remark',row.remark,{full:true})}<label class="checkbox-row field full"><input type="checkbox" name="excluded" ${row.excluded?'checked':''}><span>排除此行，不参与导出</span></label>${row.duplicateOf||row.duplicateDiscriminator?`<label class="checkbox-row field full"><input type="checkbox" name="independent" ${row.duplicateDiscriminator?'checked':''}><span>作为独立明细保留（确认这不是修订版本）</span></label>`:''}</div>${row.duplicateOf?'<div class="alert warning">这是重复或修订版本。默认保留本行并排除同组其他版本；真实独立订单行请勾选“作为独立明细保留”。</div>':''}<p class="form-error" id="order-error"></p><details><summary>查看原始字段</summary><div class="raw-grid">${Object.entries(row.raw||{}).map(([k,v])=>`<div><strong>${esc(k)}</strong><span>${esc(v)}</span></div>`).join('')}</div></details></form>`,`<button class="btn secondary" data-cancel>取消</button><button class="btn danger" id="delete-order">删除明细</button><button class="btn" id="save-order">保存并重新检查</button>`,true);
        $('#delete-order')?.addEventListener('click',()=>confirmDialog('删除订单明细','确认删除这一条明细？删除后不可恢复。',async()=>{closeModal();await deleteOrders([row.id],'已删除 1 条明细。');}));
$('#save-order').onclick=async()=>{const f=new FormData($('#order-form'));const product=pById(f.get('productId'));const excluded=f.has('excluded');if(!excluded&&!product){$('#order-error').textContent='请选择标准商品，或将本行排除。';return;}const keys=['orderNo','customer','productName','sourceSpec','sourceSku','recipient','phone','buyerNickname','address','remark'];keys.forEach(k=>row[k]=String(f.get(k)||'').trim());if(!row.buyerNickname)row.buyerNickname=row.recipient;row.phone=normalizePhone(row.phone);ensureCustomer(row.customer);row.quantity=Number(f.get('quantity'));row.excluded=excluded;row.productId=product?.id||'';row.manual=!!product;delete row.exportedAt;
      resolveDuplicateChoice(row,f.has('independent'));
      if(product&&!excluded&&row.productName){const auto=matchProducts({customer:row.customer,productName:row.productName,sourceSpec:row.sourceSpec,sourceSku:row.sourceSku,barcode:row.barcode});if(!auto.product||auto.product.id!==product.id){const alias={customer:row.customer,name:row.productName,spec:row.sourceSpec,code:''};if(!product.aliases.some(a=>norm(a.customer)===norm(alias.customer)&&norm(a.name)===norm(alias.name)&&norm(a.spec||'')===norm(alias.spec||'')))product.aliases.push(alias);}}
      refreshBatchExportFlags();invalidate();history('确认订单映射与字段');await save();closeModal();render();toast('已保存，匹配状态已更新。');};
  }
  function supplierModal(id){const s=copy(sById(id)||{id:uid(),name:'',contact:'',phone:'',note:'',template:null,bankName:'',bankCode:'',bankAccount:'',payAccount:''});openModal(id?'编辑供应商':'新增供应商',`<form id="supplier-form"><div class="form-grid">${field('供应商名称','name',s.name,{required:true,full:true})}${field('联系人','contact',s.contact)}${field('联系电话','phone',s.phone)}${field('供应商银行名称','bankName',s.bankName||'')}${field('供应商开户行行号','bankCode',s.bankCode||'')}${field('供应商银行账号','bankAccount',s.bankAccount||'')}${field('供应商付款账号','payAccount',s.payAccount||'',{hint:'默认与银行账号相同'})}${field('备注 / 供应商主体信息','note',s.note,{textarea:true,full:true})}</div><p id="supplier-error" class="form-error"></p></form>`,`<button class="btn secondary" data-cancel>取消</button>${id?'<button class="btn danger" id="delete-supplier">删除供应商</button>':''}<button class="btn" id="save-supplier">保存供应商</button>`);
    $('#save-supplier').onclick=async()=>{const f=new FormData($('#supplier-form'));for(const[k,v]of f)s[k]=v.trim();if(!s.name){$('#supplier-error').textContent='请输入供应商名称。';return;}if(state.suppliers.some(x=>x.id!==s.id&&norm(x.name)===norm(s.name))){$('#supplier-error').textContent='供应商名称已存在。';return;}const idx=state.suppliers.findIndex(x=>x.id===s.id);idx<0?state.suppliers.push(s):state.suppliers.splice(idx,1,s);invalidate();await save();closeModal();render();toast('供应商已保存。');};
    $('#delete-supplier')?.addEventListener('click',()=>{const owned=state.products.filter(p=>p.supplierId===s.id),ids=new Set(owned.map(p=>p.id));confirmDialog('删除供应商',owned.length?`“${s.name}”下有 ${owned.length} 个商品，会一并删除；已引用这些商品的订单明细需要重新映射。`:`确认删除“${s.name}”？`,async()=>{state.suppliers=state.suppliers.filter(x=>x.id!==s.id);state.products=state.products.filter(p=>p.supplierId!==s.id);state.recharges=state.recharges.filter(r=>(r.kind||'customer')!=='supplier'||norm(r.name||r.customer||'')!==norm(s.name));state.orders.forEach(r=>{if(ids.has(r.productId)){r.productId='';r.manual=false;}});if(supplierFilter===s.id)supplierFilter='all';if(selectedExport===s.id)selectedExport='';invalidate();await save();render();toast(owned.length?`已删除供应商及其 ${owned.length} 个商品。`:'已删除供应商。');});});
  }
  function productModal(id){if(!state.suppliers.length){toast('请先新增供应商。','warning');return;}const p=copy(pById(id)||{id:uid(),internalSku:nextProductSku(),name:'',spec:'',netContent:'',image:'',unit:'盒',supplierId:supplierFilter==='all'?state.suppliers[0].id:supplierFilter,supplierSku:'',barcode:'',brand:'',category:'',cost:'',groupPrice:'',broadcastPrice:'',suggestPrice:'',marginOwn:'',marginBroadcast:'',jdPrice:'',link:'',aliases:[],note:'',shipping:'',taxRate:'',taxCode:'',shelfLife:'',origin:'',shipFrom:'',size:'',remoteExcluded:'否',status:'合作中',minQty:'',createdAt:''});openModal(id?'编辑标准商品':'新增标准商品',`<form id="product-form"><div class="form-grid">${field('标准商品名称','name',p.name,{required:true,full:true})}${field('内部商品编码','internalSku',p.internalSku,{hint:'留空自动生成，例如 OF-012'})}${field('内容物配置','spec',p.spec,{hint:'例如 40枚/盒'})}${field('净含量','netContent',p.netContent||'',{hint:'例如 200g'})}${field('计量单位','unit',p.unit)}${selectField('供应商','supplierId',state.suppliers.map(s=>[s.id,s.name]),p.supplierId)}${field('供应商商品编码','supplierSku',p.supplierSku,{hint:'留空则与内部编码相同'})}${field('69码 / 条码','barcode',p.barcode||'')}${field('品牌','brand',p.brand||'')}${field('商品品类','category',p.category||'')}${field('保质期','shelfLife',p.shelfLife||'',{hint:'例如 12 个月'})}${field('产地','origin',p.origin||'')}${field('发货地','shipFrom',p.shipFrom||'')}${field('产品尺寸','size',p.size||'',{hint:'例如 20×15×8cm'})}${field('图片链接','image',p.image||'',{full:true})}${field('集采价','groupPrice',p.groupPrice||'',{type:'number'})}${field('集采起订量','minQty',p.minQty||'',{type:'number'})}${field('一件代发价格','cost',p.cost||'',{type:'number',hint:'供应商单件代发价，用于供应商对账'})}${field('广电供价','broadcastPrice',p.broadcastPrice||'',{type:'number'})}${field('零售价','suggestPrice',p.suggestPrice||'',{type:'number'})}${field('定宣毛利（0.2 = 20%）','marginOwn',p.marginOwn||'',{type:'number'})}${field('广电毛利（0.2 = 20%）','marginBroadcast',p.marginBroadcast||'',{type:'number'})}${field('京东价','jdPrice',p.jdPrice||'',{type:'number'})}${field('快递','shipping',p.shipping||'',{hint:'例如 中通/圆通'})}${field('税率','taxRate',p.taxRate||'',{hint:'例如 13%'})}${field('税收编码','taxCode',p.taxCode||'')}${selectField('偏远不发','remoteExcluded',[['否','否'],['是','是']],p.remoteExcluded||'否')}${selectField('合作状态','status',[['合作中','合作中'],['暂停','暂停'],['终止','终止']],p.status||'合作中')}${field('京东/天猫链接','link',p.link||'',{full:true})}${field('新增通用商品别名（每行一个）','newAliases','',{textarea:true,full:true,hint:'精确匹配；不同包装规格请分别建商品。客户专属映射在订单处理时确认。'})}</div><h3 class="section-label">已保存的客户别名</h3><div id="alias-list">${p.aliases.map((a,i)=>`<div class="alias-item"><span><strong>${esc(a.customer||'通用')}</strong> ${esc(a.name||a.code)}<small>${esc(a.spec||'')}</small></span><button type="button" class="text-link" data-remove-alias="${i}">移除</button></div>`).join('')||'<p class="muted">尚无客户别名</p>'}</div><p class="form-error" id="product-error"></p></form>`,`<button class="btn secondary" data-cancel>取消</button>${id?'<button class="btn danger" id="delete-product">删除商品</button>':''}<button class="btn" id="save-product">保存商品</button>`,true);
    $$('[data-remove-alias]').forEach(b=>b.onclick=()=>{p.aliases[Number(b.dataset.removeAlias)]=null;b.closest('.alias-item').remove();});
    $('#save-product').onclick=async()=>{const f=new FormData($('#product-form'));['name','internalSku','spec','unit','supplierId','supplierSku','barcode','brand','category','cost','groupPrice','broadcastPrice','suggestPrice','marginOwn','marginBroadcast','jdPrice','link','netContent','image','shipping','taxRate','taxCode','shelfLife','origin','shipFrom','size','remoteExcluded','status','minQty'].forEach(k=>p[k]=String(f.get(k)||'').trim());if(!p.name){$('#product-error').textContent='请填写商品名称。';return;}if(!p.createdAt)p.createdAt=new Date().toISOString();p.internalSku=p.internalSku||nextProductSku();p.supplierSku=p.supplierSku||p.internalSku;if(state.products.some(x=>x.id!==p.id&&(norm(x.internalSku)===norm(p.internalSku)||x.supplierId===p.supplierId&&x.supplierSku===p.supplierSku))){$('#product-error').textContent='内部编码或同供应商的商品编码已存在。';return;}p.aliases=p.aliases.filter(Boolean);String(f.get('newAliases')||'').split('\n').map(x=>x.trim()).filter(Boolean).forEach(name=>{if(!p.aliases.some(a=>!a.customer&&a.name===name))p.aliases.push({customer:'',name,spec:'',code:''});});const idx=state.products.findIndex(x=>x.id===p.id);idx<0?state.products.push(p):state.products.splice(idx,1,p);syncCostToday(p);invalidate();await save();closeModal();render();toast('商品与映射已保存。');};
    $('#delete-product')?.addEventListener('click',()=>confirmDialog('删除商品',`删除“${p.name}”后，相关订单需要重新映射。`,async()=>{state.products=state.products.filter(x=>x.id!==p.id);invalidate();await save();render();}));
  }
  function reviewCandidates(){const cs=OrderSeed.candidates.filter(c=>pById(c.productId));openModal('确认样表中的商品映射',`<p class="muted">供应商名称取自友本模板。请核对实际供货方及商品款式；勾选后会保存为对应客户的别名。</p>${cs.map((c,i)=>{const p=pById(c.productId);return `<label class="candidate-row"><input type="checkbox" name="candidate" value="${i}" checked><span><small>${esc(c.customer)} · 客户商品名称</small><strong>${esc(c.name)}</strong><span class="mapping-arrow">${icon('arrow')} ${esc(p.name)}</span><small>${esc(sById(p.supplierId)?.name)} · ${esc(p.supplierSku)} · ${esc(c.reason)}</small></span></label>`;}).join('')}`,`<button class="btn secondary" data-cancel>暂不确认</button><button class="btn" id="confirm-candidates">确认所选映射</button>`,true);$('#confirm-candidates').onclick=async()=>{let n=0;$$('[name=candidate]:checked').forEach(el=>{const c=cs[Number(el.value)],p=pById(c.productId);const a={customer:c.customer,name:c.name,spec:'',code:''};const existing=p.aliases.find(x=>x.customer===a.customer&&x.name===a.name);if(existing){existing.spec='';}else{p.aliases.push(a);n++;}});invalidate();await save();closeModal();render();toast(`已确认 ${n} 条新别名映射。`);};}
  async function catalogImport(file){if(!file)return;await guardAsync(async()=>{const book=await OrderExcel.read(file);let selected=book.sheets.findIndex(s=>s.name.includes('商品编码'));if(selected<0)selected=0;let d={sheet:selected,header:OrderExcel.detectHeader(book.sheets[selected].rows)};const show=()=>{const s=book.sheets[d.sheet],hs=s.rows[d.header]||[],choose=terms=>String(hs.findIndex(h=>terms.includes(norm(h))));openModal('导入供应商商品资料',`<div class="alert info">仅导入商品编码与名称，不导入模板内的示例订单。</div><form id="catalog-form"><div class="form-grid">${selectField('供应商','supplier',state.suppliers.map(s=>[s.id,s.name]),state.suppliers[0]?.id)}${selectField('工作表','sheet',book.sheets.map((s,i)=>[i,s.name]),d.sheet)}${field('表头所在行','header',d.header+1,{type:'number'})}${selectField('供应商商品编码列','sku',hs.map((h,i)=>[i,h||`列${i+1}`]),choose(['商品编码','供应商商品编码','sku码','sku']))}${selectField('商品名称列','name',hs.map((h,i)=>[i,h||`列${i+1}`]),choose(['名称','商品名称','产品名称']))}</div><p class="muted">同一供应商已有的商品编码将跳过。预计 ${Math.max(0,s.rows.length-d.header-1)} 行。</p><p class="form-error" id="catalog-error"></p></form>`,`<button class="btn secondary" data-cancel>取消</button><button class="btn" id="save-catalog">导入商品资料</button>`);$('[name=sheet]').onchange=e=>{d.sheet=Number(e.target.value);d.header=OrderExcel.detectHeader(book.sheets[d.sheet].rows);show();};$('[name=header]').onchange=e=>{const n=Number(e.target.value);if(Number.isInteger(n)&&n>0&&n<=Math.min(s.rows.length,20)){d.header=n-1;show();}else toast('请输入1到20之间的有效表头行。','warning');};$('#save-catalog').onclick=async()=>{const f=new FormData($('#catalog-form')),sid=f.get('supplier');let count=0;for(const r of s.rows.slice(d.header+1)){const sku=String(r[Number(f.get('sku'))]||'').trim(),name=String(r[Number(f.get('name'))]||'').trim();if(!sku||!name||state.products.some(p=>p.supplierId===sid&&p.supplierSku===sku))continue;state.products.push({id:uid(),supplierId:sid,supplierSku:sku,name,spec:name.match(/\d+枚(?:\/盒)?/)?.[0]||'',unit:'',internalSku:`OF-${String(state.products.length+1).padStart(3,'0')}`,aliases:[]});count++;}invalidate();await save();closeModal();render();toast(`已导入 ${count} 个新商品，重复编码已跳过。`);};};show();});}
  const QUOTE_FIELDS = [
    ['category', '商品品类', ['商品品类', '品类', '分类', '类别', '类目', '商品分类']],
    ['brand', '品牌', ['品牌', '品牌名称', '商标']],
    ['barcode', '69码 / 条码', ['69码', '条码', '条形码', '商品条码', '国际条码', 'ean13', 'ean', '69条码']],
    ['name', '商品名称', ['商品名称', '产品名称', '品名', '名称', '货品名称', '商品']],
    ['supplierSku', '商品编码', ['商品编码', '供应商商品编码', '商品编号', '货号', 'sku码', 'sku', '编码']],
    ['groupPrice', '集采价', ['集采价', '集采价格', '集采']],
    ['cost', '供价 / 进货价', ['供价', '供货价', '进货价', '成本价', '采购价', '底价', '一件代发价']],
    ['broadcastPrice', '广电供价', ['广电供价', '广电供货价']],
    ['suggestPrice', '建议售价', ['建议售价', '建议零售价', '零售价', '售价', '指导价']],
    ['marginOwn', '定宣毛利%', ['定宣毛利', '定宣毛利率']],
    ['marginBroadcast', '广电毛利%', ['广电毛利', '广电毛利率']],
    ['jdPrice', '京东价 / 市场价', ['京东价', '京东售价', '市场价', '吊牌价', '划线价']],
    ['link', '商品链接', ['商品京东链接', '商品链接', '链接', '网址', 'url', '天猫链接']],
    ['supplier', '供应商', ['供应商', '供货商', '厂家', '供应方', '供应商名称']],
    ['spec', '规格', ['规格', '规格型号', '包装规格', '净含量']],
    ['unit', '单位', ['单位', '计量单位']]
  ];
  function matchColumn(headers, aliases) {
    let best = -1, bestScore = 0;
    headers.forEach((h, i) => {
      const t = norm(h); if (!t) return;
      for (const a of aliases) {
        const na = norm(a); let s = 0;
        if (t === na) s = 3; else if (t.startsWith(na)) s = 2; else if (t.includes(na)) s = 1;
        if (s > bestScore) { bestScore = s; best = i; }
      }
    });
    return best;
  }
  function quoteAutoMap(headers) {
    const out = {};
    for (const [key, , aliases] of QUOTE_FIELDS) out[key] = matchColumn(headers || [], aliases);
    return out;
  }
  function moneyValue(v) {
    const t = String(v == null ? '' : v).replace(/[¥￥,，\s]/g, '');
    if (!t) return '';
    const m = t.match(/-?\d+(?:\.\d+)?/);
    return m ? String(Number(m[0])) : '';
  }
  function ratioValue(v) {
    const t = String(v == null ? '' : v).replace(/[%％,，\s]/g, '');
    if (!t) return '';
    const n = Number(t);
    if (!Number.isFinite(n)) return '';
    const ratio = Math.abs(n) > 1 ? n / 100 : n;
    return String(Math.round(ratio * 1e6) / 1e6);
  }
  function percentText(v) {
    if (v === '' || v == null) return '';
    const n = Number(v);
    return Number.isFinite(n) ? (n * 100).toFixed(n * 100 % 1 ? 1 : 0) + '%' : String(v);
  }
  function barcodeValue(v) {
    const t = String(v == null ? '' : v).replace(/[\s'"]/g, '').replace(/\.0+$/, '');
    return /^\d{8,14}$/.test(t) ? t : '';
  }
  function quoteRecords(book, sheetIndex, headerIndex, map) {
    const rows = book.sheets[sheetIndex]?.rows || [];
    const get = (row, key) => { const i = map[key]; return i == null || i < 0 ? '' : String(row?.[i] == null ? '' : row[i]).replace(/\s+/g, ' ').trim(); };
    const records = [];
    for (let r = headerIndex + 1; r < rows.length; r++) {
      const row = rows[r]; if (!row) continue;
      const name = get(row, 'name'); if (!name) continue;
      records.push({
        row: r + 1, name,
        category: get(row, 'category'), brand: get(row, 'brand'),
        barcode: barcodeValue(get(row, 'barcode')),
        supplierSku: get(row, 'supplierSku').replace(/\.0+$/, ''),
        groupPrice: moneyValue(get(row, 'groupPrice')), cost: moneyValue(get(row, 'cost')),
        broadcastPrice: moneyValue(get(row, 'broadcastPrice')),
        suggestPrice: moneyValue(get(row, 'suggestPrice')),
        marginOwn: ratioValue(get(row, 'marginOwn')), marginBroadcast: ratioValue(get(row, 'marginBroadcast')),
        jdPrice: moneyValue(get(row, 'jdPrice')), link: get(row, 'link'),
        supplier: get(row, 'supplier'), spec: get(row, 'spec'), unit: get(row, 'unit')
      });
    }
    return records;
  }
  function quoteGroups(records, fallbackName, fallbackDerived) {
    const map = new Map();
    for (const r of records) {
      const named = r.supplier.trim();
      const name = named || fallbackName || '未标注供应商';
      const key = norm(name) || '未标注供应商';
      if (!map.has(key)) map.set(key, { name, derived: !named && !!fallbackDerived, manual: !named && !fallbackDerived, rows: [] });
      map.get(key).rows.push(r);
    }
    return [...map.values()];
  }
  function quoteGroupCards(groups) {
    return groups.map(g => `<div class="quote-group"><span class="supplier-avatar">${esc(g.name.slice(0, 1))}</span><span class="quote-group-body"><strong>${esc(g.name)}${g.derived ? '<i class="tile-flag">品牌推断</i>' : ''}${g.manual ? '<i class="tile-flag">手动指定</i>' : ''}</strong><small>${g.rows.length} 个商品${g.brands.length ? ' · ' + esc(g.brands.slice(0, 4).join('、')) : ''}${g.min != null ? ` · 供价 ¥${g.min}${g.max > g.min ? '–' + g.max : ''}` : ''}</small></span></div>`).join('') || '<p class="muted">没有可导入的商品行。</p>';
  }
  function quoteSummary(groups) {
    return groups.map(g => {
      const brands = [...new Set(g.rows.map(r => r.brand).filter(Boolean))];
      const costs = g.rows.map(r => Number(r.cost)).filter(n => Number.isFinite(n) && n > 0);
      return { ...g, brands, min: costs.length ? Math.min(...costs) : null, max: costs.length ? Math.max(...costs) : null };
    }).sort((a, b) => b.rows.length - a.rows.length);
  }
  async function applyQuote(groups, fileName) {
    let newSuppliers = 0, added = 0, updated = 0;
    const byName = new Map(state.suppliers.map(s => [norm(s.name), s]));
    for (const g of groups) {
      let sup = byName.get(norm(g.name));
      if (!sup) {
        sup = { id: uid(), name: g.name, contact: '', phone: '', note: g.manual ? '报价单供应商列为空，导入时手动指定，请核对供货主体与联系人。' : (g.derived ? '报价单未填写供应商，请补充实际供货主体与联系人。' : '由报价单导入，请补充联系人与结算信息。'), template: null, derived: !!g.derived };
        state.suppliers.push(sup); byName.set(norm(g.name), sup); newSuppliers++;
      } else if (g.derived && !sup.derived) { /* keep an explicitly named supplier as-is */ }
      const owned = state.products.filter(p => p.supplierId === sup.id);
      const usedCodes = new Set(owned.map(p => p.supplierSku).filter(Boolean));
      for (const r of g.rows) {
        const key = r.barcode || r.supplierSku;
        const existing = owned.find(p => norm(p.name) === norm(r.name) && (!key || p.barcode === key || p.supplierSku === key));
        const internalSku = existing?.internalSku || nextProductSku();
        let code = r.supplierSku || r.barcode || existing?.supplierSku || internalSku;
        // One 69码 can legitimately cover a set and a single unit; keep the code unique per supplier.
        if (!existing && usedCodes.has(code)) code = internalSku;
        usedCodes.add(code);
        const payload = {
          name: r.name,
          brand: r.brand || existing?.brand || '',
          category: r.category || existing?.category || '',
          barcode: r.barcode || existing?.barcode || '',
          supplierSku: code,
          groupPrice: r.groupPrice !== '' ? r.groupPrice : (existing?.groupPrice || ''),
          cost: r.cost !== '' ? r.cost : (existing?.cost || ''),
          broadcastPrice: r.broadcastPrice !== '' ? r.broadcastPrice : (existing?.broadcastPrice || ''),
          marginOwn: r.marginOwn !== '' ? r.marginOwn : (existing?.marginOwn || ''),
          marginBroadcast: r.marginBroadcast !== '' ? r.marginBroadcast : (existing?.marginBroadcast || ''),
          suggestPrice: r.suggestPrice !== '' ? r.suggestPrice : (existing?.suggestPrice || ''),
          jdPrice: r.jdPrice !== '' ? r.jdPrice : (existing?.jdPrice || ''),
          link: r.link || existing?.link || '',
          spec: r.spec || existing?.spec || '',
          unit: r.unit || existing?.unit || '',
          sourceFile: fileName
        };
        if (existing) { Object.assign(existing, payload); syncCostToday(existing); updated++; }
        else {
          const created = { id: uid(), internalSku, supplierId: sup.id, aliases: [], note: r.barcode ? '' : '报价单未提供条码，编码为内部占位，请向供应商补齐。', ...payload };
          syncCostToday(created);
          state.products.push(created); owned.push(created);
          added++;
        }
      }
    }
    invalidate(); history(`导入报价单：${fileName}`); await save();
    return { newSuppliers, added, updated };
  }
  async function quoteImport(file) {
    if (!file) return;
    await guardAsync(async () => {
      const book = await OrderExcel.read(file);
      let si = book.sheets.findIndex(s => s.rows.length > 2);
      if (si < 0) si = 0;
      const d = { sheet: si, header: OrderExcel.detectHeader(book.sheets[si].rows), map: {}, fallback: 'skip', manualName: '' };
      d.map = quoteAutoMap(book.sheets[si].rows[d.header]);
      const draw = () => {
        const sheet = book.sheets[d.sheet];
        const headers = sheet.rows[d.header] || [];
        const all = quoteRecords(book, d.sheet, d.header, d.map);
        const blankRows = all.filter(r => !r.supplier.trim()).length;
        const manualName = d.fallback === 'manual' ? d.manualName.trim() : '';
        const skipped = d.fallback === 'skip' ? blankRows : 0;
        const records = d.fallback === 'skip' || (d.fallback === 'manual' && !manualName) ? all.filter(r => r.supplier.trim()) : all;
        const groups = quoteSummary(quoteGroups(records, d.fallback === 'manual' ? manualName : '', d.fallback === 'none'));
        const missing = QUOTE_FIELDS.filter(([k]) => d.map[k] < 0 && ['name', 'supplier'].includes(k)).map(([, label]) => label);
        const unnamed = groups.filter(g => g.derived).reduce((n, g) => n + g.rows.length, 0);
        openModal('导入供应商报价单', `
          <div class="alert info">${icon('file')}<span id="quote-summary-text">已读取 <strong>${esc(file.name)}</strong> · ${book.sheets.length} 个工作表 · 识别 ${records.length} 条商品、${groups.length} 个供应商分组${skipped ? `，跳过 ${skipped} 条供应商为空` : ''}。</span></div>
          <div class="form-grid">
            ${selectField('工作表', 'q-sheet', book.sheets.map((s, i) => [i, `${s.name}（${s.rows.length} 行）`]), d.sheet)}
            ${field('表头所在行', 'q-header', d.header + 1, { type: 'number', hint: '第 1 行起算，通常为 1' })}
            ${selectField('供应商列为空的行', 'q-fallback', [['skip', '跳过，不导入（默认）'], ['manual', '手动指定供应商'], ['none', '归入「未标注供应商」']], d.fallback, true)}${d.fallback==='manual'?field('供应商名称','q-manual',d.manualName,{required:true,hint:'供应商列为空的明细都会归到这一家',full:true}):''}
          </div>
          <h3 class="section-label">列对应关系</h3>
          <div class="map-grid">${QUOTE_FIELDS.map(([k, label]) => `<label class="map-item"><span>${esc(label)}${k === 'name' ? ' *' : ''}</span><select name="q-map-${k}"><option value="-1">不导入</option>${headers.map((h, i) => `<option value="${i}" ${d.map[k] === i ? 'selected' : ''}>${esc(String(h == null || h === '' ? `列${i + 1}` : h).replace(/\s+/g, ' ').slice(0, 24))}</option>`).join('')}</select></label>`).join('')}</div>
          ${missing.length ? `<div class="alert warning">${icon('shield')}<span>未识别到这些列：${esc(missing.join('、'))}。可手动指定，或直接忽略。</span></div>` : ''}
          ${skipped ? `<div class="alert warning">${icon('shield')}<span>有 ${skipped} 条明细的「供应商」为空，按当前设置不会导入；把该列补齐后重新导入即可。</span></div>` : ''}
          ${!skipped && unnamed ? `<div class="alert info">${icon('link')}<span>有 ${unnamed} 条明细的供应商为空，将归入「未标注供应商」；导入后可在供应商卡片上改名或编辑。</span></div>` : ''}${!skipped && d.fallback === 'manual' ? `<div class="alert info">${icon('link')}<span>有 ${blankRows} 条明细的供应商为空，将归入下方手动指定的供应商。</span></div>` : ''}
          <h3 class="section-label" id="quote-group-title">将导入的供应商（${groups.length}）</h3>
          <div class="quote-groups" id="quote-groups">${quoteGroupCards(groups)}</div>
          <p class="muted">同名供应商自动合并；同供应商、同 69码 或同名称的商品会更新价格与链接，不会重复新建。</p>
          <p class="form-error" id="quote-error"></p>
        `, `<button class="btn secondary" data-cancel>取消</button><button class="btn" id="run-quote-import" ${records.length ? '' : 'disabled'}>导入 ${records.length} 个商品 / ${groups.length} 家供应商${skipped ? `（跳过 ${skipped} 行）` : ''}</button>`, true);
        $('[name="q-sheet"]').onchange = e => { d.sheet = Number(e.target.value); d.header = OrderExcel.detectHeader(book.sheets[d.sheet].rows); d.map = quoteAutoMap(book.sheets[d.sheet].rows[d.header]); draw(); };
        $('[name="q-header"]').onchange = e => { const n = Number(e.target.value); if (Number.isInteger(n) && n >= 1 && n <= Math.min(book.sheets[d.sheet].rows.length, 20)) { d.header = n - 1; d.map = quoteAutoMap(book.sheets[d.sheet].rows[d.header]); draw(); } else toast('表头行需在 1 到 20 之间。', 'warning'); };
        $('[name="q-fallback"]').onchange = e => { d.fallback = e.target.value; draw(); };
        $('[name="q-manual"]')?.addEventListener('input', e => {
          d.manualName = e.target.value;
          const all2 = quoteRecords(book, d.sheet, d.header, d.map);
          const manual = d.manualName.trim();
          const recs = manual ? all2 : all2.filter(r => r.supplier.trim());
          const gs = quoteSummary(quoteGroups(recs, manual, false));
          const title = $('#quote-group-title'); if (title) title.textContent = `将导入的供应商（${gs.length}）`;
          const box = $('#quote-groups'); if (box) box.innerHTML = quoteGroupCards(gs);
          const sum = $('#quote-summary-text');
          if (sum) sum.innerHTML = `已读取 <strong>${esc(file.name)}</strong> · ${book.sheets.length} 个工作表 · 识别 ${recs.length} 条商品、${gs.length} 个供应商分组。`;
          const btn = $('#run-quote-import');
          if (btn) { btn.textContent = `导入 ${recs.length} 个商品 / ${gs.length} 家供应商`; btn.disabled = !recs.length; }
        });
        for (const [k] of QUOTE_FIELDS) { const el = $(`[name="q-map-${k}"]`); if (el) el.onchange = e => { d.map[k] = Number(e.target.value); draw(); }; }
        $('#run-quote-import').onclick = () => guardAsync(async () => {
          const all = quoteRecords(book, d.sheet, d.header, d.map);
          const manualEl = $('[name="q-manual"]');
          if (manualEl) d.manualName = manualEl.value.trim();
          if (d.fallback === 'manual' && !d.manualName) { $('#quote-error').textContent = '请填写要归入的供应商名称，或把「供应商列为空的行」改回跳过。'; return; }
          if (d.fallback === 'manual') d.manualName = d.manualName;
          const rows = d.fallback === 'skip' || (d.fallback === 'manual' && !d.manualName) ? all.filter(r => r.supplier.trim()) : all;
          if (!rows.length) { $('#quote-error').textContent = '没有可导入的商品行，请检查列对应关系、表头行或供应商列。'; return; }
          const stat = await applyQuote(quoteSummary(quoteGroups(rows, d.fallback === 'manual' ? d.manualName : '', d.fallback === 'none')), file.name);
          closeModal(); render();
          toast(`已导入 ${stat.added} 个商品${stat.updated ? `，更新 ${stat.updated} 个` : ''}${stat.newSuppliers ? `，新增 ${stat.newSuppliers} 家供应商` : ''}${skipped ? `，跳过 ${skipped} 行` : ''}。`);
        });
      };
      draw();
    });
  }
  const SHIPMENT_FIELDS = [
    ['orderNo', '订单号列', ['订单编号', '订单号', '平台订单号', '订单编码', '订单号码']],
    ['recipient', '收货人', ['收货人', '收件人', '收货人姓名', '收件人姓名', '收货姓名']],
    ['phone', '收货电话', ['收货人号码', '收货人电话', '收货人手机', '收件人电话', '收件人手机', '手机', '手机号', '联系电话', '电话']],
    ['address', '收货地址', ['收货人地址', '收货地址', '详细地址', '收件地址', '地址']],
    ['product', '商品名称', ['商品名称', '产品名称', '品名', '货品名称', '商品']],
    ['carrier', '物流公司', ['物流公司', '快递公司', '承运商', '配送方式']],
    ['tracking', '快递单号', ['快递单号', '运单号', '物流单号', '快递编号', 'tracking', '追踪号']]
  ];
  let shipment = null;
  function shipmentAutoMap(headers) {
    const out = {};
    for (const [key, , aliases] of SHIPMENT_FIELDS) out[key] = matchColumn(headers || [], aliases);
    return out;
  }
  function exportDateOf(r){if(!r.exportedAt)return '';const t=new Date(r.exportedAt);return isNaN(t.getTime())?'':dateKey(t);}
  function shipmentDateOptions(){const m=new Map();for(const r of activeRows()){if(!r.exportedAt)continue;const d=exportDateOf(r);if(d)m.set(d,(m.get(d)||0)+1);}return [...m.entries()].sort((a,b)=>a[0]<b[0]?1:-1);}
  function shipmentOrders() {
    return activeRows().filter(r => !r.excluded && r.exportedAt && String(r.orderNo || '').trim() && inDateFilter(exportDateOf(r), shipmentDate));
  }
  function shipmentMatch(rows, map) {
    const cell = (row, key) => { const i = map[key]; return i == null || i < 0 ? '' : String(row?.[i] ?? '').trim(); };
    const orders = shipmentOrders();
    const byPhoneName = new Map(), byPhone = new Map(), byName = new Map();
    const push = (m, k, v) => { if (!k) return; if (!m.has(k)) m.set(k, []); m.get(k).push(v); };
    for (const o of orders) {
      const phone = normalizePhone(o.phone), name = norm(o.recipient);
      if (phone && name) push(byPhoneName, phone + '|' + name, o);
      if (phone) push(byPhone, phone, o);
      if (name) push(byName, name, o);
    }
    const noKey = v => String(v == null ? '' : v).toUpperCase().replace(/[^0-9A-Z]/g, '');
    const byNo = new Map();
    for (const o of orders) {
      const k = noKey(o.orderNo);
      if (!k) continue;
      if (!byNo.has(k)) byNo.set(k, []);
      byNo.get(k).push(o);
    }
    const uniq = list => { if (!list || !list.length) return null; return new Set(list.map(o => o.id)).size === 1 ? list[0] : null; };
    return rows.map((row, index) => {
      const phone = normalizePhone(cell(row, 'phone'));
      const name = norm(cell(row, 'recipient'));
      const addr = norm(cell(row, 'address'));
      const nearAddr = list => (list || []).filter(o => { const a = norm(o.address); return a && addr && (a.includes(addr) || addr.includes(a)); });
      let hit = null, how = '';
      const orderNoKey = noKey(cell(row, 'orderNo'));
      let noHits = orderNoKey ? byNo.get(orderNoKey) : null;
      if (!noHits && orderNoKey) { const digits = orderNoKey.replace(/[^0-9]/g, ''); if (digits && digits !== orderNoKey) noHits = byNo.get(digits); }
      const tiers = [
        [noHits || null, '订单号'],
        [phone && name ? byPhoneName.get(phone + '|' + name) : null, '电话+收货人'],
        [phone ? byPhone.get(phone) : null, '电话'],
        [name && addr ? nearAddr(byName.get(name)) : null, '收货人+地址'],
        [name ? byName.get(name) : null, '收货人']
      ];
      for (const [list, label] of tiers) { const u = uniq(list); if (u) { hit = u; how = label; break; } }
      return {
        row, index,
        recipient: cell(row, 'recipient'), phone: cell(row, 'phone'), address: cell(row, 'address'),
        product: cell(row, 'product'), tracking: cell(row, 'tracking'), carrier: cell(row, 'carrier'),
        orderNo: hit ? hit.orderNo : '', how: hit ? how : '', orderId: hit ? hit.id : ''
      };
    });
  }
  async function openShipment(file) {
    if (!file) return;
    await guardAsync(async () => {
      const book = await OrderExcel.read(file);
      let si = book.sheets.findIndex(s => s.rows.length > 2);
      if (si < 0) si = 0;
      const d = { sheet: si, header: OrderExcel.detectHeader(book.sheets[si].rows), map: {}, target: 'auto' };
      d.map = shipmentAutoMap(book.sheets[si].rows[d.header]);
      const draw = () => {
        const sheet = book.sheets[d.sheet], headers = sheet.rows[d.header] || [];
        const configured = { ...d.map };
        const targetIndex = configured.orderNo >= 0 ? configured.orderNo : -1;
        openModal('运单回填 · 选择列', `
          <div class="alert info">${icon('file')}<span>已读取 <strong>${esc(file.name)}</strong> · ${book.sheets.length} 个工作表 · ${Math.max(0, sheet.rows.length - d.header - 1)} 行。</span></div>
          <div class="form-grid">
            ${selectField('工作表', 's-sheet', book.sheets.map((s, i) => [i, `${s.name}（${s.rows.length} 行）`]), d.sheet)}
            ${field('表头所在行', 's-header', d.header + 1, { type: 'number', hint: '第 1 行起算' })}
            ${selectField('订单号写到哪一列', 's-target', [...headers.map((h, i) => [String(i), `${String(h || `列${i + 1}`).replace(/\s+/g, ' ').slice(0, 20)}（覆盖该列）`]), ['new', '追加新列「订单号」']], targetIndex >= 0 ? String(targetIndex) : 'new', true)}
          </div>
          <h3 class="section-label">匹配用的列</h3><p class="muted" style="margin:-4px 0 8px">优先按「订单号列」匹配；没有订单号或匹配不到时，再按 电话+收货人 / 收货人+地址 兜底。</p>
          <div class="map-grid">${SHIPMENT_FIELDS.map(([k, label]) => `<label class="map-item"><span>${esc(label)}</span><select name="s-map-${k}"><option value="-1">没有此列</option>${headers.map((h, i) => `<option value="${i}" ${d.map[k] === i ? 'selected' : ''}>${esc(String(h == null || h === '' ? `列${i + 1}` : h).replace(/\s+/g, ' ').slice(0, 24))}</option>`).join('')}</select></label>`).join('')}</div>
          <p class="muted">按「电话+收货人」优先匹配本次批次里已填订单号的明细，其次电话、收货人+地址、收货人；一条对多单时不回填，留给人工核对。</p>
          <p class="form-error" id="shipment-error"></p>
        `, `<button class="btn secondary" data-cancel>取消</button><button class="btn" id="run-shipment">开始匹配</button>`, true);
        $('[name="s-sheet"]').onchange = e => { d.sheet = Number(e.target.value); d.header = OrderExcel.detectHeader(book.sheets[d.sheet].rows); d.map = shipmentAutoMap(book.sheets[d.sheet].rows[d.header]); draw(); };
        $('[name="s-header"]').onchange = e => { const n = Number(e.target.value); if (Number.isInteger(n) && n >= 1 && n <= Math.min(sheet.rows.length, 20)) { d.header = n - 1; d.map = shipmentAutoMap(book.sheets[d.sheet].rows[d.header]); draw(); } };
        for (const [k] of SHIPMENT_FIELDS) { if (k === 'orderNo') continue; const el = $(`[name="s-map-${k}"]`); if (el) el.onchange = e => { d.map[k] = Number(e.target.value); }; }
        $('#run-shipment').onclick = () => guardAsync(async () => {
          const targetVal = $('[name="s-target"]').value;
          const rows = sheet.rows.slice(d.header + 1).filter(r => r && r.some(v => String(v ?? '').trim()));
          if (!rows.length) { $('#shipment-error').textContent = '表头下没有数据行。'; return; }
          const matched = shipmentMatch(rows, d.map);
          shipment = {
            name: file.name, sheetName: sheet.name, header: d.header,
            headers: [...headers],
            rows, matched,
            map: { ...d.map },
            target: targetVal === 'new' ? 'new' : Number(targetVal),
            widths: sheet.widths || [],
            createdAt: new Date().toISOString()
          };
          let filled = 0;
          const byOrder = new Map();
          for (const m of matched) {
            if (!m.orderId) continue;
            if (!byOrder.has(m.orderId)) byOrder.set(m.orderId, { tracks: [], carriers: [] });
            const g = byOrder.get(m.orderId);
            const t = String(m.tracking || '').trim();
            if (t && !g.tracks.some(x => norm(x) === norm(t))) g.tracks.push(t);
            const c = String(m.carrier || '').trim();
            if (c && !g.carriers.includes(c)) g.carriers.push(c);
          }
          for (const [id, g] of byOrder) {
            const order = state.orders.find(o => o.id === id);
            if (!order) continue;
            const all = String(order.trackingNo || '').split(/[；;,\s]+/).map(x => x.trim()).filter(Boolean);
            for (const t of g.tracks) if (!all.some(x => norm(x) === norm(t))) all.push(t);
            const joined = all.join('；');
            if (joined && joined !== order.trackingNo) { order.trackingNo = joined; filled++; }
            if (g.carriers.length) {
              const cs = String(order.carrier || '').split(/[；;,]+/).map(x => x.trim()).filter(Boolean);
              for (const c of g.carriers) if (!cs.includes(c)) cs.push(c);
              if (cs.length) order.carrier = cs.join('；');
            }
          }
if (filled) await save();
          closeModal(); render();
          toast(`已匹配 ${matched.filter(m => m.orderNo).length} / ${matched.length} 行${filled ? `，已回填 ${filled} 个订单（同一订单多行单号会自动合并）` : ''}。`);
        });
      };
      draw();
    });
  }
  function shipmentStats() {
    if (!shipment) return { total: 0, matched: 0, missing: 0 };
    const matched = shipment.matched.filter(m => m.orderNo).length;
    return { total: shipment.matched.length, matched, missing: shipment.matched.length - matched };
  }
  function shipmentPreviewRows() {
    return shipment.matched.slice(0, 20);
  }
  function shipmentPendingSection() {
    const list = shipmentOrders();
    if (!list.length) return '';
    const groups = new Map();
    for (const o of list) {
      const stt = status(o);
      const cust = String(o.customer || '').trim() || '未命名客户';
      if (!groups.has(cust)) groups.set(cust, []);
      groups.get(cust).push({ o, stt });
    }
    const blocks = [...groups.entries()].map(([name, rows]) => {
      const filled = rows.filter(r => String(r.o.trackingNo || '').trim()).length;
      return `<div class="ship-group"><div class="ship-group-head"><span class="ship-group-title"><strong>${esc(name)}</strong><span class="muted">${rows.length} 条 · 已回填 ${filled} · 待回填 ${rows.length - filled}</span></span><button type="button" class="btn ghost small" data-export-customer="${esc(name)}" title="只导出「${esc(name)}」这一家：原表列结构不变，快递单号已回填">${icon('download')} 导出该客户</button></div><div class="table-wrap"><table class="data-table"><thead><tr><th>订单号</th><th>商品</th><th>供应商</th><th>收件人</th><th>电话</th><th>地址</th><th>快递单号</th></tr></thead><tbody>${rows.slice(0, 200).map(({ o, stt }) => `<tr><td class="mono">${esc(o.orderNo)}</td><td class="product-cell">${esc(stt.product ? stt.product.name : o.productName)}</td><td>${esc(stt.product ? (sById(stt.product.supplierId)?.name || '—') : '—')}</td><td>${esc(o.recipient || '—')}</td><td class="mono">${esc(o.phone || '—')}</td><td><span class="addr" title="${esc(o.address || '')}">${esc(shortText(o.address, 12) || '—')}</span></td><td class="mono">${o.trackingNo ? esc(o.trackingNo) : '<span class="muted">待回填</span>'}</td></tr>`).join('')}</tbody></table></div></div>`;
    }).join('');
    return `<section class="card"><div class="card-header"><div><h2>待回填订单 <span class="count">${list.length}</span></h2><p class="muted">按订单来源（客户）分组，只列出当前「导出日期」筛选范围内已导出的订单。</p></div></div><div class="card-body">${blocks}</div></section>`;
  }
  function renderShipment() {
    const st = shipmentStats();
    const hasOrders = shipmentOrders().length > 0;
    return `<div class="page-intro"><div><div class="eyebrow">TRACKING BACKFILL</div><h1>快递回来了，订单号补上</h1><p>流程：客户订单 → 按供应商格式导出 → 供应商返回带快递单号的表 → 在这里导入并匹配回客户订单（同一订单多行单号会合并，用；分隔）→ 导出「客户原表回填」交给客户。默认只看今天导出的订单。</p></div><div class="intro-actions">${(() => { const n = shipmentOrders().filter(o => String(o.trackingNo || '').trim()).length; return `<button class="btn secondary" id="export-customer-ship" ${n ? '' : 'disabled'}>${icon('download')} 按客户汇总（${n}）</button><button class="btn" id="export-origin-ship">${icon('download')} 回填客户原表</button>`; })()}${shipment ? `<button class="btn secondary" id="shipment-reset">重新选择文件</button><button class="btn" id="shipment-download">${icon('download')} 下载回填表</button>` : ''}</div></div>
      ${(() => { const exp = shipmentOrders(); const filled = exp.filter(o => String(o.trackingNo || '').trim()).length; return `<div class="stats-grid">${[['box','已导出订单',exp.length,'按供应商格式导出过的明细'],['check','已回填单号',filled,'订单上已有快递单号'],['clock','待回填',exp.length - filled,'还没写回单号']].map(([ic,l,v,n]) => `<article class="stat-card"><div class="stat-icon blue">${icon(ic)}</div><div><div class="stat-label">${l}</div><div class="stat-value">${v}<span>条</span></div><div class="stat-note">${n}</div></div></article>`).join('')}</div>`; })()}
      ${!hasOrders ? `<div class="alert warning">${icon('shield')}<span>还没有已导出的订单。先到「订单采集与匹配」把订单匹配好，再点「按供应商导出 → 导出 Excel」，导出的明细才会出现在这里。</span></div>` : ''}
      <section class="card"><div class="card-header"><div><h2>上传快递单号表</h2><p class="muted">支持 .xlsx / UTF-8 CSV；原表列结构保持不动，只在订单号列写入值。</p></div><label class="date-filter"><span>导出日期</span><select id="shipment-date"><option value="all">全部（${activeRows().filter(r=>r.exportedAt&&!r.excluded).length}）</option>${DATE_RANGES.map(([k,label])=>`<option value="${k}" ${shipmentDate===k?'selected':''}>${label} ${rangeText(k)}（${activeRows().filter(r=>r.exportedAt&&!r.excluded&&inDateFilter(exportDateOf(r),k)).length}）</option>`).join('')}<option value="----" disabled>──────</option>${shipmentDateOptions().map(([d,n])=>`<option value="${esc(d)}" ${shipmentDate===d?'selected':''}>${esc(d)}（${n}）</option>`).join('')}</select></label></div><div class="card-body"><div class="dropzone compact" id="shipment-drop" tabindex="0" role="button" aria-label="选择或拖入快递单号表"><div class="upload-icon">${icon('upload')}</div><div class="dz-text"><h3>拖入快递单号表，或 <span class="text-link">选择文件</span></h3><p>支持 .xlsx / UTF-8 CSV，单文件不超过 15 MB · <span class="drop-hint">自动识别收货人、电话、地址、快递单号</span></p></div><input id="shipment-file" type="file" accept=".xlsx,.xls,.csv" hidden></div></section>
      ${shipment ? `<section class="card"><div class="card-header"><div><h2>${esc(shipment.name)}</h2><p class="muted">${esc(shipment.sheetName)} · 共 ${st.total} 行 · 匹配 ${st.matched} · 未匹配 ${st.missing}</p></div><div class="intro-actions"><span class="pill ${st.missing ? 'warning' : 'success'}">${st.missing ? `${st.missing} 行未匹配` : '全部匹配'}</span><button class="btn ghost small" id="shipment-remap">调整列对应</button></div></div>
        ${st.missing ? `<div class="alert warning">${icon('shield')}<span>${st.missing} 行没有匹配到订单号，下载后这些行的订单号列会是空的；可在表格里按收货人/电话人工补。</span></div>` : ''}
        <div class="table-wrap"><table class="data-table"><thead><tr><th>收货人</th><th>电话</th><th>快递单号</th><th>商品</th><th>订单号</th><th>匹配依据</th></tr></thead><tbody>${shipmentPreviewRows().map(m => `<tr><td>${esc(m.recipient || '—')}</td><td class="mono">${esc(m.phone || '—')}</td><td class="mono">${esc(m.tracking || '—')}</td><td class="product-cell">${esc(String(m.product || '').slice(0, 30) || '—')}</td><td class="mono">${m.orderNo ? esc(m.orderNo) : '<span class="muted">未匹配</span>'}</td><td>${m.how ? esc(m.how) : '<span class="muted">—</span>'}</td></tr>`).join('')}</tbody></table></div>
        <div class="pagination"><span>预览前 ${shipmentPreviewRows().length} 行，下载包含全部 ${st.total} 行。</span></div></section>` : ''}${shipmentPendingSection()}`;
  }
  function originalSheetRows(batchId, pool) {
    const rows = (Array.isArray(pool) ? pool : shipmentOrders()).filter(o => o.batchId === batchId);
    if (!rows.length) return null;
    const batch = state.batches.find(b => b.id === batchId) || {};
    const first = rows.find(o => o.raw && Object.keys(o.raw).length) || null;
    let headers = Array.isArray(batch.headers) && batch.headers.length ? batch.headers.slice()
      : (first ? Object.keys(first.raw) : []);
    if (!headers.length) headers = ['订单编号', '商品名称', '购买数量', '收货人', '收货人手机号', '收货地址'];
    const trackIdx = headers.findIndex(h => /物流单号|快递单号|运单号|快递编号|运单编号/.test(String(h)));
    const carrierIdx = headers.findIndex(h => /物流公司|快递公司|承运/.test(String(h)));
    const outHeaders = headers.slice();
    if (trackIdx < 0) outHeaders.push('快递单号');
    const data = rows.map(o => {
      const raw = o.raw && Object.keys(o.raw).length ? o.raw : null;
      const cells = outHeaders.map((h, i) => {
        if (i === trackIdx) return String(o.trackingNo || '').trim();
        if (i === carrierIdx) return String(o.carrier || '').trim() || (raw && raw[h] != null ? String(raw[h]) : '');
        if (raw && raw[h] != null) return String(raw[h]);
        return '';
      });
      if (trackIdx < 0) cells[cells.length - 1] = String(o.trackingNo || '').trim();
      return cells;
    });
    return {
      name: batch.name || '订单',
      customer: batch.customer || '',
      sheetName: batch.sheetName || 'Sheet1',
      headers: outHeaders,
      rows: data
    };
  }
  async function exportCustomerOriginals(onlyCustomer) {
    const key = String(onlyCustomer || '').trim();
    const all = shipmentOrders();
    const list = key ? all.filter(o => (String(o.customer || '').trim() || '未命名客户') === key) : all;
    if (!list.length) { toast(key ? `「${key}」在当前「导出日期」范围内没有可导出的订单。` : '当前筛选范围内没有已导出的订单。', 'warning'); return; }
    const batchIds = [...new Set(list.map(o => o.batchId))];
    const sheets = batchIds.map(id => originalSheetRows(id, list)).filter(Boolean);
    if (!sheets.length) { toast('没有可回填的客户原表。', 'warning'); return; }
    const filled = list.filter(o => String(o.trackingNo || '').trim()).length;
    const MIME2 = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    if (sheets.length === 1) {
      const sh = sheets[0];
      const bytes = await OrderExcel.buildWorkbook({ headers: sh.headers, rows: sh.rows, sheetName: sh.sheetName });
      const base = key ? safeName(key) : safeName(String(sh.name).replace(/\.[^.]+$/, ''));
      OrderExcel.downloadBlob(new Blob([bytes], { type: MIME2 }), key ? `${base}_回填_${stamp()}.xlsx` : `${base}_回填.xlsx`);
    } else {
      const zip = new JSZip();
      let i = 0;
      for (const sh of sheets) {
        i++;
        const bytes = await OrderExcel.buildWorkbook({ headers: sh.headers, rows: sh.rows, sheetName: sh.sheetName });
        zip.file(`${String(i).padStart(2, '0')}_${safeName(String(sh.name).replace(/\.[^.]+$/, ''))}_回填.xlsx`, bytes);
      }
      const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
      OrderExcel.downloadBlob(blob, key ? `${safeName(key)}_回填_${stamp()}.zip` : `客户原表回填_${stamp()}.zip`);
    }
    toast(key ? `已导出「${key}」的 ${sheets.length} 张原表，其中 ${filled} 条带快递单号。` : `已导出 ${sheets.length} 张客户原表，其中 ${filled} 条带快递单号。`);
  }
  async function exportShipmentByCustomer() {
    const rows = shipmentOrders().filter(o => String(o.trackingNo || '').trim());
    if (!rows.length) { toast('当前筛选范围内还没有回填过单号的订单。', 'warning'); return; }
    const byCustomer = new Map();
    for (const o of rows) {
      const c = String(o.customer || '').trim() || '未命名客户';
      if (!byCustomer.has(c)) byCustomer.set(c, []);
      byCustomer.get(c).push(o);
    }
    const headers = ['序号', '客户名称', '订单号', '商品名称', '69码', '数量', '收件人', '电话', '详细地址', '物流公司', '快递单号'];
    const zip = new JSZip();
    let idx = 0;
    for (const [name, list] of byCustomer) {
      const data = list.map((o, i) => {
        const stt = status(o);
        const p = stt.product;
        return [i + 1, name, o.orderNo || '', p ? p.name : (o.productName || ''), p ? (p.barcode || '') : '', Number(o.quantity) || o.quantity, o.recipient || '', o.phone || '', o.address || '', o.carrier || '', o.trackingNo || ''];
      });
      const bytes = await OrderExcel.buildWorkbook({ headers, rows: data, sheetName: name.slice(0, 20) || 'Sheet1' });
      idx++;
      zip.file(`${String(idx).padStart(2, '0')}_${safeName(name)}_回填_${stamp()}.xlsx`, bytes);
    }
    const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
    OrderExcel.downloadBlob(blob, `客户回填_${stamp()}.zip`);
    toast(`已按客户导出 ${byCustomer.size} 个文件，共 ${rows.length} 条。`);
  }
  async function exportShipment() {
    if (!shipment) return;
    const headers = [...shipment.headers];
    const append = shipment.target === 'new';
    if (append) headers.push('订单号');
    const rows = shipment.matched.map(m => {
      const cells = shipment.headers.map((h, i) => m.row[i] ?? '');
      if (append) cells.push(m.orderNo || '');
      else cells[shipment.target] = m.orderNo || '';
      return cells;
    });
    const bytes = await OrderExcel.buildWorkbook({
      headers: headers.map((h, i) => String(h || `列${i + 1}`)),
      rows,
      sheetName: shipment.sheetName || 'Sheet1',
      widths: shipment.widths
    });
    OrderExcel.downloadBlob(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${shipment.name.replace(/\.(xlsx|csv)$/i, '')}_回填订单号_${stamp()}.xlsx`);
    toast(`已导出 ${rows.length} 行，其中 ${shipment.matched.filter(m => m.orderNo).length} 行带订单号。`);
  }
  function bindShipment() {
    const drop = $('#shipment-drop');
    $('#shipment-drop')?.addEventListener('click', () => $('#shipment-file').click());
    $('#shipment-drop')?.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); $('#shipment-file').click(); } });
    if (drop) {
      drop.ondragover = e => { e.preventDefault(); drop.classList.add('dragover'); };
      drop.ondragleave = () => drop.classList.remove('dragover');
      drop.ondrop = e => { e.preventDefault(); drop.classList.remove('dragover'); const f = e.dataTransfer.files?.[0]; if (f) openShipment(f); };
    }
    $('#shipment-file')?.addEventListener('change', e => { const f = e.target.files?.[0]; e.target.value = ''; openShipment(f); });
    $('#shipment-download')?.addEventListener('click', () => guardAsync(exportShipment));
    $('#export-customer-ship')?.addEventListener('click',()=>guardAsync(exportShipmentByCustomer));
    $('#export-origin-ship')?.addEventListener('click',()=>guardAsync(exportCustomerOriginals));
    $$('[data-export-customer]').forEach(b=>{b.onclick=()=>guardAsync(()=>exportCustomerOriginals(b.dataset.exportCustomer));});
    $('#shipment-date')?.addEventListener('change',e=>{shipmentDate=e.target.value;render();});
    $('#shipment-reset')?.addEventListener('click', () => { shipment = null; render(); });
    $('#shipment-remap')?.addEventListener('click', () => { toast('重新上传同一份表即可重选列。', 'warning'); $('#shipment-file').click(); });
  }
  function templateModal(sid,override=null){const supplier=sById(sid);if(!supplier)return;const t=copy(override||supplier.template||builtinTemplateFor(supplier.name)||{name:'自定义格式',sheetName:'Sheet1',columns:copy(OrderSeed.supplier.template.columns)});openModal(`${supplier.name} · 格式设置`,`<div class="template-top"><div><strong>${esc(t.name)}</strong><p class="muted">逐列指定导出内容。只读取上传模板的表头，不带入示例订单。</p></div><select id="preset-template" class="preset-select"><option value="-1">套用预设格式…</option>${BUILTIN_TEMPLATES.map((t, i) => `<option value="${i}">${t.name}（${t.columns.length} 列）</option>`).join('')}</select><button class="btn secondary small" id="upload-template">上传格式样表</button><input id="template-file" type="file" accept=".xlsx,.xls,.csv" hidden></div><form id="template-form"><div class="form-grid">${field('格式名称','templateName',t.name,{required:true})}${field('导出工作表名称','sheetName',t.sheetName||'Sheet1',{required:true})}</div><div class="table-wrap"><table class="data-table template-table"><thead><tr><th>输出列名</th><th>取值来源</th><th>缺失时默认值 / 固定值</th><th>必填</th></tr></thead><tbody>${t.columns.map((c,i)=>`<tr><td><input name="header-${i}" value="${esc(c.header)}" aria-label="第${i+1}列名称"></td><td><select name="field-${i}" aria-label="${esc(c.header)}取值来源">${EXPORT_FIELDS.map(([k,l])=>`<option value="${k}" ${k===c.field?'selected':''}>${l}</option>`).join('')}</select></td><td><input name="fallback-${i}" value="${esc(c.fallback||'')}" aria-label="${esc(c.header)}默认值"></td><td><input type="checkbox" name="required-${i}" ${c.required?'checked':''} aria-label="${esc(c.header)}为必填"></td></tr>`).join('')}</tbody></table></div><p class="muted">友本要求的列顺序为：订单号、买家昵称、收货人、详细地址、收货人电话、商品编码、数量。未提供买家昵称时，默认留空。</p><p class="muted">「订单号」允许为空：即使勾选必填，也不会阻止导出，只是该格留空。</p><p class="form-error" id="template-error"></p></form>`,`<button class="btn secondary" data-cancel>取消</button><button class="btn" id="save-template">保存格式</button>`,true);
    $('#preset-template')?.addEventListener('change',e=>{const i=Number(e.target.value);if(i>=0)templateModal(sid,BUILTIN_TEMPLATES[i]);});
    $('#upload-template').onclick=()=>$('#template-file').click();$('#template-file').onchange=e=>guardAsync(async()=>{const file=e.target.files[0];if(!file)return;const book=await OrderExcel.read(file);let si=0,hi=OrderExcel.detectHeader(book.sheets[0].rows);const showPicker=()=>{const sh=book.sheets[si],headers=sh.rows[hi]||[];openModal('选择供应商格式表头',`<div class="form-grid">${selectField('模板工作表','templateSheet',book.sheets.map((s,i)=>[i,s.name]),si)}${field('表头行','templateHeader',hi+1,{type:'number'})}</div><p class="muted">将使用下列 ${headers.length} 列生成新订单文件，表头上方的说明及原有数据行不会复制。</p><div class="template-header-chips">${headers.map(h=>`<span class="pill neutral">${esc(h||'空白列')}</span>`).join('')}</div>`,`<button class="btn secondary" data-cancel>取消</button><button class="btn" id="apply-template">使用这些列</button>`);$('[name=templateSheet]').onchange=e=>{si=Number(e.target.value);hi=OrderExcel.detectHeader(book.sheets[si].rows);showPicker();};$('[name=templateHeader]').onchange=e=>{const n=Number(e.target.value);if(Number.isInteger(n)&&n>0&&n<=Math.min(20,sh.rows.length)){hi=n-1;showPicker();}else toast('请输入有效表头行。','warning');};$('#apply-template').onclick=()=>{if(!headers.length||headers.some(h=>!String(h??'').trim())){toast('表头包含空白列，请选择完整表头或整理模板后再上传。','warning');return;}const cols=headers.map(h=>{const n=norm(h);let field='blank';if(['商品编码','sku码','sku','供应商商品编码'].map(norm).includes(n))field='supplierSku';else{const f=FIELDS.find(([,l,names])=>norm(l)===n||names.some(x=>norm(x)===n));field=f?.[0]||'blank';if(field==='sourceSku')field='supplierSku';}return {header:String(h),field,required:['orderNo','recipient','phone','address','supplierSku','quantity'].includes(field),fallback:''};});templateModal(sid,{name:file.name,sheetName:sh.name,columns:cols,widths:sh.widths||[]});};};showPicker();});
    $('#save-template').onclick=async()=>{const f=new FormData($('#template-form'));const columns=t.columns.map((c,i)=>({header:String(f.get(`header-${i}`)||'').trim(),field:f.get(`field-${i}`),fallback:String(f.get(`fallback-${i}`)||''),required:f.has(`required-${i}`)}));if(columns.some(c=>!c.header)){ $('#template-error').textContent='所有输出列名都不能为空。';return;}if(new Set(columns.map(c=>c.header)).size!==columns.length){$('#template-error').textContent='输出列名不能重复。';return;}if(!f.get('templateName')?.trim()||!f.get('sheetName')?.trim()){$('#template-error').textContent='请填写格式和工作表名称。';return;}if(columns.some(c=>c.required&&c.field==='blank'&&!c.fallback)){$('#template-error').textContent='必填列不能设为留空，请选择取值来源。';return;}supplier.template={name:f.get('templateName').trim(),sheetName:f.get('sheetName').trim(),columns,widths:t.widths};history('更新供应商模板');await save();closeModal();render();toast('格式已保存。');};
  }
  const safeName=s=>s.replace(/[<>:"/\\|?*\x00-\x1f]/g,'_').slice(0,70)||'供应商';
  async function exportBytes(g){const errs=exportIssues(g);if(errs.length)throw Error(errs.join('；'));const t=effectiveTemplate(g.supplier);return OrderExcel.buildWorkbook({headers:t.columns.map(c=>c.header),rows:g.rows.map(r=>t.columns.map(c=>templateValue(r,c))),sheetName:t.sheetName||'Sheet1',widths:t.widths});}
  function pendingExportRows() {
    return exportScopedRows().filter(r => {
      const k = status(r).key;
      return k !== 'ready' && k !== 'excluded';
    });
  }
  function confirmExportIssues() {
    const bad = pendingExportRows();
    if (!bad.length) return Promise.resolve(true);
    const byReason = new Map();
    for (const r of bad) {
      const stt = status(r);
      byReason.set(stt.label, (byReason.get(stt.label) || 0) + 1);
    }
    const scope = exportRangeLabel();
    return new Promise(resolve => {
      openModal('还有订单没匹配', `
        <div class="alert warning">${icon('shield')}<span>${esc(scope)}的订单里还有 <strong>${bad.length}</strong> 条没有匹配完成，直接导出会被跳过。</span></div>
        <div class="table-wrap"><table class="data-table"><thead><tr><th>状态</th><th>条数</th></tr></thead><tbody>
          ${[...byReason.entries()].map(([k, n]) => `<tr><td>${esc(k)}</td><td class="numeric">${n}</td></tr>`).join('')}
        </tbody></table></div>
        <p class="muted">建议先处理这些订单，匹配完成后再导出，避免漏发。</p>
      `, `<button class="btn secondary" id="export-go-match">先去匹配</button><button class="btn danger-ghost" id="export-force">仍然导出</button>`, true);
      $('#export-go-match').onclick = () => { closeModal(); filter = 'pending'; render(); resolve(false); };
      $('#export-force').onclick = () => { closeModal(); resolve(true); };
    });
  }
  async function exportOne(g){if(!g)return;if(!(await confirmExportIssues()))return;const bytes=await exportBytes(g);OrderExcel.downloadBlob(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),`${safeName(g.supplier.name)}_导单_${stamp()}.xlsx`);markExported(g.rows);history(`导出 ${g.supplier.name} ${g.rows.length} 行`);await save();toast('供应商订单已导出。');}
  async function exportAll(){const zip=new JSZip(),gs=exportGroups();if(!gs.length)return;if(!(await confirmExportIssues()))return;for(let i=0;i<gs.length;i++){const g=gs[i],bytes=await exportBytes(g);zip.file(`${String(i+1).padStart(2,'0')}_${safeName(g.supplier.name)}_导单_${stamp()}.xlsx`,bytes);}const blob=await zip.generateAsync({type:'blob',compression:'DEFLATE'});OrderExcel.downloadBlob(blob,`供应商订单_${stamp()}.zip`);markExported(gs.flatMap(g=>g.rows));history(`批量导出 ${gs.length} 家供应商`);await save();toast(`已打包 ${gs.length} 家供应商的订单。`);}
  async function deleteOrders(ids, message) {
    const set = new Set(ids);
    if (!set.size) return;
    state.orders = state.orders.filter(r => !set.has(r.id));
    state.orders.forEach(r => { if (set.has(r.duplicateOf)) delete r.duplicateOf; });
    const alive = new Set(state.orders.map(r => r.batchId));
    state.batches = state.batches.filter(b => alive.has(b.id));
    state.activeBatchIds = state.activeBatchIds.filter(id => alive.has(id));
    invalidate();
    await save();
    render();
    toast(message || '已删除。');
  }
  function manageBatches(){
    openModal('本次处理批次与历史',`<p class="muted">仅勾选的批次参与本次订单检查与供应商导出。导入新文件不会移除旧批次，历史批次会一直保留在本次范围里；需要精简时可在这里取消勾选。</p>${state.batches.map(b=>`<div class="batch-row"><label class="checkbox-row"><input type="checkbox" data-scope-batch="${esc(b.id)}" ${state.activeBatchIds.includes(b.id)?'checked':''}><span><strong>${esc(b.name)}</strong><small>${esc(b.customer)} · ${state.orders.filter(r=>r.batchId===b.id).length} 行 · ${b.exportedAt?'已完整导出':'尚未完整导出'}</small></span></label><button class="btn danger small" data-delete-batch="${esc(b.id)}">删除</button></div>`).join('')}`,`<button class="btn secondary" data-cancel>关闭</button>`,true);
    $$('[data-scope-batch]').forEach(el=>el.onchange=async()=>{const id=el.dataset.scopeBatch;state.activeBatchIds=state.activeBatchIds.filter(bid=>bid!==id);if(el.checked)state.activeBatchIds.push(id);page=1;invalidate();await save();render();});
    $$('[data-delete-batch]').forEach(b=>b.onclick=()=>{const batch=state.batches.find(x=>x.id===b.dataset.deleteBatch);confirmDialog('删除订单批次',`确认删除“${batch.name}”及其订单明细？`,async()=>{const ids=new Set(state.orders.filter(r=>r.batchId===batch.id).map(r=>r.id));state.orders=state.orders.filter(r=>r.batchId!==batch.id);state.orders.forEach(r=>{if(ids.has(r.duplicateOf))delete r.duplicateOf;});state.batches=state.batches.filter(x=>x.id!==batch.id);state.activeBatchIds=state.activeBatchIds.filter(id=>id!==batch.id);invalidate();await save();render();toast('批次已删除。');});});
  }
  async function loadDemo(){if(state.batches.some(b=>b.demo)){toast('演示数据已经载入，可在“管理导入批次”中删除。','warning');return;}const add=async()=>{const id=uid();state.batches.push({id,name:'演示订单（模拟数据）.xlsx',customer:'演示客户',hash:'demo-'+id,demo:true,createdAt:new Date().toISOString()});for(let i=0;i<6;i++){const c=OrderSeed.candidates[i<2?0:i<5?1:2];state.orders.push({id:uid(),batchId:id,customer:c.customer,orderNo:'DEMO-'+String(i+1).padStart(4,'0'),productName:c.name,sourceSku:c.sourceSku||'',sourceSpec:c.customer==='GBH'?'早餐代餐':'',sourceLineId:'demo-'+i,quantity:1,recipient:'模拟收件人'+(i+1),phone:'1380000000'+i,address:'示例省示例市示例区演示路'+(i+1)+'号（模拟地址）',buyerNickname:'',remark:'模拟数据，请勿实际发货',date:stamp(),unitPrice:'',sourceFile:'演示订单（模拟数据）.xlsx',sourceSheet:'模拟数据',sourceRow:i+2,excluded:false,manual:false,raw:{说明:'模拟数据，请勿实际发货'}});}includeNewBatch(id);invalidate();await save();render();toast('已载入6条模拟订单，请确认商品映射。');};if(activeRows().length)confirmDialog('加入演示订单','将新增6条模拟订单，可在批次管理中删除。本次选中的批次会一同参与后续生成。',add);else await add();}
  window.OrderFlow={getState:()=>copy(state),status,summary,findProducts,confusableSiblings,validateBackup,exportIssues,templateValue,UNIFIED,autoMap,activeRows,duplicateKey,mergeOnlyAdditions};
  document.addEventListener('orderflow:members', () => membersModal());
  const boot=()=>{ if (window.OrderAuth && window.OrderAuth.ready) window.OrderAuth.ready.then(() => init()); else init(); };
  document.readyState==='loading'?document.addEventListener('DOMContentLoaded',boot):boot();
})();
