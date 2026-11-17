/* Северная ягода · рабочее место бухгалтера. Проверка счетов по данным кейса. */
(function () {
  'use strict';
  const INITIAL_DATA = window.CASE04_DATA || {items:[], orders:[], approvals:[], rules:[], jury_presets:[], summary:{}};
  let DATA = INITIAL_DATA;
  const $ = id => document.getElementById(id);
  const escapeHtml = str => String(str ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  const formatRub = val => Number(val || 0).toLocaleString('ru-RU',{maximumFractionDigits:2}) + ' ₽';
  const number = val => Number(val || 0).toLocaleString('ru-RU',{maximumFractionDigits:2});
  const icon = name => `<svg class="icon" aria-hidden="true"><use href="#i-${name}"/></svg>`;
  const cleanSupplier = str => String(str || '').replace(/[«»]/g,'');
  const STATUS = {
    READY_TO_PAY:{label:'Готов в реестр',color:'emerald'},
    CRITICAL_REQUISITES:{label:'Реквизиты',color:'rose'},
    DUPLICATE_OR_REPLACED:{label:'Дубликат / версия',color:'amber'},
    PRICE_OR_QTY_UNAPPROVED:{label:'Цена / количество',color:'orange'},
    MATH_ERROR:{label:'Ошибка суммы',color:'purple'},
    NOT_ACCEPTED_YET:{label:'Нет приёмки',color:'blue'},
    INFO_LETTER:{label:'Инфописьмо',color:'slate'},
    NEEDS_REVIEW:{label:'Нужна проверка',color:'slate'}
  };
  const needsAttention = x => !['READY_TO_PAY','INFO_LETTER'].includes(x.status_code);
  let readyItems = [];
  let blockedItems = [];
  let treasurerChecks = {};
  let customXlsxBase64 = null;
  let currentSourceName = 'case04.xlsx';
  let xlsxReview = null;
  const hasXlsxProposal = item => xlsxReview && Object.hasOwn(xlsxReview.proposals, item.id);
  const badge = item => {const s = (item.status_code==='NOT_ACCEPTED_YET' && (item.available_accepted_qty??item.order?.accepted_qty)>0 ? {label:'Частичная приёмка',color:'blue'} : null) || STATUS[item.status_code] || {label:item.status_label || 'Нужна проверка',color:'slate'};return `<span class="status-badge badge-${s.color}" title="${escapeHtml(item.status_label)}">${escapeHtml(s.label)}</span>`;};
  let selectedEmailId = null;
  let statusFilter = 'ALL', reasonFilter = 'ALL', ruleFilter = 'ALL', searchQuery = '', newestFirst = true;
  let currentTab = 'tab-queue';
  let currentJuryResult = null;
  const compactWorkspace = matchMedia('(max-width: 860px)');
  const pageMeta = {
    'tab-queue':['Счета поставщиков','Данные на 16 ноября 2026, 12:00 МСК'],
    'tab-registry':['Платёжный реестр','Проверьте выписку и выгрузите подтверждённые счета для подготовки платежей.'],
    'tab-jury':['Проверить письмо','Сверка счёта с заказом и приёмкой'],
    'tab-reference':['Справочники','Заказы, приёмка и согласования — основания для каждого решения.'],
    'tab-analytics':['Аналитика','Структура очереди, причины расхождений и оценка эффекта пилота.']
  };
  function navigate(id, updateHash = true) {
    if (!pageMeta[id]) id='tab-queue';
    currentTab=id;
    document.querySelectorAll('.nav-tab').forEach(b=>{const active=b.dataset.tab===id;b.classList.toggle('active',active);if(active)b.setAttribute('aria-current','page');else b.removeAttribute('aria-current');});
    document.querySelectorAll('.tab-panel').forEach(p=>{p.classList.toggle('active',p.id===id);p.hidden=p.id!==id;});
    $('pageTitle').textContent=pageMeta[id][0];$('pageDescription').textContent=pageMeta[id][1];
    document.title=pageMeta[id][0]+' — Северная ягода';
    const gotoBtn=document.querySelector('.page-heading [data-goto]');
    if(gotoBtn) gotoBtn.hidden=id==='tab-jury';
    if(updateHash) history.replaceState(null,'','#'+id.replace('tab-',''));
  }
  document.querySelectorAll('.nav-tab').forEach(button => {
    button.title = button.textContent.trim();
    button.addEventListener('click', () => navigate(button.dataset.tab));
  });
  document.querySelectorAll('[data-goto]').forEach(b => b.addEventListener('click', () => {
    navigate(b.dataset.goto);
    if (b.dataset.goto === 'tab-jury') showJuryPane('editor');
    $('main').focus({preventScroll: true});
  }));
  document.querySelector('.skip-link').addEventListener('click', event => {
    event.preventDefault();
    $('main').focus({preventScroll: true});
  });
  window.addEventListener('hashchange',()=>navigate('tab-'+location.hash.slice(1),false));
  function toast(text) {$('appToast').textContent=text;$('appToast').hidden=false;clearTimeout(toast.timer);toast.timer=setTimeout(()=>$('appToast').hidden=true,4000);}

  $('btnToggleSidebar').addEventListener('click', event => {
    const button = event.currentTarget;
    const collapsed = $('appFrame').classList.toggle('sidebar-collapsed');
    const label = collapsed ? 'Развернуть боковую панель' : 'Свернуть боковую панель';
    button.setAttribute('aria-expanded', String(!collapsed));
    button.setAttribute('aria-label', label);
    button.title = label;
  });

  function showQueueList() {
    $('queueSplit').dataset.pane = 'list';
    const selected = $('queueTableBody').querySelector('[aria-current="true"]');
    (selected || $('queueSearchInput')).focus({preventScroll: true});
  }

  document.querySelectorAll('[data-segments]').forEach(control => {
    const buttons = [...control.querySelectorAll('[data-show-pane]')];
    buttons.forEach(button => button.addEventListener('click', () => {
      buttons.forEach(segment => {
        const active = segment === button;
        segment.classList.toggle('active', active);
        segment.setAttribute('aria-pressed', String(active));
        $(segment.dataset.showPane).hidden = !active;
      });
    }));
  });

  // Фильтры и очередь.
  function filteredItems() {
    return DATA.items.filter(x=>{
      if(statusFilter==='ATTENTION'&&!needsAttention(x)) return false;
      if(!['ALL','ATTENTION'].includes(statusFilter)&&x.status_code!==statusFilter)return false;
      if(reasonFilter!=='ALL'&&x.status_code!==reasonFilter)return false;
      if(ruleFilter!=='ALL'&&!(x.triggered_rules||[]).includes(ruleFilter))return false;
      const hay=[x.id,x.sender,x.text,x.order_id,x.raw_invoice_no,x.status_label,x.primary_reason,x.order?.buyer,x.order?.material].join(' ').toLocaleLowerCase('ru');
      return hay.includes(searchQuery.trim().toLocaleLowerCase('ru'));
    }).sort((a,b)=>newestFirst?b.received_at.localeCompare(a.received_at):a.received_at.localeCompare(b.received_at));
  }
  function setStatusFilter(status) {
    statusFilter=status;reasonFilter='ALL';ruleFilter='ALL';$('reasonFilterSelect').value='ALL';
    document.querySelectorAll('#statusFilterPills .pill').forEach(b=>{const active=b.dataset.status===status;b.classList.toggle('active',active);b.setAttribute('aria-pressed',String(active));});
    renderQueue();
  }
  function renderQueue() {
    const filtered=filteredItems();
    if(!filtered.some(x=>x.id===selectedEmailId))selectedEmailId=filtered[0]?.id || null;
    $('queueCount').textContent=filtered.length;
    $('queueResultsLabel').textContent=`Показано ${filtered.length} из ${DATA.items.length} документов${ruleFilter!=='ALL'?' · '+ruleFilter:''}`;
    $('queueEmptyState').hidden=filtered.length>0;
    $('queueTableBody').innerHTML=filtered.map(item=>{
      const name=cleanSupplier(item.supplier_name),initials=name.split(/[\s-]+/).slice(0,2).map(w=>w[0]||'').join('').toUpperCase();
      const tone=[...name].reduce((s,c)=>s+c.charCodeAt(0),0)%5;
      const selected=item.id===selectedEmailId;
      const notes = [item.material_mapping, item.unit_mapping].filter(Boolean).map(mapping =>
        `<span>${escapeHtml(mapping.source)} → ${escapeHtml(mapping.target)}</span>`
      );
      if (hasXlsxProposal(item)) notes.push('<span>Подтвердите поля</span>');
      const matches = notes.length ? `<div class="queue-ai-note">${notes.join('')}</div>` : '';
      return `<tr data-email-id="${escapeHtml(item.id)}" class="${selected?'selected-row':''}"><td><div class="supplier-cell"><span class="supplier-avatar tone-${tone}" aria-hidden="true">${escapeHtml(initials)}</span><div class="supplier-info"><button class="supplier-name" aria-label="Открыть ${escapeHtml(item.id)}, ${escapeHtml(name)}" ${selected?'aria-current="true"':''}>${escapeHtml(name)}</button><div class="document-meta">${escapeHtml(item.id)} <span>·</span> ${item.raw_invoice_no&&item.raw_invoice_no!=='—'?'№ '+escapeHtml(item.raw_invoice_no):'Письмо'} <span>·</span> ${escapeHtml(item.order_id)}</div>${matches}</div></div></td><td>${badge(item)}</td><td class="number-cell"><div class="amount">${item.stated_amount?formatRub(item.stated_amount):'—'}</div><div class="received-date">${escapeHtml(item.received_at)}</div></td><td>${icon('chevron')}</td></tr>`;
    }).join('');
    $('queueTableBody').querySelectorAll('[data-email-id]').forEach(row=>row.addEventListener('click',()=>{
      selectedEmailId=row.dataset.emailId;renderQueue();
      if (compactWorkspace.matches) {
        $('queueSplit').dataset.pane = 'detail';
        $('inspectorPanel').focus({preventScroll: true});
      } else {
        $('queueTableBody').querySelector('[aria-current="true"]')?.focus({preventScroll: true});
      }
    }));
    renderInspector();
  }
  document.querySelectorAll('#statusFilterPills .pill').forEach(b=>b.addEventListener('click',()=>setStatusFilter(b.dataset.status)));
  document.querySelectorAll('[data-quick-filter]').forEach(b=>b.addEventListener('click',()=>{searchQuery='';$('queueSearchInput').value='';setStatusFilter(b.dataset.quickFilter);}));
  $('queueSearchInput').addEventListener('input',e=>{searchQuery=e.target.value;renderQueue();});
  $('reasonFilterSelect').addEventListener('change',e=>{reasonFilter=e.target.value;renderQueue();});
  $('btnSortQueue').addEventListener('click',()=>{newestFirst=!newestFirst;$('btnSortQueue').title=newestFirst?'Сначала новые':'Сначала старые';$('btnSortQueue').setAttribute('aria-label','Сортировать по дате: '+$('btnSortQueue').title.toLowerCase());renderQueue();toast($('btnSortQueue').title+' документы');});
  $('btnResetFilters').addEventListener('click',()=>{searchQuery='';$('queueSearchInput').value='';setStatusFilter('ALL');});
  document.addEventListener('keydown', event => {
    if (event.key !== '/' || currentTab !== 'tab-queue' || event.metaKey || event.ctrlKey || event.altKey ||
        /INPUT|TEXTAREA|SELECT/.test(event.target.tagName) || event.target.isContentEditable || $('messageModal').open) return;
    event.preventDefault();
    $('queueSplit').dataset.pane = 'list';
    $('queueSearchInput').focus();
  });

  // Карточка: результат → доказательства → действие.
  function buildCard(item, jury=false) {
    if(!item)return `<div class="inspector-empty">${icon(jury?'spark':'file')}<h3>${jury?'Здесь появится результат':'Выберите документ'}</h3><p>${jury?'Введите письмо и выполните сверку. Результат покажет найденный заказ и причину расхождения.':'Документы, подходящие под фильтры, появятся в очереди слева.'}</p></div>`;
    const ord=item.order, app=item.approval, ready=item.status_code==='READY_TO_PAY',info=item.status_code==='INFO_LETTER',review=item.status_code==='NEEDS_REVIEW';
    const checks=item.rule_checks||[],passed=checks.filter(c=>c.status==='ok').length;
    const calculated=item.raw_qty!=null&&item.raw_price!=null?item.raw_qty*item.raw_price:null;
    const title=ready?'Сверка пройдена':info?'Информация по заказу':review?'Нужна полная проверка':'Обнаружено расхождение';
    let comparison='';
    if(item.status_code==='MATH_ERROR'&&calculated!==null) comparison=`<div class="comparison"><div><span>В счёте</span><strong>${formatRub(item.stated_amount)}</strong></div><div><span>По расчёту</span><strong>${formatRub(calculated)}</strong></div><div class="difference"><span>Разница</span><strong>${item.stated_amount-calculated>0?'+':''}${formatRub(item.stated_amount-calculated)}</strong></div></div>`;
    const checkHtml=checks.map(c=>`<li class="rule-check-item status-${escapeHtml(c.status)}">${icon(c.status==='ok'?'check':'alert')}<div><strong>${escapeHtml(c.rule)}</strong>${escapeHtml(c.detail)}</div></li>`).join('');
    const mappingHtml = [
      ['Сопоставление названия', item.material_mapping],
      ['Сопоставление единицы', item.unit_mapping]
    ].filter(([, mapping]) => mapping).map(([label, mapping]) =>
      `<div class="material-line material-mapping"><strong>${label}</strong><p>«${escapeHtml(mapping.source)}» → «${escapeHtml(mapping.target)}»</p><small>${mapping.method === 'ai' ? 'ИИ и проверка по заказу' : 'Сверка по заказу'} ${escapeHtml(item.order_id)}</small></div>`
    ).join('');
    const backButton = jury ? '' : '<button type="button" class="mobile-back">‹ К списку</button>';
    const nextStep = `<div class="next-step"><div class="next-step-label">Следующий шаг</div><p>${escapeHtml(item.next_step)}</p>${(item.actions||[]).length?`<button type="button" class="btn btn-primary btn-open-draft">${icon('mail')}${ready?'Запросить сверку выписки':'Открыть черновик запроса'}</button>`:''}</div>`;
    return `<div class="inspector-top">${backButton}<span>${jury?'Результат проверки':'Разбор документа'}</span><span class="document-id">${escapeHtml(item.id)}</span></div>
    <div class="inspector-main">
      <div class="inspector-title-row"><h2>${info?'Письмо по заказу':'Счёт № '+escapeHtml(item.raw_invoice_no||'—')}</h2>${badge(item)}</div>
      <div class="inspector-subtitle"><strong>${escapeHtml(cleanSupplier(item.supplier_name))}</strong> · ${escapeHtml(item.received_at)}</div>
      ${info?'':`<div class="invoice-total"><span>Сумма счёта, без НДС</span><strong>${formatRub(item.stated_amount)}</strong></div>`}
      <div class="decision-box ${ready?'decision-ok':info||review?'decision-info':''}"><div class="decision-title">${icon(ready?'check':info||review?'info':'alert')}${title}</div><p>${escapeHtml(item.primary_reason)}</p></div>
      ${comparison}${mappingHtml}${nextStep}
      <details class="detail-disclosure"><summary><span>${icon('grid')}Счёт, заказ и приёмка ${ord?`<span class="disclosure-count">${escapeHtml(ord.order_id)}</span>`:''}</span>${icon('chevron')}</summary>
        ${ord?`<dl class="detail-kv"><dt>Заказ</dt><dd>${escapeHtml(ord.order_id)} от ${escapeHtml(ord.order_date)}</dd><dt>В счёте</dt><dd>${item.converted_qty!=null?number(item.converted_qty)+' '+escapeHtml(item.converted_unit)+' × '+formatRub(item.converted_unit_price):'Нет товарных строк'}</dd><dt>Заказано / принято</dt><dd>${number(ord.ordered_qty)} / ${number(ord.accepted_qty)} ${escapeHtml(ord.unit)}</dd><dt>Цена в заказе</dt><dd>${formatRub(ord.order_price)}</dd><dt>Закупщик</dt><dd>${escapeHtml(ord.buyer)}</dd></dl><div class="material-line">${escapeHtml(ord.material)}</div>`:'<p>Заказ не найден в данных кейса.</p>'}${item.conversion_formula?`<div class="formula-box">Пересчёт фасовки · ${escapeHtml(item.conversion_formula)}</div>`:''}
      </details>
      <details class="detail-disclosure"><summary><span>${icon('mail')}Исходное письмо</span>${icon('chevron')}</summary><div class="email-sender">От: ${escapeHtml(item.sender)}</div><blockquote class="email-quote">${escapeHtml(item.text)}</blockquote></details>
      <details class="detail-disclosure"><summary><span>${icon('check')}Протокол проверки <span class="disclosure-count">${passed} из ${checks.length}</span></span>${icon('chevron')}</summary><ul class="rule-check-list">${checkHtml}</ul><div class="approval-note">${app?`<strong>${escapeHtml(app.approval_id)} · ${escapeHtml(app.status)}</strong><br>${escapeHtml(app.summary||app.change_summary)}${app.signed_by?'<br>Подписал: '+escapeHtml(app.signed_by):''}`:'Допсоглашений по заказу нет. Применяются условия заказа.'}</div></details>
    </div>`;
  }
  function renderInspector() {
    const item = DATA.items.find(x => x.id === selectedEmailId);
    const panel = $('inspectorPanel');
    const preservePosition = panel.dataset.emailId === item?.id;
    const position = preservePosition ? panel.scrollTop : 0;
    panel.dataset.emailId = item?.id ?? '';
    panel.innerHTML = buildCard(item);
    panel.querySelector('.mobile-back')?.addEventListener('click', showQueueList);
    panel.scrollTop = position;
    bindDraft(panel, item);
    if (!item || !hasXlsxProposal(item)) return;
    const proposal = xlsxReview.proposals[item.id];
    panel.querySelector('.decision-box').insertAdjacentHTML('afterend', `
      <section class="ai-proposal" aria-labelledby="xlsxProposalTitle">
        <h3 id="xlsxProposalTitle">Подтвердите поля из письма</h3>
        <p>Сверьте предложенные значения с исходным письмом и подтвердите их для повторной сверки счёта.</p>
        <dl>${aiFieldsMarkup(proposal.fields)}</dl>
        <button type="button" class="btn btn-primary" id="btnConfirmXlsxFields" ${xlsxReview.pending ? 'disabled' : ''}>Подтвердить и сверить</button>
      </section>`);
    $('btnConfirmXlsxFields').addEventListener('click', () => runXlsxReview(item.id));
  }
  function bindDraft(container,item){container.querySelectorAll('.btn-open-draft').forEach(b=>b.addEventListener('click',()=>openActionModal(item.actions[0])));}
  function openActionModal(action){if(!action)return;$('modalRecipientRole').textContent=`${action.recipient_role} · ${action.rule_ref}`;$('modalRecipientName').textContent=action.recipient_name;$('modalSubject').textContent=action.subject;$('modalBodyText').textContent=action.body;$('copyConfirmToast').textContent='';$('messageModal').showModal();}
  $('messageModal').addEventListener('click',e=>{if(e.target!==$('messageModal'))return;const r=e.target.getBoundingClientRect();if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)e.target.close();});
  $('btnCopyMessage').addEventListener('click',async()=>{const text=`Тема: ${$('modalSubject').textContent}\n\n${$('modalBodyText').textContent}`;try{await navigator.clipboard.writeText(text);$('copyConfirmToast').textContent='Тема и текст скопированы';}catch{const range=document.createRange();range.selectNodeContents($('modalBodyText'));const selection=window.getSelection();selection.removeAllRanges();selection.addRange(range);$('copyConfirmToast').textContent='Не удалось скопировать автоматически. Текст выделен — нажмите ⌘C или Ctrl+C.';}});

  // Реестр. Подтверждения не подставляются за казначея.
  function renderRegistry(){
    $('registryTotalLabel').textContent=formatRub(readyItems.reduce((s,x)=>s+x.payable_amount,0));
    $('registryIntroText').textContent=`${readyItems.length} счетов прошли сверку с заказом и приёмкой. Перед выгрузкой подтвердите, что они ещё не оплачены.`;
    $('blockedCount').textContent=blockedItems.length;
    $('registryTableBody').innerHTML=readyItems.map(x=>`<tr><th scope="row">${escapeHtml(x.id)}<span class="table-sub">Счёт № ${escapeHtml(x.raw_invoice_no)}</span></th><td><strong>${escapeHtml(cleanSupplier(x.supplier_name))}</strong><span class="table-sub">${escapeHtml(x.order?.material)}</span></td><td>${escapeHtml(x.order_id)}<span class="table-sub">${escapeHtml(x.approval?.approval_id||'Условия заказа')}</span></td><td>${number(x.order?.accepted_qty)} ${escapeHtml(x.order?.unit)}<span class="table-sub">${escapeHtml(x.order?.last_acceptance_date)}</span></td><td class="number-cell">${formatRub(x.payable_amount)}</td><td><label class="check-label"><input type="checkbox" data-check-id="${escapeHtml(x.id)}" ${treasurerChecks[x.id]?'checked':''}><span>Не оплачен ранее<span class="table-sub">${escapeHtml(x.id)} · проверено по выписке</span></span></label></td></tr>`).join('');
    $('registryTableBody').querySelectorAll('[data-check-id]').forEach(el=>el.addEventListener('change',()=>{treasurerChecks[el.dataset.checkId]=el.checked;updateTreasurerTotals();}));
    $('blockedTableBody').innerHTML=blockedItems.map(x=>`<tr><th scope="row">${escapeHtml(x.id)}<span class="table-sub">№ ${escapeHtml(x.raw_invoice_no)} · ${escapeHtml(x.order_id)}</span></th><td>${escapeHtml(cleanSupplier(x.supplier_name))}</td><td>${badge(x)}<span class="table-sub">${escapeHtml(x.primary_reason)}</span></td><td class="number-cell">${formatRub(x.prevented_risk)}</td><td>${x.actions?.length?`<button class="btn btn-sm" data-draft-id="${escapeHtml(x.id)}">${icon('mail')}Запрос</button>`:'Архив'}</td></tr>`).join('');
    $('blockedTableBody').querySelectorAll('[data-draft-id]').forEach(b=>b.addEventListener('click',()=>openActionModal(DATA.items.find(x=>x.id===b.dataset.draftId).actions[0])));updateTreasurerTotals();
  }
  function updateTreasurerTotals(){const checked=readyItems.filter(x=>treasurerChecks[x.id]);$('treasurerVerifiedTotal').textContent=`${formatRub(checked.reduce((s,x)=>s+x.payable_amount,0))} · ${checked.length} из ${readyItems.length}`;$('btnExportRegistry').disabled=!checked.length||Boolean(xlsxReview?.pending);}

  // Новое письмо и примеры для демонстрации.
  const aiDemo = {
    sender: '«Пакетная линия», invoice@paketline.example',
    received_at: '16.11 14:25',
    text: 'Счёт 215 по заказу ЗП-13: пакет для ягод 500 г. Отгрузили 4000 шутка. За каждую — 4 рубля. К оплате — 16 000 рублей.'
  };
  const presetTitles=['Исправленный счёт','Заказ без номера и фасовка','Скрытый дубликат','Смена реквизитов','Ошибка суммы в рулонах'];
  $('juryPresetSelect').innerHTML += (DATA.jury_presets||[]).map((p,i)=>`<option value="${i}">${i+1}. ${escapeHtml(presetTitles[i]||p.title)}</option>`).join('');
  $('juryPresetSelect').add(new Option('ИИ: «ленточка» вместо «лента»', 'ai-material'));
  $('juryPresetSelect').add(new Option('ИИ: опечатка в единице измерения', 'ai-demo'));
  const juryInputs = ['juryPresetSelect', 'jurySenderInput', 'juryDateInput', 'juryTextInput'];
  const online = location.protocol !== 'file:';
  let aiProposal = null;
  let juryBusy = false;

  function showJuryPane(pane) {
    $('jurySplit').dataset.pane = pane;
    for (const [id, active] of [['btnJuryEditor', pane === 'editor'], ['btnJuryResult', pane === 'result']]) {
      $(id).classList.toggle('active', active);
      $(id).setAttribute('aria-pressed', String(active));
    }
  }
  $('btnJuryEditor').addEventListener('click', () => showJuryPane('editor'));
  $('btnJuryResult').addEventListener('click', () => showJuryPane('result'));

  function aiFieldsMarkup(fields) {
    return Object.values(fields).map(({label, value, source}) => {
      const suggestion = source === value ? escapeHtml(value) : `«${escapeHtml(source)}» → ${escapeHtml(value)}`;
      return `<div><dt>${escapeHtml(label)}</dt><dd><strong>${suggestion}</strong></dd></div>`;
    }).join('');
  }

  function renderAiProposal() {
    $('aiProposal').hidden = !aiProposal;
    $('btnAiConfirm').disabled = juryBusy || !aiProposal;
    if (aiProposal) $('aiFields').innerHTML = aiFieldsMarkup(aiProposal.fields);
  }

  function renderJuryResult() {
    $('juryResultContainer').innerHTML = buildCard(currentJuryResult, true);
    $('juryResultContainer').scrollTop = 0;
    bindDraft($('juryResultContainer'), currentJuryResult);
    renderAiProposal();
  }

  $('juryPresetSelect').addEventListener('change', e => {
    if (e.target.value === '') return;
    const first = DATA.jury_presets[0];
    const presets = {'ai-demo': aiDemo, 'ai-material': {...first, text: first.text.replace('лента клейкая', 'ленточка клейкая')}};
    const preset = presets[e.target.value] || DATA.jury_presets[Number(e.target.value)];
    $('jurySenderInput').value = preset.sender;
    $('juryDateInput').value = preset.received_at;
    $('juryTextInput').value = preset.text;
    aiProposal = null;
    currentJuryResult = null;
    renderJuryResult();
    $('juryEngineStatus').textContent = 'Пример загружен. Нажмите «Выполнить сверку».';
  });

  juryInputs.slice(1).forEach(id => $(id).addEventListener('input', () => {
    $('juryPresetSelect').value = '';
    aiProposal = null;
    currentJuryResult = null;
    renderJuryResult();
    $('juryEngineStatus').textContent = 'Текст изменён. Выполните сверку заново.';
  }));

  function juryValues() {
    return {
      sender: $('jurySenderInput').value.trim(),
      text: $('juryTextInput').value.trim(),
      received_at: $('juryDateInput').value.trim()
    };
  }

  function setJuryBusy(busy) {
    juryBusy = busy;
    juryInputs.forEach(id => { $(id).disabled = busy; });
    $('btnAnalyze').disabled = busy || Boolean(xlsxReview?.pending);
    $('btnAiConfirm').disabled = busy || !aiProposal || Boolean(xlsxReview?.pending);
    if (busy) $('juryResultContainer').setAttribute('aria-busy', 'true');
    else $('juryResultContainer').removeAttribute('aria-busy');
  }

  async function runJuryCheck(token = null) {
    if (juryBusy || xlsxReview?.pending || !$('juryCustomForm').reportValidity()) return;
    const {sender, text, received_at} = juryValues();
    if (!sender || !text || !received_at) {
      $('juryEngineStatus').textContent = 'Заполните отправителя, дату и текст письма.';
      return;
    }
    const sourceFile = customXlsxBase64;
    const sourceReview = xlsxReview;
    const sourceData = DATA;
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), 60_000);
    setJuryBusy(true);
    $('juryEngineStatus').textContent = 'Сопоставляем письмо с заказом и проверяем условия…';
    try {
      if (!online) {
        const preset = (DATA.jury_presets || []).find(p => p.sender === sender && p.text === text && p.received_at === received_at);
        currentJuryResult = preset ? preset.result : analyzeCustomOnClient(sender, text, received_at);
        $('juryEngineStatus').textContent = preset ? 'Результат проверенного примера' : 'Для сверки нового письма запустите Python-сервер.';
      } else {
        const body = {sender, text, received_at, use_ai: true};
        if (sourceReview) body.review_id = sourceReview.id;
        else if (sourceFile) body.xlsx_base64 = sourceFile;
        if (token) Object.assign(body, {ai_token: token, ai_confirmed: true});
        const response = await fetch('/api/analyze-custom', {
          method: 'POST', headers: {'Content-Type': 'application/json'},
          body: JSON.stringify(body), signal: controller.signal
        });
        const payload = await response.json();
        if (!response.ok || !payload.ok) throw new Error(payload.error || 'HTTP ' + response.status);
        if (sourceData !== DATA || sourceReview?.pending) {
          $('juryEngineStatus').textContent = 'Источник данных изменился. Выполните сверку заново.';
          return;
        }
        currentJuryResult = payload.item;
        aiProposal = payload.proposal;
        const message = payload.ai_message || (aiProposal
          ? 'Подтвердите только поля, которые ИИ восстановил из письма.'
          : 'Сверка по правилам кейса завершена.');
        $('juryEngineStatus').textContent = sourceFile ? `${message} Источник: ${currentSourceName}.` : message;
      }
      renderJuryResult();
      if (compactWorkspace.matches && currentJuryResult && !aiProposal) {
        showJuryPane('result');
        $('juryResultContainer').focus({preventScroll: true});
      }
    } catch (error) {
      $('juryEngineStatus').textContent = error.name === 'AbortError'
        ? 'Проверка не завершилась вовремя. Повторите запрос.'
        : 'Проверка не завершена. ' + error.message;
    } finally {
      clearTimeout(timeout);
      setJuryBusy(false);
    }
  }

  $('juryCustomForm').addEventListener('submit', e => { e.preventDefault(); runJuryCheck(); });
  $('btnAiConfirm').addEventListener('click', () => {
    if (aiProposal?.token) runJuryCheck(aiProposal.token);
  });

  // Загрузка собственного Excel (.xlsx)
  function renderXlsxReviewStatus() {
    const review = xlsxReview;
    $('xlsxReview').hidden = !review;
    $('btnRetryXlsxReview').hidden = !review?.error || Boolean(review?.pending);
    $('btnExportAudit').disabled = Boolean(review?.pending);
    $('btnAnalyze').disabled = juryBusy || Boolean(review?.pending);
    $('btnAiConfirm').disabled = juryBusy || !aiProposal || Boolean(review?.pending);
    if (!review) {
      $('xlsxReviewStatus').textContent = '';
      return;
    }
    const mapped = DATA.items.filter(item =>
      item.material_mapping?.method === 'ai' || item.unit_mapping?.method === 'ai'
    ).length;
    const pendingFields = Object.keys(review.proposals).length;
    $('xlsxReviewStatus').textContent = review.pending
      ? 'ИИ проверяет спорные строки Excel…'
      : review.error
        ? `ИИ-сверка выполнена частично. ${review.error}`
        : `ИИ-сверка завершена · сопоставления в ${mapped} строках · требуют подтверждения поля в ${pendingFields} строках`;
  }

  async function runXlsxReview(invoiceId = null) {
    const review = xlsxReview;
    if (!review || review.pending) return;
    review.controller = new AbortController();
    review.pending = true;
    review.error = null;
    renderXlsxReviewStatus();
    updateTreasurerTotals();
    const confirm = $('btnConfirmXlsxFields');
    if (confirm) confirm.disabled = true;
    try {
      const body = {review_id: review.id};
      if (invoiceId !== null) Object.assign(body, {invoice_id: invoiceId, ai_confirmed: true});
      const response = await fetch('/api/xlsx-review', {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify(body),
        signal: review.controller.signal
      });
      const payload = await response.json();
      if (xlsxReview !== review) return;
      if (!response.ok || !payload.ok) throw new Error(payload.error || 'HTTP ' + response.status);
      review.proposals = payload.proposals;
      review.error = payload.ai_message;
      review.pending = false;
      if (currentJuryResult || aiProposal) {
        currentJuryResult = null;
        aiProposal = null;
        $('juryEngineStatus').textContent = 'Сверка книги обновилась. Выполните проверку письма заново.';
      }
      applyDataset(payload.data, currentSourceName, true, customXlsxBase64, true, invoiceId);
      if (invoiceId !== null && selectedEmailId === invoiceId) {
        const title = $('inspectorPanel').querySelector('h2');
        title.tabIndex = -1;
        title.focus({preventScroll: true});
      }
    } catch (error) {
      if (xlsxReview !== review) return;
      review.error = error.message;
      if (invoiceId !== null) toast(error.message);
    } finally {
      if (xlsxReview === review) {
        review.pending = false;
        review.controller = null;
        renderXlsxReviewStatus();
        updateTreasurerTotals();
        if ($('btnConfirmXlsxFields')) $('btnConfirmXlsxFields').disabled = false;
      }
    }
  }

  $('btnRetryXlsxReview').addEventListener('click', () => runXlsxReview());

  function arrayBufferToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    let binary = '';
    const chunkSize = 8192;
    for (let i = 0; i < bytes.length; i += chunkSize) {
      binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
    }
    return btoa(binary);
  }

  $('btnUploadXlsx').addEventListener('click', () => {
    if (location.protocol === 'file:') {
      toast('Для загрузки своего .xlsx запустите сервер: python3 app.py и откройте http://127.0.0.1:8040');
      return;
    }
    $('xlsxFileInput').click();
  });

  $('xlsxFileInput').addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    $('btnUploadXlsx').disabled = true;
    $('btnResetXlsx').disabled = true;
    $('uploadXlsxLabel').textContent = 'Загрузка…';
    try {
      const buffer = await file.arrayBuffer();
      const b64 = arrayBufferToBase64(buffer);
      const controller = new AbortController();
      const timeout = setTimeout(() => controller.abort(), 20000);
      try {
        const response = await fetch('/api/upload-xlsx', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ filename: file.name, data_base64: b64, use_ai: true }),
          signal: controller.signal
        });
        const payload = await response.json();
        if (!response.ok || !payload.ok || !payload.data) {
          throw new Error(payload.error || 'HTTP ' + response.status);
        }
        xlsxReview?.controller?.abort();
        xlsxReview = {id: payload.review_id, pending: false, error: null, proposals: {}};
        applyDataset(payload.data, payload.filename || file.name, true, b64);
        toast(`Загружен файл ${payload.filename || file.name} (${payload.data.items.length} документов)`);
        runXlsxReview();
      } finally {
        clearTimeout(timeout);
      }
    } catch (error) {
      $('uploadXlsxLabel').textContent = customXlsxBase64 ? currentSourceName : 'Выбрать Excel (.xlsx)';
      toast('Ошибка загрузки Excel: ' + (error.message || 'проверьте формат .xlsx'));
    } finally {
      $('btnUploadXlsx').disabled = false;
      $('btnResetXlsx').disabled = false;
      $('xlsxFileInput').value = '';
    }
  });

  $('btnResetXlsx').addEventListener('click', () => {
    xlsxReview?.controller?.abort();
    xlsxReview = null;
    applyDataset(INITIAL_DATA, 'case04.xlsx', false, null);
    toast('Возвращён исходный файл case04.xlsx');
  });

  // Справочники и объяснения правил.
  function renderReference(){
    $('refRulesCount').textContent=DATA.rules.length;
    $('refOrdersCount').textContent=DATA.orders.length;
    $('refApprovalsCount').textContent=DATA.approvals.length;
    $('rulesCardsGrid').innerHTML=DATA.rules.map(r=>{const count=DATA.items.filter(x=>x.triggered_rules.includes(r.rule_id)).length;return `<article class="rule-card"><span class="rule-card-code">${escapeHtml(r.rule_id)}</span><h3>${escapeHtml(r.topic)}</h3><p>${escapeHtml(r.text)}</p><button data-rule="${escapeHtml(r.rule_id)}">Документы с этим правилом: ${count} →</button></article>`;}).join('');
    $('rulesCardsGrid').querySelectorAll('[data-rule]').forEach(b=>b.addEventListener('click',()=>{searchQuery='';$('queueSearchInput').value='';setStatusFilter('ALL');ruleFilter=b.dataset.rule;renderQueue();navigate('tab-queue');showQueueList();toast('Документы с правилом '+ruleFilter);}));
    $('ordersTableBody').innerHTML=DATA.orders.map(o=>`<tr><th scope="row">${escapeHtml(o.order_id)}<span class="table-sub">${escapeHtml(o.order_date)}</span></th><td>${escapeHtml(o.supplier)}<span class="table-sub">${escapeHtml(o.buyer)}</span></td><td>${escapeHtml(o.material)}</td><td>${number(o.ordered_qty)} ${escapeHtml(o.unit)}</td><td>${number(o.accepted_qty)} ${escapeHtml(o.unit)}<span class="table-sub">${escapeHtml(o.last_acceptance_date||'Нет приёмки')}</span></td><td>${formatRub(o.order_price)}</td><td>${escapeHtml(o.approval_id||'—')}</td></tr>`).join('');
    $('approvalsTableBody').innerHTML=DATA.approvals.map(a=>`<tr><th scope="row">${escapeHtml(a.approval_id)}<span class="table-sub">${escapeHtml(a.date)}</span></th><td>${escapeHtml(a.order_id)}</td><td>${escapeHtml(a.change_summary)}</td><td><span class="status-badge badge-${a.status==='Подписано'?'emerald':'amber'}">${escapeHtml(a.status)}</span></td><td>${escapeHtml(a.signed_by||'—')}</td></tr>`).join('');
  }
  function renderAnalytics(){
    const infoCount=DATA.items.filter(x=>x.status_code==='INFO_LETTER').length;
    $('analyticsSummaryText').textContent=`${readyItems.length} из ${DATA.items.length} документов готовы в проект реестра. Для ${blockedItems.length} нужны дополнительные действия, ещё ${infoCount} — информационные письма.`;
    const colors={emerald:'#8ba9df',amber:'#ac8bd3',orange:'#c99dcf',slate:'#a0a6c3',rose:'#cf8eb4',blue:'#82b7d7',purple:'#9a8ddd'};
    const groups=Object.keys(STATUS).map(code=>({code,...STATUS[code],count:DATA.items.filter(x=>x.status_code===code).length})).filter(g=>g.count);
    $('distributionBar').innerHTML=groups.map(g=>`<span style="width:${100*g.count/(DATA.items.length||1)}%;background:${colors[g.color]}" title="${escapeHtml(g.label)}: ${g.count}"></span>`).join('');
    $('analyticsBarsContainer').innerHTML=groups.map(g=>`<div class="bar-row"><span><i style="background:${colors[g.color]}"></i>${escapeHtml(g.label)}</span><strong>${g.count}<small>${Math.round(100*g.count/(DATA.items.length||1))}%</small></strong></div>`).join('');
    const categories={duplicate:'Дубликаты и старые версии',unaccepted_goods:'Без подтверждённой приёмки',requisites:'Смена реквизитов',unapproved_change:'Цена и объём без согласования',math_error:'Арифметические ошибки'};
    $('riskBreakdown').innerHTML=Object.entries(categories).map(([key,label])=>`<div class="risk-card"><span>${label}</span><strong>${formatRub(DATA.summary.risk_breakdown_rub?.[key])}</strong></div>`).join('');
    updateRoi();
  }
  function updateRoi(){const n=Number($('roiInvoicesRange').value),minutes=Number($('roiMinutesRange').value),rate=Number($('roiRateRange').value);$('roiInvoicesVal').textContent=number(n);$('roiMinutesVal').textContent=number(minutes);$('roiRateVal').textContent=formatRub(rate);const hours=n*Math.max(0,minutes-1.5)/60;$('roiSavedHours').textContent=number(Math.round(hours*10)/10)+' ч / месяц';$('roiSavedPayroll').textContent=formatRub(Math.round(hours*12*rate))+' / год';}
  ['roiInvoicesRange','roiMinutesRange','roiRateRange'].forEach(id=>$(id).addEventListener('input',updateRoi));

  // CSV формируется из текущего выбора, включая только явные отметки казначея.
  function downloadCsvBlob(filename,rows){const safe=cell=>{let value=String(cell??'');if(/^[=+@\t\r]/.test(value)||(/^\-/.test(value)&&!/^\-\d+(?:[.,]\d+)?$/.test(value)))value="'"+value;return '"'+value.replace(/"/g,'""')+'"';};const csv='\uFEFF'+rows.map(row=>row.map(safe).join(';')).join('\r\n');const blob=new Blob([csv],{type:'text/csv;charset=utf-8;'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=filename;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);toast('CSV-файл подготовлен к скачиванию');}
  $('btnExportRegistry').addEventListener('click',()=>{const checked=readyItems.filter(x=>treasurerChecks[x.id]);if(!checked.length)return;downloadCsvBlob('payment_registry_severnaya_yagoda.csv',[
    ['Письмо','Дата','Заказ 1С:ERP','Поставщик','Счёт №','Материал','Принято','Сумма к оплате (₽)','Закупщик','Контроль казначея (П-9)'],
    ...checked.map(x=>[x.id,x.received_at,x.order_id,x.supplier_name,x.raw_invoice_no,x.order?.material,`${x.order?.accepted_qty} ${x.order?.unit}`,x.payable_amount,x.order?.buyer,'Подтверждено пользователем по выписке'])
  ]);});
  $('btnExportAudit').addEventListener('click',()=>downloadCsvBlob('audit_emails_severnaya_yagoda.csv',[
    ['№ письма','Получено','Отправитель','Заказ','Счёт №','Статус','Сумма в письме (₽)','К оплате (₽)','Сумма риска (₽)','Правила','Причина','Следующий шаг'],
    ...DATA.items.map(x=>[x.id,x.received_at,x.sender,x.order_id,x.raw_invoice_no,x.status_label,x.stated_amount,x.payable_amount,x.prevented_risk,x.triggered_rules.join(', '),x.primary_reason,x.next_step])
  ]));
  function renderDailyChart(){
    const days = [...new Set(DATA.items.map(item=>item.received_at.split(' ')[0]))].sort();
    const groups = days.map(date=>({date,all:DATA.items.filter(x=>x.received_at.startsWith(date)).length,attention:DATA.items.filter(x=>x.received_at.startsWith(date)&&needsAttention(x)).length}));
    const max = Math.max(1,...groups.map(x=>x.all));
    $('dailyChart').innerHTML=groups.map(g=>`<div class="chart-column" title="${escapeHtml(g.date)}: писем — ${g.all}, требуют внимания — ${g.attention}"><span class="chart-bars"><i class="incoming-bar" style="height:${g.all/max*100}%"><span>${g.all}</span></i><i class="attention-bar" style="height:${g.attention/max*100}%;${g.attention?'':'visibility:hidden'}"></i></span><span class="chart-day">${escapeHtml(g.date)}</span></div>`).join('');
    $('dailyChart').setAttribute('aria-label',groups.map(g=>`${g.date}: писем — ${g.all}, требуют внимания — ${g.attention}`).join('; '));
    const peak=groups.reduce((a,b)=>b.all>a.all?b:a,groups[0]);
    $('peakDayLabel').textContent=peak?`Пик: ${peak.date} · ${peak.all} писем`:'';
  }
  function applyDataset(newData, sourceName = 'case04.xlsx', isCustom = false, xlsxBase64 = null, refresh = false, confirmedId = null){
    const previousReady = new Map(readyItems.map(item => [item.id, item]));
    DATA = {
      ...newData,
      jury_presets: newData.jury_presets || INITIAL_DATA.jury_presets || []
    };
    currentSourceName = sourceName;
    if (!refresh && (isCustom || customXlsxBase64 !== xlsxBase64)) {
      currentJuryResult = null;
      aiProposal = null;
      showJuryPane('editor');
      $('queueSplit').dataset.pane = 'list';
    }
    customXlsxBase64 = xlsxBase64;
    readyItems = DATA.items.filter(x=>x.status_code==='READY_TO_PAY');
    blockedItems = DATA.items.filter(needsAttention);
    treasurerChecks = Object.fromEntries(readyItems.map(item => [
      item.id,
      Boolean(refresh && treasurerChecks[item.id] && JSON.stringify(previousReady.get(item.id)) === JSON.stringify(item))
    ]));
    if (!refresh) selectedEmailId = [...DATA.items].sort((a,b)=>b.received_at.localeCompare(a.received_at))[0]?.id || null;
    pageMeta['tab-queue'][1] = isCustom ? `Загружен файл: ${sourceName}` : 'Данные на 16 ноября 2026, 12:00 МСК';
    if (currentTab === 'tab-queue') $('pageDescription').textContent = pageMeta['tab-queue'][1];
    $('uploadXlsxLabel').textContent = isCustom ? sourceName : 'Выбрать Excel (.xlsx)';
    $('navSourceName').textContent = sourceName;
    $('navSourceName').title = sourceName;
    $('btnResetXlsx').hidden = !isCustom;
    $('sourceNoteText').innerHTML = `${icon('file')}Источник: ${escapeHtml(sourceName)} · ${isCustom ? 'пользовательский файл Excel' : 'учебная выгрузка, без подключения к рабочим системам'}`;

    $('kpiTotalEmails').innerHTML=number(DATA.items.length)+' <small>писем</small>';
    $('kpiPayableRub').innerHTML=number(readyItems.reduce((s,x)=>s+x.payable_amount,0))+' <small>₽</small>';
    $('kpiPreventedRub').innerHTML=number(blockedItems.reduce((s,x)=>s+x.prevented_risk,0))+' <small>₽</small>';
    $('ordersCount').textContent=DATA.orders.length;$('approvalsCount').textContent=DATA.approvals.length+' согласований';
    $('readyCount').textContent=readyItems.length;$('attentionCount').textContent=blockedItems.length;
    const infoCount=DATA.items.filter(x=>x.status_code==='INFO_LETTER').length;
    $('filterAllCount').textContent=DATA.items.length;$('filterAttentionCount').textContent=blockedItems.length;$('filterReadyCount').textContent=readyItems.length;$('filterInfoCount').textContent=infoCount;

    renderDailyChart();
    if (!refresh) setStatusFilter(!isCustom && blockedItems.length ? 'ATTENTION' : 'ALL');
    else if (confirmedId && confirmedId === selectedEmailId && !filteredItems().some(item => item.id === confirmedId)) setStatusFilter('ALL');
    else renderQueue();
    renderXlsxReviewStatus();
    renderRegistry();
    renderJuryResult();
    renderReference();
    renderAnalytics();
  }
  function initialize(){
    applyDataset(INITIAL_DATA, 'case04.xlsx', false, null);
    navigate('tab-'+(location.hash.slice(1)||'queue'),false);
  }

  // В автономном файле нет Python-ядра. Только точные примеры имеют проверенный результат.
  function analyzeCustomOnClient(sender, text, receivedAt) {
    return {
      id:'ЛОКАЛЬНО', sender, text, received_at:receivedAt, supplier_name:sender,
      raw_invoice_no:'—', order_id:'—', order:null, approval:null,
      stated_amount:0, payable_amount:0, prevented_risk:0, match_confidence:0,
      status_code:'NEEDS_REVIEW', status_label:'Требуется серверная проверка',
      status_color:'slate', triggered_rules:[], actions:[], rule_checks:[],
      primary_reason:'Для нового письма нужна полная проверка Python-ядром. В автономном файле доступны только готовые примеры.',
      next_step:'Запустите python3 app.py в папке проекта и откройте http://127.0.0.1:8040/#jury.'
    };
  }

  initialize();
})();
