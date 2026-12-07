const S=[
{id:'p2w',g:'Конвертация',ic:'🔄',t:'PDF → Word',sub:'Конвертация документов',mode:1,ftype:'pdf',prog:1,act:'run_p2w',actLabel:'🚀 Конвертировать',info:'Режим «Вся папка» обработает все PDF пакетно.',ph:'Путь к файлу или папке…'},
{id:'w2p',g:'Конвертация',ic:'🔄',t:'Word → PDF',sub:'Конвертация документов',mode:1,ftype:'docx',prog:1,act:'run_w2p',actLabel:'🚀 Конвертировать',info:'Кириллица поддерживается (шрифт DejaVu).',ph:'Путь к файлу или папке…'},
{id:'img',g:'Конвертация',ic:'🖼',t:'Фото → PDF',sub:'Сборка из изображений',list:'multiimg',act:'run_img',actLabel:'🚀 Создать PDF',info:'JPG, PNG, BMP, GIF, TIFF.'},
{id:'split',g:'Инструменты',ic:'✂️',t:'Разделить PDF',sub:'На отдельные страницы',ftype:'pdf',act:'run_split',actLabel:'✂️ Разделить',info:'Каждая страница сохранится отдельным файлом.'},
{id:'merge',g:'Инструменты',ic:'🔗',t:'Объединить PDF',sub:'Склейка файлов',list:'multipdf',act:'run_merge',actLabel:'🔗 Объединить',info:'Файлы склеиваются в порядке добавления.'},
{id:'comp',g:'Инструменты',ic:'📉',t:'Сжать PDF',sub:'Уменьшение размера',mode:1,ftype:'pdf',prog:1,act:'run_compress',actLabel:'📉 Сжать',info:'Оптимизация структуры без потери качества текста.'},
{id:'prot',g:'Инструменты',ic:'🛡',t:'Защита паролем',sub:'Шифрование 128 бит',ftype:'pdf',pass:1,act:'run_protect',actLabel:'🛡 Защитить',info:'Пароль потребуется для открытия файла.'},
{id:'extr',g:'Страницы',ic:'📑',t:'Извлечь страницы',sub:'По диапазону',ftype:'pdf',range:1,act:'run_extract',actLabel:'📑 Извлечь',info:'Можно указывать диапазоны: 1-3, 5, 8-10.'},
{id:'rot',g:'Страницы',ic:'📐',t:'Повернуть страницы',sub:'Ориентация',ftype:'pdf',range:1,angle:1,act:'run_rotate',actLabel:'📐 Повернуть',info:'Пустое поле = повернуть все страницы.'},
{id:'del',g:'Страницы',ic:'🗑',t:'Удалить страницы',sub:'Чистка документа',ftype:'pdf',range:1,act:'run_delete',actLabel:'🗑 Удалить',info:'Нельзя удалить все страницы.'},
{id:'num',g:'Страницы',ic:'🔢',t:'Номера страниц',sub:'Нумерация',ftype:'pdf',act:'run_numbers',actLabel:'🔢 Добавить номера',info:'Номера ставятся внизу по центру.'},
{id:'crop',g:'Страницы',ic:'✂️',t:'Обрезать PDF',sub:'Визуальный редактор',ftype:'pdf',crop:1,act:'run_crop',actLabel:'✏️ Открыть редактор',info:'Откроется полноэкранный редактор для точной настройки границ.'}];

let cur=null, modeVal=0, files=[];
let stats = JSON.parse(localStorage.getItem('pdf_stats')) || {ops:0, oks:0};
let recents = JSON.parse(localStorage.getItem('pdf_recents')) || [];

// Состояние редактора обрезки
let cropState = {
    active: false, path: '',
    pdfW: 0, pdfH: 0, 
    crop: { l:0, t:0, r:0, b:0 }, // в пунктах
    dragging: null, startX: 0, startY: 0, startCrop: {}
};

const $=id=>document.getElementById(id);
function escapeHTML(str) { return str.replace(/[&<>'"]/g, tag => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[tag])); }
function updateStatsUI() { $('s1').textContent = stats.ops; $('s2').textContent = stats.oks; }
function drawRecents() {
    const e = $('rec'); if (!e) return;
    if (recents.length === 0) { e.innerHTML = '<div>пока пусто</div>'; return; }
    e.innerHTML = recents.map(r => `<div onclick="pywebview.api.open_folder('${r.path.replace(/\\/g, '\\\\')}')" title="${escapeHTML(r.path)}">${escapeHTML(r.name)}</div>`).join('');
}

function nav(){
    let h='',g='';
    S.forEach(s=>{
        if(s.g!==g){g=s.g;h+=`<div class="grp">${g.toUpperCase()}</div>`}
        h+=`<button data-id="${s.id}">${s.ic} ${s.t}</button>`
    });
    $('nav').innerHTML=h;
    $('nav').querySelectorAll('button').forEach(b=>b.onclick=()=>render(b.dataset.id));
}

function render(id){
    cur=S.find(s=>s.id===id); modeVal=0; files=[];
    $('ttl').textContent=cur.t; $('sub').textContent=cur.sub; $('tips').textContent=cur.info;
    $('nav').querySelectorAll('button').forEach(b=>b.classList.toggle('on',b.dataset.id===id));
    
    let h='';
    if(cur.mode) h+=`<div class="row"><span class="lbl">Режим:</span><div class="seg" id="seg"><button class="on" data-m="0">Один файл</button><button data-m="1">Вся папка</button></div></div>`;
    if(cur.list) h+=`<div class="listbox" id="lb">Список пуст</div><div class="row"><button class="btn yellow" id="add">＋ Добавить</button><button class="btn ghost" id="clr">Очистить</button></div>`;
    else h+=`<input id="path" placeholder="${cur.ph||'Путь к файлу…'}"><div class="row"><button class="btn dark" id="brw">📁 Обзор</button></div>`;
    
    if(!cur.list && !cur.crop) h+=`<div class="dropzone" id="dropzone"><b>Перетащите файл сюда</b>или нажмите «Обзор»</div>`;
    
    if(cur.crop) {
        h += `<div style="margin-top:10px; font-size:12px; color:var(--muted)">Файл не выбран</div>`;
    }

    if(cur.range) h+=`<div><div class="lbl" style="margin-bottom:6px">Страницы</div><input id="rng" placeholder="пусто = все"></div>`;
    if(cur.angle) h+=`<div class="row"><span class="lbl">Угол:</span><select id="ang"><option value="90">90°</option><option value="180">180°</option><option value="270">270°</option></select></div>`;
    if(cur.pass) h+=`<div><div class="lbl" style="margin-bottom:6px">Пароль</div><input id="pwd" type="password" placeholder="Придумайте пароль"></div>`;
    
    h+=`<div class="row" style="margin-top:16px"><button class="btn primary" id="go">${cur.actLabel}</button></div>`;
    if(cur.prog) h+=`<div class="progress"><i id="bar"></i></div>`;
    h+=`<div class="status" id="st">Готов к работе</div>`;
    $('panel').innerHTML=h;
    wire();
    drawRecents();
}

function wire(){
    if($('seg')) $('seg').querySelectorAll('button').forEach(b=>b.onclick=()=>{
        modeVal=+b.dataset.m;
        $('seg').querySelectorAll('button').forEach(x=>x.classList.toggle('on',x===b));
    });
    
    if($('brw')) $('brw').onclick=async()=>{
        const k=(cur.mode&&modeVal===1)?'folder':cur.ftype;
        const p=await pywebview.api.browse(k);
        if(p){
            $('path').value=p; 
            st('Файл выбран','ok');
            if(cur && cur.crop) openCropEditor(p);
        }
    };
    
    if($('add')) $('add').onclick=async()=>{
        const r=await pywebview.api.browse(cur.list);
        if(r){files=files.concat(r);drawFiles();}
    };
    if($('clr')) $('clr').onclick=()=>{files=[];drawFiles();};
    
    const dz = $('dropzone');
    if(dz) {
        dz.ondragover = (e) => { e.preventDefault(); dz.classList.add('dragover'); };
        dz.ondragleave = () => dz.classList.remove('dragover');
        dz.ondrop = (e) => { e.preventDefault(); dz.classList.remove('dragover'); $('brw').click(); };
        dz.onclick = () => $('brw').click();
    }
    $('go').onclick=go;
}

function drawFiles(){
    $('lb').innerHTML=files.length ? files.map(f=>escapeHTML(f.split(/[\/\\]/).pop())).join('<br>') : 'Список пуст';
}
function st(t,k){const e=$('st');if(e){e.textContent=t;e.className='status '+(k||'');}}

async function go(){
    // Если мы в режиме обрезки и нажата кнопка "Открыть редактор"
    if(cur.crop && !cropState.active) {
        const p = $('path')?$('path').value:'';
        if(!p) { st('Выберите файл','err'); return; }
        openCropEditor(p);
        return;
    }

    // Стандартная логика для остальных инструментов
    const b=$('go'); b.disabled=true; b.classList.add('loading'); st('Выполняется…');
    if($('bar')) $('bar').style.width='0%';
    
    const d={
        path:$('path')?$('path').value:'',
        mode:modeVal, files:files,
        range:$('rng')?$('rng').value:'',
        angle:$('ang')?$('ang').value:90,
        pwd:$('pwd')?$('pwd').value:'',
        // Данные из редактора обрезки (переводим пункты обратно в мм для API)
        cropT: (cropState.crop.t / 2.8346),
        cropB: (cropState.crop.b / 2.8346),
        cropL: (cropState.crop.l / 2.8346),
        cropR: (cropState.crop.r / 2.8346)
    };
    
    try{
        const r=await pywebview.api[cur.act](d);
        stats.ops++; if(r.ok) stats.oks++;
        localStorage.setItem('pdf_stats', JSON.stringify(stats));
        updateStatsUI();
        if(r.ok){
          st('✓ '+r.msg,'ok'); toast('✓ '+r.msg,false);
          if(r.file) rec(r.file, r.is_dir);
        } else if(!r.silent){ st('✗ '+r.msg,'err'); toast('✗ '+r.msg,true); }
        else st('Отменено');
    }catch(e){st('✗ '+e,'err');}
    b.disabled=false; b.classList.remove('loading');
}

function rec(path, is_dir){
    const name = is_dir ? path.split(/[\/\\]/).pop() + ' (папка)' : path.split(/[\/\\]/).pop();
    recents = recents.filter(r => r.path !== path);
    recents.unshift({name, path});
    if(recents.length > 6) recents.pop();
    localStorage.setItem('pdf_recents', JSON.stringify(recents));
    drawRecents();
}

function toast(m,err){
    const t=document.createElement('div');
    t.className='toast'+(err?' err':'');
    t.textContent=m; document.body.appendChild(t);
    setTimeout(()=>t.remove(),4500);
}

window.UI={prog:(p,l)=>{ const b=$('bar'); if(b) b.style.width=(p*100)+'%'; if(l) st(l); }};

// === ЛОГИКА ПОЛНОЭКРАННОГО РЕДАКТОРА ОБРЕЗКИ ===

async function openCropEditor(filePath) {
    if(!filePath) return;
    cropState.path = filePath;
    cropState.active = true;
    
    const modal = document.createElement('div');
    modal.className = 'crop-modal';
    modal.id = 'cropModal';
    modal.innerHTML = `
        <div class="crop-header">
            <div class="crop-title">✂️ Редактор обрезки</div>
            <button class="crop-close" id="closeCrop">✕</button>
        </div>
        <div class="crop-workspace" id="cropWs">
            <div style="padding:40px; color:#aaa;">Загрузка превью...</div>
        </div>
        <div class="crop-footer">
            <div class="crop-info" id="cropInfo">0 x 0 мм</div>
            <button class="crop-btn cancel" id="cancelCrop">Отмена</button>
            <button class="crop-btn apply" id="applyCrop">Применить и сохранить</button>
        </div>
    `;
    document.body.appendChild(modal);
    
    try {
        const res = await pywebview.api.get_preview({path: filePath});
        if(res.ok) initCropCanvas(res.img, res.w, res.h);
        else throw new Error(res.msg);
    } catch(e) {
        $('cropWs').innerHTML = `<div style="padding:40px; color:var(--coral)">Ошибка: ${e.message}</div>`;
    }
    
    $('closeCrop').onclick = $('cancelCrop').onclick = () => closeCropEditor();
    $('applyCrop').onclick = async () => {
        $('applyCrop').disabled = true;
        $('applyCrop').textContent = 'Сохранение...';
        await go(); 
        $('applyCrop').disabled = false;
        $('applyCrop').textContent = 'Применить и сохранить';
        closeCropEditor();
    };
}

function closeCropEditor() {
    const m = $('cropModal');
    if(m) m.remove();
    cropState.active = false;
}

function initCropCanvas(imgSrc, pdfW, pdfH) {
    const ws = $('cropWs');
    ws.innerHTML = `
        <div style="position:relative; display:inline-block; line-height:0;">
            <img src="${imgSrc}" id="cropImg" style="display:block; max-height:75vh; max-width:95vw; user-select:none;">
            <div class="crop-overlay" id="cropBox"></div>
        </div>
    `;
    
    const img = $('cropImg');
    const box = $('cropBox');
    
    ['nw','n','ne','e','se','s','sw','w'].forEach(pos => {
        const h = document.createElement('div');
        h.className = `handle h-${pos}`;
        h.dataset.h = pos;
        box.appendChild(h);
    });
    
    cropState.pdfW = pdfW;
    cropState.pdfH = pdfH;
    
    const margin = 0.05;
    cropState.crop = {
        l: pdfW * margin, t: pdfH * margin,
        r: pdfW * margin, b: pdfH * margin
    };
    
    if (img.complete) {
        updateBoxUI();
        bindCropDrag(box);
    } else {
        img.onload = () => {
            updateBoxUI();
            bindCropDrag(box);
        };
    }
}

function updateBoxUI() {
    const box = $('cropBox');
    const img = $('cropImg');
    if (!box || !img) return;
    
    // ДИНАМИЧЕСКИЙ ПЕРЕСЧЕТ МАСШТАБА
    const rect = img.getBoundingClientRect();
    const scale = rect.width / cropState.pdfW; 
    
    const { l, t, r, b } = cropState.crop;
    
    box.style.left = (l * scale) + 'px';
    box.style.top = (t * scale) + 'px';
    box.style.width = ((cropState.pdfW - l - r) * scale) + 'px';
    box.style.height = ((cropState.pdfH - t - b) * scale) + 'px';
    
    const mmPt = 2.8346;
    const wMm = ((cropState.pdfW - l - r) / mmPt).toFixed(0);
    const hMm = ((cropState.pdfH - t - b) / mmPt).toFixed(0);
    if ($('cropInfo')) $('cropInfo').textContent = `${wMm} x ${hMm} мм`;
}

function bindCropDrag(box) {
    const onDown = (e) => {
        e.preventDefault();
        e.stopPropagation();
        const target = e.target;
        cropState.dragging = target.dataset.h || 'move';
        cropState.startX = e.clientX;
        cropState.startY = e.clientY;
        cropState.startCrop = {...cropState.crop};
        
        document.addEventListener('mousemove', onMove);
        document.addEventListener('mouseup', onUp);
    };
    
    const onMove = (e) => {
        if (!cropState.dragging) return;
        
        const img = $('cropImg');
        if (!img) return;
        
        // ПЕРЕСЧИТЫВАЕМ МАСШТАБ ПРЯМО ЗДЕСЬ ДЛЯ ТОЧНОСТИ
        const rect = img.getBoundingClientRect();
        const scale = rect.width / cropState.pdfW;
        
        const dx = (e.clientX - cropState.startX) / scale;
        const dy = (e.clientY - cropState.startY) / scale;
        const sc = cropState.startCrop;
        const c = cropState.crop;
        const minSize = 20; 
        
        if (cropState.dragging === 'move') {
            c.l = Math.max(0, Math.min(sc.l + dx, cropState.pdfW - sc.r - minSize));
            c.t = Math.max(0, Math.min(sc.t + dy, cropState.pdfH - sc.b - minSize));
        } else {
            // ИСПРАВЛЕННАЯ ЛОГИКА ДЛЯ ПРАВОЙ ГРАНИЦЫ
            if (cropState.dragging.includes('w')) c.l = Math.max(0, Math.min(sc.l + dx, cropState.pdfW - sc.r - minSize));
            if (cropState.dragging.includes('e')) c.r = Math.max(0, Math.min(sc.r - dx, cropState.pdfW - sc.l - minSize));
            if (cropState.dragging.includes('n')) c.t = Math.max(0, Math.min(sc.t + dy, cropState.pdfH - sc.b - minSize));
            if (cropState.dragging.includes('s')) c.b = Math.max(0, Math.min(sc.b - dy, cropState.pdfH - sc.t - minSize));
        }
        updateBoxUI();
    };
    
    const onUp = () => {
        cropState.dragging = null;
        document.removeEventListener('mousemove', onMove);
        document.removeEventListener('mouseup', onUp);
    };
    
    box.addEventListener('mousedown', onDown);
    box.querySelectorAll('.handle').forEach(h => h.addEventListener('mousedown', onDown));
}

// Горячие клавиши и инициализация
window.addEventListener('pywebviewready', async()=>{
    nav(); render('p2w'); updateStatsUI();
    pywebview.api.get_version().then(v=>{$('ver').textContent='v'+v;});
    $('upd').onclick=async()=>{
        const r=await pywebview.api.check_update();
        if(!r.ok){toast('Нет связи',true);return;}
        if(!r.new){toast('Версия актуальна ✓',false);return;}
        if(confirm(`Доступна v${r.new}\n${r.notes||''}\n\nОбновить?`)){
            st('Обновление…');
            const res=await pywebview.api.do_update(r.url);
            if(!res.ok) toast('Ошибка: '+res.msg,true);
        }
    };
    
    window.addEventListener('keydown', (e) => {
        if ((e.ctrlKey || e.metaKey) && e.key === 'o') { e.preventDefault(); if($('brw')) $('brw').click(); }
        if (e.key === 'Escape' && cropState.active) closeCropEditor();
    });
    
    const r=await pywebview.api.check_update();
    if(r.ok&&r.new) toast(`⬆ Доступна v${r.new}`,false);
});