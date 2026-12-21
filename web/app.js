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
{id:'crop',g:'Страницы',ic:'✂️',t:'Обрезать PDF',sub:'Визуальный редактор',ftype:'pdf',crop:1,act:'run_crop',actLabel:'✏️ Открыть редактор',info:'Откроется полноэкранный редактор для точной настройки границ.'},
{id:'addtext',g:'Страницы',ic:'📝',t:'Добавить текст',sub:'Кликните на страницу для ввода',ftype:'pdf',addtext:1,act:'run_addtext',actLabel:'✏️ Открыть редактор',info:'Кликните в любое место страницы — там появится курсор для ввода текста.'}];

let cur=null, modeVal=0, files=[];
let stats = JSON.parse(localStorage.getItem('pdf_stats')) || {ops:0, oks:0};
let recents = JSON.parse(localStorage.getItem('pdf_recents')) || [];

let cropState = {
    active:false, path:'', pdfW:0, pdfH:0, scale:1,
    crop:{l:0,t:0,r:0,b:0},
    dragging:null, startX:0, startY:0, startCrop:{}
};

let textEditorState = {
    active:false, path:'', pdfW:0, pdfH:0, scale:1,
    lines:[], edits:[],
    activeInput:null, selectedEdit:null,
    defaultFontSize:12, defaultFont:'Helvetica', defaultColor:'#000000'
};

const $=id=>document.getElementById(id);
function escapeHTML(str){return String(str).replace(/[&<>'"]/g,t=>({'&':'&amp;','<':'&lt;','>':'&gt;',"'":'&#39;','"':'&quot;'}[t]));}
function updateStatsUI(){$('s1').textContent=stats.ops;$('s2').textContent=stats.oks;}
function drawRecents(){
    const e=$('rec'); if(!e) return;
    if(recents.length===0){e.innerHTML='<div>пока пусто</div>';return;}
    e.innerHTML=recents.map(r=>`<div onclick="pywebview.api.open_folder('${r.path.replace(/\\/g,'\\\\')}')" title="${escapeHTML(r.path)}">${escapeHTML(r.name)}</div>`).join('');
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
    if(!cur.list && !cur.crop && !cur.addtext) h+=`<div class="dropzone" id="dropzone"><b>Перетащите файл сюда</b>или нажмите «Обзор»</div>`;
    if(cur.crop) h+=`<div style="margin-top:10px;font-size:12px;color:var(--muted)">Файл не выбран</div>`;
    if(cur.addtext) h+=`<div style="margin-top:10px;font-size:12px;color:var(--muted)">Файл не выбран</div>`;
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
            $('path').value=p; st('Файл выбран','ok');
            if(cur && cur.crop) openCropEditor(p);
            if(cur && cur.addtext) openTextEditor(p);
        }
    };
    if($('add')) $('add').onclick=async()=>{
        const r=await pywebview.api.browse(cur.list);
        if(r){files=files.concat(r);drawFiles();}
    };
    if($('clr')) $('clr').onclick=()=>{files=[];drawFiles();};
    const dz=$('dropzone');
    if(dz){
        dz.ondragover=(e)=>{e.preventDefault();dz.classList.add('dragover');};
        dz.ondragleave=()=>dz.classList.remove('dragover');
        dz.ondrop=(e)=>{e.preventDefault();dz.classList.remove('dragover');$('brw').click();};
        dz.onclick=()=>$('brw').click();
    }
    $('go').onclick=go;
}

function drawFiles(){
    $('lb').innerHTML=files.length?files.map(f=>escapeHTML(f.split(/[\/\\]/).pop())).join('<br>'):'Список пуст';
}
function st(t,k){const e=$('st');if(e){e.textContent=t;e.className='status '+(k||'');}}

async function go(){
    // Запуск редактора обрезки
    if(cur.crop && !cropState.active){
        const p=$('path')?$('path').value:'';
        if(!p){st('Выберите файл','err');return;}
        openCropEditor(p); return;
    }
    // Запуск редактора текста
    if(cur.addtext && !textEditorState.active){
        const p=$('path')?$('path').value:'';
        if(!p){st('Выберите файл','err');return;}
        openTextEditor(p); return;
    }

    const b=$('go'); b.disabled=true; b.classList.add('loading'); st('Выполняется…');
    if($('bar')) $('bar').style.width='0%';
    const d={
        path:(cur.crop||cur.addtext)?(cropState.path||textEditorState.path||$('path').value):$('path').value,
        mode:modeVal, files:files,
        range:$('rng')?$('rng').value:'',
        angle:$('ang')?$('ang').value:90,
        pwd:$('pwd')?$('pwd').value:'',
        cropT:(cropState.crop.t/2.8346),
        cropB:(cropState.crop.b/2.8346),
        cropL:(cropState.crop.l/2.8346),
        cropR:(cropState.crop.r/2.8346),
        edits:textEditorState.edits
    };
    try{
        const r=await pywebview.api[cur.act](d);
        stats.ops++; if(r.ok) stats.oks++;
        localStorage.setItem('pdf_stats',JSON.stringify(stats));
        updateStatsUI();
        if(r.ok){
            st('✓ '+r.msg,'ok'); toast('✓ '+r.msg,false);
            if(r.file) rec(r.file,r.is_dir);
            if(cur.addtext) closeTextEditor();
            if(cur.crop) closeCropEditor();
        } else if(!r.silent){st('✗ '+r.msg,'err');toast('✗ '+r.msg,true);}
        else st('Отменено');
    }catch(e){st('✗ '+e,'err');}
    b.disabled=false; b.classList.remove('loading');
}

function rec(path,is_dir){
    const name=is_dir?path.split(/[\/\\]/).pop()+' (папка)':path.split(/[\/\\]/).pop();
    recents=recents.filter(r=>r.path!==path);
    recents.unshift({name,path});
    if(recents.length>6) recents.pop();
    localStorage.setItem('pdf_recents',JSON.stringify(recents));
    drawRecents();
}
function toast(m,err){
    const t=document.createElement('div');
    t.className='toast'+(err?' err':'');
    t.textContent=m; document.body.appendChild(t);
    setTimeout(()=>t.remove(),4500);
}
window.UI={prog:(p,l)=>{const b=$('bar');if(b)b.style.width=(p*100)+'%';if(l)st(l);}};

// ============ РЕДАКТОР ОБРЕЗКИ ============
async function openCropEditor(filePath){
    cropState.path=filePath; cropState.active=true;
    const modal=document.createElement('div');
    modal.className='crop-modal'; modal.id='cropModal';
    modal.innerHTML=`
        <div class="crop-header">
            <div class="crop-title">✂️ Редактор обрезки</div>
            <button class="crop-close" id="closeCrop">✕</button>
        </div>
        <div class="crop-workspace" id="cropWs"><div style="padding:40px;color:#aaa;">Загрузка превью...</div></div>
        <div class="crop-footer">
            <div class="crop-info" id="cropInfo">0 x 0 мм</div>
            <button class="crop-btn cancel" id="cancelCrop">Отмена</button>
            <button class="crop-btn apply" id="applyCrop">Применить и сохранить</button>
        </div>`;
    document.body.appendChild(modal);
    try{
        const res=await pywebview.api.get_preview({path:filePath});
        if(res.ok) initCropCanvas(res.img,res.w,res.h);
        else throw new Error(res.msg);
    }catch(e){
        $('cropWs').innerHTML=`<div style="padding:40px;color:var(--coral)">Ошибка: ${e.message}</div>`;
    }
    $('closeCrop').onclick=$('cancelCrop').onclick=()=>closeCropEditor();
    $('applyCrop').onclick=async()=>{await go();};
}
function closeCropEditor(){const m=$('cropModal');if(m&&m.parentNode)m.remove();cropState.active=false;}

function initCropCanvas(imgSrc,pdfW,pdfH){
    const ws=$('cropWs');
    ws.innerHTML=`<div style="position:relative;display:inline-block;line-height:0;">
        <img src="${imgSrc}" id="cropImg" style="display:block;max-height:75vh;max-width:95vw;user-select:none;">
        <div class="crop-overlay" id="cropBox"></div></div>`;
    const img=$('cropImg'), box=$('cropBox');
    ['nw','n','ne','e','se','s','sw','w'].forEach(pos=>{
        const h=document.createElement('div');
        h.className=`handle h-${pos}`; h.dataset.h=pos; box.appendChild(h);
    });
    cropState.pdfW=pdfW; cropState.pdfH=pdfH;
    const m=0.05;
    cropState.crop={l:pdfW*m,t:pdfH*m,r:pdfW*m,b:pdfH*m};
    if(img.complete){updateBoxUI();bindCropDrag(box);}
    else img.onload=()=>{updateBoxUI();bindCropDrag(box);};
}
function updateBoxUI(){
    const box=$('cropBox'), img=$('cropImg'); if(!box||!img) return;
    const rect=img.getBoundingClientRect();
    const scale=rect.width/cropState.pdfW;
    const {l,t,r,b}=cropState.crop;
    box.style.left=(l*scale)+'px'; box.style.top=(t*scale)+'px';
    box.style.width=((cropState.pdfW-l-r)*scale)+'px';
    box.style.height=((cropState.pdfH-t-b)*scale)+'px';
    const mmPt=2.8346;
    const wMm=((cropState.pdfW-l-r)/mmPt).toFixed(0);
    const hMm=((cropState.pdfH-t-b)/mmPt).toFixed(0);
    if($('cropInfo')) $('cropInfo').textContent=`${wMm} x ${hMm} мм`;
}
function bindCropDrag(box){
    const onDown=(e)=>{
        e.preventDefault(); e.stopPropagation();
        cropState.dragging=e.target.dataset.h||'move';
        cropState.startX=e.clientX; cropState.startY=e.clientY;
        cropState.startCrop={...cropState.crop};
        document.addEventListener('mousemove',onMove);
        document.addEventListener('mouseup',onUp);
    };
    const onMove=(e)=>{
        if(!cropState.dragging) return;
        const img=$('cropImg'); if(!img) return;
        const rect=img.getBoundingClientRect();
        const scale=rect.width/cropState.pdfW;
        const dx=(e.clientX-cropState.startX)/scale;
        const dy=(e.clientY-cropState.startY)/scale;
        const sc=cropState.startCrop, c=cropState.crop;
        const minSize=20;
        if(cropState.dragging==='move'){
            c.l=Math.max(0,Math.min(sc.l+dx,cropState.pdfW-sc.r-minSize));
            c.t=Math.max(0,Math.min(sc.t+dy,cropState.pdfH-sc.b-minSize));
        } else {
            if(cropState.dragging.includes('w')) c.l=Math.max(0,Math.min(sc.l+dx,cropState.pdfW-sc.r-minSize));
            if(cropState.dragging.includes('e')) c.r=Math.max(0,Math.min(sc.r-dx,cropState.pdfW-sc.l-minSize));
            if(cropState.dragging.includes('n')) c.t=Math.max(0,Math.min(sc.t+dy,cropState.pdfH-sc.b-minSize));
            if(cropState.dragging.includes('s')) c.b=Math.max(0,Math.min(sc.b-dy,cropState.pdfH-sc.t-minSize));
        }
        updateBoxUI();
    };
    const onUp=()=>{
        cropState.dragging=null;
        document.removeEventListener('mousemove',onMove);
        document.removeEventListener('mouseup',onUp);
    };
    box.addEventListener('mousedown',onDown);
    box.querySelectorAll('.handle').forEach(h=>h.addEventListener('mousedown',onDown));
}

// ============ РЕДАКТОР ТЕКСТА ============
async function openTextEditor(filePath){
    textEditorState.path=filePath; textEditorState.active=true;
    textEditorState.edits=[]; textEditorState.activeInput=null; textEditorState.selectedEdit=null;
    document.body.style.overflow='hidden';
    
    const modal=document.createElement('div');
    modal.className='crop-modal'; modal.id='textEditorModal';
    modal.innerHTML=`
        <div class="crop-header">
            <div class="crop-title">📝 Кликните в любое место страницы для ввода текста</div>
            <button class="crop-close" id="closeTextEditor">✕</button>
        </div>
        <div class="crop-workspace" id="textEditorWs"><div style="padding:40px;color:#aaa;">Загрузка...</div></div>
        <div class="crop-footer">
            <div style="display:flex;gap:10px;align-items:center;">
                <span style="font-size:12px;color:#aaa;">По умолчанию:</span>
                <select id="defaultFontSize" style="height:32px;border-radius:6px;border:1px solid #555;background:#fff;color:#000;padding:0 8px;font-size:13px;">
                    <option value="10">10pt</option><option value="12" selected>12pt</option>
                    <option value="14">14pt</option><option value="16">16pt</option>
                    <option value="18">18pt</option><option value="20">20pt</option>
                    <option value="24">24pt</option>
                </select>
                <select id="defaultFont" style="height:32px;border-radius:6px;border:1px solid #555;background:#fff;color:#000;padding:0 8px;font-size:13px;">
                    <option value="Helvetica">Helvetica</option>
                    <option value="Times-Roman">Times</option>
                    <option value="Courier">Courier</option>
                </select>
                <input type="color" id="defaultColor" value="#000000" style="width:32px;height:32px;border:1px solid #555;border-radius:6px;cursor:pointer;background:#fff;">
            </div>
            <button class="crop-btn cancel" id="cancelTextEditor">Отмена</button>
            <button class="crop-btn apply" id="applyTextEditor">💾 Сохранить</button>
        </div>`;
    document.body.appendChild(modal);
    
    try{
        const res=await pywebview.api.get_text_blocks({path:filePath});
        if(res.ok) initTextEditor(res.img,res.w,res.h,res.lines);
        else throw new Error(res.msg);
    }catch(e){
        $('textEditorWs').innerHTML=`<div style="padding:40px;color:var(--coral)">Ошибка: ${e.message}</div>`;
    }
    
    setTimeout(()=>{
        const closeBtn=$('closeTextEditor');
        const cancelBtn=$('cancelTextEditor');
        const applyBtn=$('applyTextEditor');
        if(closeBtn) closeBtn.onclick=()=>closeTextEditor();
        if(cancelBtn) cancelBtn.onclick=()=>closeTextEditor();
        if(applyBtn){
            applyBtn.onclick=async()=>{
                if(textEditorState.activeInput){
                    const a=textEditorState.activeInput;
                    const val=a.el.value.trim();
                    if(a.el.parentNode) a.el.remove();
                    if(a.measureSpan && a.measureSpan.parentNode) a.measureSpan.remove();
                    textEditorState.activeInput=null;
                    if(val){
                        const fs=parseInt($('defaultFontSize')?.value||12);
                        const font=$('defaultFont')?.value||'Helvetica';
                        const color=$('defaultColor')?.value||'#000000';
                        textEditorState.edits.push({
                            x:a.x, y:a.y, text:val, fontSize:fs,
                            font:font, bold:false, italic:false, color:color
                        });
                    }
                }
                if(!textEditorState.edits.length){
                    toast('Нет текста для вставки',true);
                    return;
                }
                applyBtn.disabled=true;
                applyBtn.textContent='Сохранение...';
                try{
                    const d={path:textEditorState.path, edits:textEditorState.edits};
                    const r=await pywebview.api.run_addtext(d);
                    if(r.ok){
                        toast('✓ '+r.msg,false);
                        if(r.file) rec(r.file, r.is_dir);
                        stats.ops++; stats.oks++;
                        localStorage.setItem('pdf_stats',JSON.stringify(stats));
                        updateStatsUI();
                        closeTextEditor();
                    } else {
                        toast('✗ '+(r.msg||'Ошибка'),true);
                    }
                }catch(e){
                    toast('✗ '+e,true);
                }
                applyBtn.disabled=false;
                applyBtn.textContent='💾 Сохранить';
            };
        }
    }, 100);
}

function closeTextEditor(){
    if(textEditorState.activeInput){
        const a=textEditorState.activeInput;
        if(a.el && a.el.parentNode) a.el.remove();
        if(a.measureSpan && a.measureSpan.parentNode) a.measureSpan.remove();
        textEditorState.activeInput=null;
    }
    const m=$('textEditorModal'); if(m && m.parentNode) m.remove();
    textEditorState.active=false; 
    textEditorState.edits=[]; 
    textEditorState.selectedEdit=null;
    document.body.style.overflow='';
}

function initTextEditor(imgSrc,pdfW,pdfH,lines){
    const ws=$('textEditorWs');
    ws.innerHTML=`<div id="textStage" style="position:relative;display:inline-block;line-height:0;cursor:text;">
        <img src="${imgSrc}" id="textEditorImg" style="display:block;max-height:75vh;max-width:95vw;user-select:none;pointer-events:none;">
        <div id="textLinesOverlay" style="position:absolute;top:0;left:0;width:100%;height:100%;pointer-events:none;"></div>
        <div id="textEditsOverlay" style="position:absolute;top:0;left:0;width:100%;height:100%;pointer-events:none;"></div>
        <div id="textEditPanel" style="position:absolute;display:none;background:rgba(30,30,30,.95);border:1px solid #555;border-radius:8px;padding:12px;z-index:100;min-width:200px;"></div>
    </div>`;
    textEditorState.pdfW=pdfW; textEditorState.pdfH=pdfH; textEditorState.lines=lines;
    const img=$('textEditorImg');
    const apply=()=>{
        const r=img.getBoundingClientRect();
        textEditorState.scale=r.width/pdfW;
        drawTextLines();
        $('textStage').addEventListener('mousedown',onStageClick);
    };
    if(img.complete) apply(); else img.onload=apply;
}

function drawTextLines(){
    const overlay=$('textLinesOverlay'); if(!overlay) return;
    overlay.innerHTML='';
    const s=textEditorState.scale;
    textEditorState.lines.forEach(line=>{
        const div=document.createElement('div');
        div.style.cssText=`position:absolute;left:${line.x0*s}px;top:${line.y0*s}px;width:${(line.x1-line.x0)*s}px;height:${line.height*s}px;`+
            `border:1px dashed ${line.is_empty?'rgba(46,189,89,.5)':'rgba(242,105,75,.35)'};`+
            `background:${line.is_empty?'rgba(46,189,89,.06)':'transparent'};pointer-events:auto;cursor:text;`;
        div.title=line.is_empty?'Пустое место — кликните для ввода':'Строка: '+line.text.slice(0,40);
        div.onmousedown=(e)=>{e.stopPropagation();startInlineEdit(line.x0,line.y0,line.height);};
        overlay.appendChild(div);
    });
}

function onStageClick(e){
    if(e.target.id==='textStage' || e.target.id==='textEditorImg'){
        const img=$('textEditorImg'); if(!img) return;
        const r=img.getBoundingClientRect();
        const x_pt=(e.clientX-r.left)/textEditorState.scale;
        const y_pt=(e.clientY-r.top)/textEditorState.scale;
        if(x_pt<0||y_pt<0||x_pt>textEditorState.pdfW||y_pt>textEditorState.pdfH) return;
        startInlineEdit(x_pt,y_pt,textEditorState.defaultFontSize);
    }
}

function startInlineEdit(x_pt,y_pt,hintHeight){
    if(textEditorState.activeInput) commitActiveInput();
    if(textEditorState.selectedEdit) hideEditPanel();
    const s=textEditorState.scale;
    const fs=textEditorState.defaultFontSize;
    const img=$('textEditorImg');
    if(!img) return;
    
    const imgRect=img.getBoundingClientRect();
    const leftPx=imgRect.left + x_pt*s;
    const topPx=imgRect.top + y_pt*s;
    
    const measureSpan=document.createElement('span');
    measureSpan.style.cssText=`position:absolute;visibility:hidden;white-space:pre;font-size:${fs*s}px;font-family:'Segoe UI',sans-serif;`;
    document.body.appendChild(measureSpan);
    
    const inp=document.createElement('input');
    inp.type='text';
    inp.style.cssText=`position:fixed;left:${leftPx}px;top:${topPx}px;height:${fs*s*1.4}px;`+
        `font-size:${fs*s}px;font-family:'Segoe UI',sans-serif;color:#000;background:#fff;`+
        `border:2px solid #F2694B;border-radius:3px;padding:0 4px;outline:none;`+
        `box-shadow:0 0 0 3px rgba(242,105,75,.3);z-index:10000;`+
        `width:100px;min-width:60px;`;
    
    document.body.appendChild(inp);
    textEditorState.activeInput={el:inp,x:x_pt,y:y_pt,measureSpan:measureSpan};
    
    const adjustWidth=()=>{
        measureSpan.textContent=inp.value||' ';
        const textWidth=measureSpan.offsetWidth;
        const minWidth=60;
        const maxWidth=textEditorState.pdfW*s - x_pt*s;
        const newWidth=Math.max(minWidth,Math.min(textWidth+20,maxWidth));
        inp.style.width=newWidth+'px';
    };
    
    inp.addEventListener('input',adjustWidth);
    
    setTimeout(()=>{
        inp.focus();
        adjustWidth();
        window.scrollTo(0, window.scrollY);
    },0);
    
    inp.addEventListener('keydown',(e)=>{
        if(e.key==='Enter'){
            e.preventDefault();
            e.stopPropagation();
            inp.blur();
        }
        if(e.key==='Escape'){
            e.preventDefault();
            e.stopPropagation();
            cancelActiveInput();
        }
    });
    
    inp.addEventListener('blur',()=>{
        if(textEditorState.activeInput && textEditorState.activeInput.el===inp){
            commitActiveInput();
        }
    });
}

function commitActiveInput(){
    const a=textEditorState.activeInput; if(!a) return;
    const val=a.el.value.trim();
    if(a.el && a.el.parentNode) a.el.remove();
    if(a.measureSpan && a.measureSpan.parentNode) a.measureSpan.remove();
    textEditorState.activeInput=null;
    if(val){
        const fs=parseInt($('defaultFontSize')?.value||12);
        const font=$('defaultFont')?.value||'Helvetica';
        const color=$('defaultColor')?.value||'#000000';
        textEditorState.edits.push({
            x:a.x, y:a.y, text:val, fontSize:fs, 
            font:font, bold:false, italic:false, color:color
        });
        renderEdits();
    }
}

function cancelActiveInput(){
    const a=textEditorState.activeInput; if(!a) return;
    if(a.el && a.el.parentNode) a.el.remove();
    if(a.measureSpan && a.measureSpan.parentNode) a.measureSpan.remove();
    textEditorState.activeInput=null;
}

function renderEdits(){
    const overlay=$('textEditsOverlay'); if(!overlay) return;
    overlay.innerHTML='';
    const s=textEditorState.scale;
    textEditorState.edits.forEach((ed,idx)=>{
        const span=document.createElement('div');
        span.textContent=ed.text;
        span.style.cssText=`position:absolute;left:${ed.x*s}px;top:${ed.y*s}px;`+
            `font-size:${ed.fontSize*s}px;font-family:'${ed.font}',sans-serif;`+
            `font-style:${ed.italic?'italic':'normal'};font-weight:${ed.bold?'bold':'normal'};`+
            `color:${ed.color};white-space:pre;line-height:${ed.fontSize*s*1.3}px;`+
            `pointer-events:auto;cursor:move;`+
            `background:rgba(242,105,75,.1);border:1px solid rgba(242,105,75,.4);border-radius:2px;padding:0 2px;`;
        span.title='Перетащите для перемещения. Двойной клик для редактирования.';
        
        let dragStartX, dragStartY, editStartX, editStartY;
        span.onmousedown=(e)=>{
            if(e.button!==0) return;
            e.stopPropagation();
            dragStartX=e.clientX; dragStartY=e.clientY;
            editStartX=ed.x; editStartY=ed.y;
            const onMove=(ev)=>{
                const dx=(ev.clientX-dragStartX)/s;
                const dy=(ev.clientY-dragStartY)/s;
                ed.x=editStartX+dx; ed.y=editStartY+dy;
                span.style.left=(ed.x*s)+'px';
                span.style.top=(ed.y*s)+'px';
            };
            const onUp=()=>{
                document.removeEventListener('mousemove',onMove);
                document.removeEventListener('mouseup',onUp);
            };
            document.addEventListener('mousemove',onMove);
            document.addEventListener('mouseup',onUp);
        };
        
        span.ondblclick=(e)=>{
            e.stopPropagation();
            const newText=prompt('Редактировать текст:', ed.text);
            if(newText!==null && newText.trim()){
                ed.text=newText.trim();
                renderEdits();
            }
        };
        
        span.onclick=(e)=>{
            e.stopPropagation();
            showEditPanel(idx, e.clientX, e.clientY);
        };
        
        overlay.appendChild(span);
    });
}

function showEditPanel(idx, clientX, clientY){
    textEditorState.selectedEdit=idx;
    const ed=textEditorState.edits[idx];
    const panel=$('textEditPanel');
    panel.innerHTML=`
        <div style="color:#fff;font-size:12px;margin-bottom:8px;">Настройки вставки</div>
        <div style="margin-bottom:6px;">
            <label style="color:#aaa;font-size:11px;">Размер:</label>
            <select id="editFontSize" style="width:100%;height:28px;border-radius:4px;border:1px solid #555;background:#fff;color:#000;padding:0 4px;font-size:12px;">
                ${[8,10,12,14,16,18,20,24,28,32].map(s=>`<option value="${s}" ${s===ed.fontSize?'selected':''}>${s}pt</option>`).join('')}
            </select>
        </div>
        <div style="margin-bottom:6px;">
            <label style="color:#aaa;font-size:11px;">Шрифт:</label>
            <select id="editFont" style="width:100%;height:28px;border-radius:4px;border:1px solid #555;background:#fff;color:#000;padding:0 4px;font-size:12px;">
                <option value="Helvetica" ${ed.font==='Helvetica'?'selected':''}>Helvetica</option>
                <option value="Times-Roman" ${ed.font==='Times-Roman'?'selected':''}>Times</option>
                <option value="Courier" ${ed.font==='Courier'?'selected':''}>Courier</option>
            </select>
        </div>
        <div style="margin-bottom:6px;display:flex;gap:6px;">
            <label style="color:#aaa;font-size:11px;display:flex;align-items:center;gap:4px;">
                <input type="checkbox" id="editBold" ${ed.bold?'checked':''}> Жирный
            </label>
            <label style="color:#aaa;font-size:11px;display:flex;align-items:center;gap:4px;">
                <input type="checkbox" id="editItalic" ${ed.italic?'checked':''}> Курсив
            </label>
        </div>
        <div style="margin-bottom:8px;">
            <label style="color:#aaa;font-size:11px;">Цвет:</label>
            <input type="color" id="editColor" value="${ed.color}" style="width:100%;height:28px;border:1px solid #555;border-radius:4px;cursor:pointer;background:#fff;">
        </div>
        <div style="display:flex;gap:6px;">
            <button id="editApply" style="flex:1;height:28px;border:none;border-radius:4px;background:#F2694B;color:#fff;cursor:pointer;font-size:11px;">Применить</button>
            <button id="editDelete" style="height:28px;border:none;border-radius:4px;background:#c00;color:#fff;cursor:pointer;font-size:11px;padding:0 10px;">✕</button>
        </div>
    `;
    panel.style.display='block';
    panel.style.left=(clientX+10)+'px';
    panel.style.top=(clientY+10)+'px';
    
    $('editApply').onclick=(e)=>{
        e.stopPropagation();
        ed.fontSize=parseInt($('editFontSize').value);
        ed.font=$('editFont').value;
        ed.bold=$('editBold').checked;
        ed.italic=$('editItalic').checked;
        ed.color=$('editColor').value;
        renderEdits();
        hideEditPanel();
    };
    $('editDelete').onclick=(e)=>{
        e.stopPropagation();
        textEditorState.edits.splice(idx,1);
        renderEdits();
        hideEditPanel();
    };
}

function hideEditPanel(){
    const panel=$('textEditPanel');
    if(panel) panel.style.display='none';
    textEditorState.selectedEdit=null;
}

document.addEventListener('click',(e)=>{
    if(textEditorState.selectedEdit!==null && !e.target.closest('#textEditPanel')){
        hideEditPanel();
    }
});

// ============ ИНИЦИАЛИЗАЦИЯ ============
async function askUpdate(){
    const r=await pywebview.api.check_update();
    if(!r.ok){toast('Нет связи',true);return;}
    if(!r.new){toast('Версия актуальна ✓',false);return;}
    if(confirm(`Доступна v${r.new}\n${r.notes||''}\n\nОбновить?`)){
        st('Обновление…');
        const res=await pywebview.api.do_update(r.url);
        if(!res.ok) toast('Ошибка: '+res.msg,true);
    }
}
window.addEventListener('pywebviewready',async()=>{
    nav(); render('p2w'); updateStatsUI();
    pywebview.api.get_version().then(v=>{$('ver').textContent='v'+v;});
    $('upd').onclick=askUpdate;
    window.addEventListener('keydown',(e)=>{
        if((e.ctrlKey||e.metaKey)&&e.key==='o'){e.preventDefault();if($('brw'))$('brw').click();}
        if(e.key==='Escape'){
            if(cropState.active) closeCropEditor();
            if(textEditorState.active) closeTextEditor();
        }
    });
    const r=await pywebview.api.check_update();
    if(r.ok&&r.new) toast(`⬆ Доступна v${r.new}`,false);
});