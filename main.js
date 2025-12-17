let currentData=[], currentColumns=['STT','Ho_va_Ten','Muc_Dat','Nhan_xet'];
let geminiKey=localStorage.getItem('geminiApiKey')||'';
let robokiKey=localStorage.getItem('robokiApiKey')||'';
const REVIEW_COL='Nhan_xet';
const GEMINI_MODEL='gemini-2.5-flash';
const LEVEL_MAPPING={'T':'Hoàn thành Tốt','H':'Hoàn thành','C':'Chưa Hoàn thành'};
let chatHistory=[];

// ---------------- CHATBOT ----------------
function toggleChatWindow(){
    const win=document.getElementById('chat-window');
    const btn=document.getElementById('chat-button');
    win.classList.toggle('hidden');
    btn.textContent=win.classList.contains('hidden')?'💬':'✖';
    if(!win.classList.contains('hidden')) document.getElementById('chat-input').focus();
}
async function sendChatMessage(){
    const input=document.getElementById('chat-input'); let msg=input.value.trim();
    if(!geminiKey){ appendMessage('ai','🚫 Nhập API Key Gemini trước'); return;}
    if(!msg) return;
    appendMessage('user',msg); input.value='';
    chatHistory.push({role:"user",parts:[{text:msg}]});
    try{
        const res=await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${geminiKey}`,{
            method:'POST', headers:{'Content-Type':'application/json'},
            body:JSON.stringify({contents:chatHistory,generationConfig:{temperature:0.8}})
        });
        const json=await res.json();
        const aiText=json.candidates?.[0]?.content?.parts?.[0]?.text||'Không nhận được phản hồi.';
        appendMessage('ai',aiText);
        chatHistory.push({role:"model",parts:[{text:aiText}]});
    } catch(e){ appendMessage('ai','🚫 Lỗi kết nối: '+e.message);}
}
function appendMessage(sender,text){
    const div=document.getElementById('chat-messages');
    const m=document.createElement('div'); m.classList.add('message',sender==='user'?'user-message':'ai-message'); m.innerHTML=text.replace(/\n/g,'<br>');
    div.appendChild(m); div.scrollTop=div.scrollHeight;
}

// ---------------- UI ----------------
function showMessage(type,msg){ const area=document.getElementById('message_area'); area.className='message-box '+type; area.innerHTML=msg; area.style.display='block'; }
function toggleReviewButton(enable){ const btn=document.getElementById('review_btn'); btn.disabled=!enable; btn.textContent=enable?'✨ Bắt Đầu Nhận Xét AI':'Đang xử lý...'; }
function updateProgress(cur,total){ document.getElementById('progress_area').style.display='block'; document.getElementById('progress_status').textContent=`${cur}/${total}`; document.getElementById('progress_bar_fill').style.width=`${(cur/total)*100}%`; }
function fillColumnNames(cols){ const sel=document.getElementById('column_name'); sel.innerHTML=''; currentColumns=cols; if(!cols.includes(REVIEW_COL)) currentColumns.push(REVIEW_COL); currentColumns.forEach(c=>{ const o=document.createElement('option'); o.value=c; o.textContent=c; sel.appendChild(o); }); if(cols.includes('Muc_Dat')) sel.value='Muc_Dat'; }
function updateData(el){ const r=parseInt(el.getAttribute('data-row-index')),c=el.getAttribute('data-col-name'); if(currentData[r]) currentData[r][c]=el.value; }
function renderEditableTable(){
    if(currentColumns.length===0){ document.getElementById('data_preview').innerHTML='Không có dữ liệu'; return;}
    let t='<table class="editable-table"><thead><tr>'; currentColumns.forEach(c=>t+=`<th>${c}</th>`); t+='</tr></thead><tbody>';
    currentData.forEach((r,i)=>{
        t+='<tr>'; currentColumns.forEach(c=>{
            let val=r[c]!==undefined?r[c]:''; let style=c===REVIEW_COL?'background:#f0fff0;':'';
            t+=`<td><input type="text" value="${val}" data-row-index="${i}" data-col-name="${c}" onchange="updateData(this)" style="${style}"/></td>`;
        }); t+='</tr>';
    }); t+='</tbody></table>'; document.getElementById('data_preview').innerHTML=t;
}

// ---------------- INITIAL ----------------
function loadInitialData(){
    if(geminiKey) document.getElementById('gemini_api_key').value=geminiKey;
    if(robokiKey) document.getElementById('roboki_api_key').value=robokiKey;
    toggleReviewButton(!!geminiKey);
    currentData=[]; for(let i=0;i<5;i++){ let r={}; currentColumns.forEach(c=>r[c]=c==='STT'?i+1:''); currentData.push(r);}
    fillColumnNames(currentColumns); renderEditableTable();
}

// ---------------- SAVE KEYS ----------------
function saveGeminiKey(){ geminiKey=document.getElementById('gemini_api_key').value.trim(); if(geminiKey){localStorage.setItem('geminiApiKey',geminiKey); showMessage('success','Đã lưu Key Gemini'); toggleReviewButton(true);} }
function saveRobokiKey(){ robokiKey=document.getElementById('roboki_api_key').value.trim(); if(robokiKey){localStorage.setItem('robokiApiKey',robokiKey); showMessage('success','Đã lưu Key Roboki');} }

// ---------------- FILE ----------------
function handleFileUpload(){
    const file=document.getElementById('excel_file_input').files[0]; if(!file) return; showMessage('message-box','Đang đọc file...');
    const reader=new FileReader();
    reader.onload=function(e){
        const data=new Uint8Array(e.target.result);
        const wb=XLSX.read(data,{type:'array'});
        const ws=wb.Sheets[wb.SheetNames[0]];
        const arr=XLSX.utils.sheet_to_json(ws,{header:1});
        if(arr.length<2){ showMessage('error','File không hợp lệ'); return;}
        const header=arr[0].map(h=>String(h).trim().replace(/\s/g,'_'));
        currentColumns=header;
        currentData=arr.slice(1).map(row=>{ let o={}; header.forEach((c,i)=>o[c]=row[i]!==undefined?row[i]:''); return o; });
        fillColumnNames(currentColumns); renderEditableTable(); showMessage('success','File đã tải lên thành công.');
    };
    reader.readAsArrayBuffer(file);
}
function downloadSample(){
    const sample=[{STT:1,Ho_va_Ten:'Nguyen Van A',Muc_Dat:'T',Nhan_xet:''}];
    const ws=XLSX.utils.json_to_sheet(sample);
    const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,'Sample');
    XLSX.writeFile(wb,'Sample.xlsx');
}

// ---------------- TABLE OPERATIONS ----------------
function addRow(){ let r={}; currentColumns.forEach(c=>r[c]=''); currentData.push(r); renderEditableTable();}
function deleteLastRow(){ if(currentData.length>0){currentData.pop(); renderEditableTable();} }

// ---------------- AI REVIEW ----------------
function mapLevel(val){ return LEVEL_MAPPING[val]||val||''; }
async function callGemini(dp,prompt){
    const fullPrompt=`Dữ liệu: **${mapLevel(dp)}**. Yêu cầu: ${prompt}`;
    try{
        const res=await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${geminiKey}`,{
            method:'POST', headers:{'Content-Type':'application/json'},
            body:JSON.stringify({contents:[{role:'user',parts:[{text:fullPrompt}]}],generationConfig:{temperature:0.7}})
        });
        const json=await res.json();
        return json.candidates?.[0]?.content?.parts?.[0]?.text||'Không nhận được nội dung.';
    } catch(e){ return 'Lỗi kết nối: '+e.message; }
}
async function startReview(){
    if(!geminiKey){ showMessage('error','Nhập Key Gemini'); return;}
    const prompt=document.getElementById('prompt').value.trim();
    if(!prompt){ showMessage('warning','Nhập Prompt'); return;}
    toggleReviewButton(false); showMessage('message-box','Đang nhận xét...');
    let total=currentData.filter(r=>r['Ho_va_Ten'] && r['Muc_Dat'] && !r[REVIEW_COL]).length;
    let count=0;
    for(let i=0;i<currentData.length;i++){
        let row=currentData[i]; if(!row['Ho_va_Ten'] || !row['Muc_Dat'] || row[REVIEW_COL]) continue;
        row[REVIEW_COL]=await callGemini(row['Muc_Dat'],prompt); count++; updateProgress(count,total); renderEditableTable();
    }
    toggleReviewButton(true); document.getElementById('export_btn').disabled=false;
    showMessage('success','Hoàn thành nhận xét AI!');
}

// ---------------- EXPORT ----------------
function exportExcel(){
    const wb=XLSX.utils.book_new();
    const ws=XLSX.utils.json_to_sheet(currentData);
    XLSX.utils.book_append_sheet(wb,ws,'KQ_NhanXet');
    XLSX.writeFile(wb,'NhanXet.xlsx');
}
