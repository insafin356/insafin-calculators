(()=>{const root=document.documentElement;let theme='dark';try{theme=localStorage.getItem('insafin-visual-theme')==='light'?'light':'dark'}catch{}const apply=()=>{root.dataset.theme=theme;root.classList.toggle('dark',theme==='dark');const b=document.getElementById('visual-theme');if(b){b.textContent='◐';b.title=theme==='dark'?'Включить светлую тему':'Включить тёмную тему';b.setAttribute('aria-label','Переключить на '+(theme==='dark'?'светлую':'тёмную')+' тему')}document.querySelector('meta[name="theme-color"]')?.setAttribute('content',theme==='dark'?'#10161b':'#f2f4f4')};apply();document.addEventListener('DOMContentLoaded',()=>{const bar=document.createElement('div');bar.className='visual-toolbar';const b=document.createElement('button');b.id='visual-theme';b.type='button';bar.append(b);document.querySelector('.gnb-title').append(bar);b.addEventListener('click',()=>{theme=theme==='dark'?'light':'dark';try{localStorage.setItem('insafin-visual-theme',theme)}catch{}apply()});apply()})})();

// INSAFIN 21.12.2026 • local UI only
;(()=>{
 const init=()=>{
 const app='gnb', theme=document.querySelector('#theme,#theme-toggle,#visual-theme')
 if(!theme||document.querySelector('#suite-info'))return
 const b=document.createElement('button');b.type='button';b.id='suite-info';b.innerHTML='<span aria-hidden="true">?</span>';theme.before(b)
 const panel=document.createElement('dialog');panel.id='suite-panel';panel.setAttribute('aria-labelledby','suite-title')
 panel.innerHTML='<form method="dialog"><button aria-label="Закрыть" type="submit">×</button></form><small>INSAFIN 4.3 · 22.12.2026</small><h2 id="suite-title">О приложении</h2><h3>Как работать</h3><p>Укажите грунт, длину и диаметр. Сверьте предварительный класс установки и этапы расширения с проектом и СП 341.1325800.2017.</p><h3>Связь и доступ</h3><p id="suite-state"></p><p id="suite-access"></p><p id="suite-saved"></p><button type="button" id="suite-update">Проверить обновления</button><p role="status" id="suite-message"></p><small>Разработчик · Сафин Инсаф Фидаэлевич </small>'
 document.body.append(panel)
 const guide=document.createElement('ol');guide.className='iv-guide'
 for(const txt of ["Введите длину перехода, диаметр и свойства грунта.", "Сопоставьте тягу из паспорта с требуемой и проверьте этапы бурения.", "Проверьте ограничения и сохраните расчёт в Excel."]){const item=document.createElement('li');item.textContent=txt;guide.append(item)}
 const sub=panel.querySelector('h3')
 if(sub){sub.textContent='Три шага';if(sub.nextElementSibling?.tagName==='P')sub.nextElementSibling.remove();sub.after(guide)}else panel.append(guide)
 const el=id=>panel.querySelector('#suite-'+id)
 const status=()=>{b.dataset.online=String(navigator.onLine);b.title=b.ariaLabel='Справка и доступ · '+(navigator.onLine?'сеть подключена':'без сети');el('state').textContent=(navigator.onLine?'Сеть подключена':'Без сети')+' · '+(navigator.serviceWorker?.controller?'страницу обслуживает сервис-воркер':'автономная копия пока не подтверждена')}
 const sync=()=>{b.classList.toggle('iv-disconnected',!navigator.onLine)}
 sync();addEventListener('offline',sync);addEventListener('online',sync)
 status();navigator.serviceWorker?.addEventListener('controllerchange',status);addEventListener('online',status);addEventListener('offline',status)
 b.onclick=()=>{status();el('access').textContent=document.querySelector('#access-status,#offline-status')?.textContent?.trim()||'Вход через Cloudflare Access. Срок подписки приложению не передаётся.';el('saved').textContent=app==='gnb'?'Сохраните расчёт в Excel.':'Для переноса данных используйте экспорт. Не очищайте данные сайта.';panel.showModal()}
 const notify=()=>{b.dataset.update='yes';b.title=b.ariaLabel='Справка и доступ · доступно обновление';el('message').textContent='Версия обновляется. Сохраните работу и откройте приложение заново.'}
 navigator.serviceWorker?.addEventListener('controllerchange',()=>{if(controlled)notify();status()})
 const controlled=!!navigator.serviceWorker?.controller
 el('update').onclick=async()=>{try{const reg=await navigator.serviceWorker?.getRegistration();if(!reg)throw Error();await reg.update();if(reg.installing||reg.waiting||b.dataset.update)notify();else el('message').textContent='Новых версий нет.'}catch{el('message').textContent='Проверка недоступна. Проверьте соединение и вход.'}}
 }
 if(document.readyState!=='complete')document.addEventListener('DOMContentLoaded',init);init()
})()
function suiteUndo(label,restore){
 document.querySelector('#suite-undo')?.remove()
 const box=document.createElement('div'),action=document.createElement('button')
 box.id='suite-undo';box.role='status';box.textContent=label;action.type='button';action.textContent='Вернуть'
 box.append(action);document.body.append(box)
 action.onclick=async()=>{action.disabled=true;try{if(await restore()===false)box.textContent='Исходные данные изменились. Возврат недоступен.';else box.remove()}catch{box.textContent='Не удалось восстановить запись'}}
 setTimeout(()=>box.remove(),20000)
}

