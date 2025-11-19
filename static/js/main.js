// refresh category select if present
async function refreshCategories(){
  const sel = document.getElementById('category-select');
  if(!sel) return;
  try{
    const res = await fetch('/categories');
    const cats = await res.json();
    // clear except first default
    const defaultOption = sel.options[0];
    sel.innerHTML = '';
    sel.appendChild(defaultOption);
    cats.forEach(c => {
      const o = document.createElement('option');
      o.value = c; o.textContent = c;
      sel.appendChild(o);
    });
  }catch(e){ console.warn('Could not refresh categories', e) }
}
document.addEventListener('visibilitychange', () => { if(!document.hidden) refreshCategories(); });
window.addEventListener('load', refreshCategories);
