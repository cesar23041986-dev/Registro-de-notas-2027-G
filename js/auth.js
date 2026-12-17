let SESSION=JSON.parse(sessionStorage.getItem('sisatema_session')||localStorage.getItem('sisatema_session')||'null');
function login(){let u=document.getElementById('user').value.trim(),p=document.getElementById('pass').value;let f=DB.users.find(x=>x.user===u&&x.pass===p);if(!f)return alert('Credenciales incorrectas. Admin: admin / admin123');SESSION=f;localStorage.setItem('sisatema_session',JSON.stringify(f));render()}
function logout(){SESSION=null;localStorage.removeItem('sisatema_session');render()}
