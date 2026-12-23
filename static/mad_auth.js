(function () {
  const KEY = 'mad_token';
  const almacen = {
    get() { try { return localStorage.getItem(KEY); } catch (e) { return null; } },
    set(t) { try { localStorage.setItem(KEY, t); } catch (e) {} },
    del() { try { localStorage.removeItem(KEY); } catch (e) {} },
  };
  // Celular de confianza (solo dentro de la app Android del doctor)
  const DEV = 'mad_dev';
  const dispositivo = {
    get() { try { return window.MadNativo ? localStorage.getItem(DEV) : null; } catch (e) { return null; } },
    set(t) { try { localStorage.setItem(DEV, t); } catch (e) {} },
    del() { try { localStorage.removeItem(DEV); } catch (e) {} },
  };

  // ── Ingreso con huella (solo app Android del doctor, v1.3 o más nueva) ──
  const bio = (() => {
    const pend = {};
    window.__madBioCb = (id, ok, dato, err) => { const f = pend[id]; if (f) { delete pend[id]; f({ ok, dato, err }); } };
    const hay = () => !!(window.MadNativo && typeof window.MadNativo.bioDisponible === 'function');
    function llamarNativo(fn) {
      return new Promise((res) => {
        const id = 'b' + Date.now() + Math.random().toString(36).slice(2);
        pend[id] = res;
        try { fn(id); } catch (e) { delete pend[id]; res({ ok: false, err: 'error' }); }
        setTimeout(() => { if (pend[id]) { delete pend[id]; res({ ok: false, err: 'tiempo' }); } }, 60000);
      });
    }
    return {
      disponible() { try { return hay() ? window.MadNativo.bioDisponible() : 'no_soportado'; } catch (e) { return 'no_soportado'; } },
      activo() { try { return hay() && window.MadNativo.bioActivo() === '1'; } catch (e) { return false; } },
      guardar(usuario, token) { return llamarNativo((id) => window.MadNativo.bioGuardar(id, usuario, token)); },
      leer() { return llamarNativo((id) => window.MadNativo.bioLeer(id)); },
      borrar() { try { window.MadNativo.bioBorrar(); } catch (e) {} },
    };
  })();

  // Pide un token al servidor (requiere la sesión completa abierta con clave) y lo guarda protegido por la huella
  async function activarHuella() {
    const a = await llamar('/mad/auth/biometrico/activar', {});
    if (!a.ok) return { ok: false, msg: a.data.error || 'No se pudo activar' };
    const g = await bio.guardar(a.data.usuario, a.data.token_biometrico);
    if (!g.ok) return { ok: false, msg: g.err === 'cancelado' ? 'No se activó la huella.' : 'No se pudo activar la huella en este celular.' };
    return { ok: true };
  }

  function ofrecerHuella() {
    if (bio.disponible() !== 'ok' || bio.activo() || document.getElementById('madBioOferta')) return;
    const ov = document.createElement('div');
    ov.id = 'madBioOferta';
    ov.style.cssText = 'position:fixed;inset:0;z-index:6000;background:rgba(0,40,80,.5);display:flex;align-items:center;justify-content:center;padding:20px;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif';
    ov.innerHTML = '<div style="background:#fff;border-radius:14px;padding:22px;max-width:340px;width:100%;text-align:center;color:#1f2937">'
      + '<div style="font-size:38px">👆</div><h3 style="margin:6px 0;color:#003876;font-size:18px">¿Entrar con tu huella?</h3>'
      + '<p style="font-size:13.5px;color:#6b7a82;line-height:1.45;margin:0 0 14px">La próxima vez podrás ingresar con la huella de tu celular, sin escribir usuario ni clave.</p>'
      + '<button id="hSi" style="width:100%;padding:12px;background:#0057b8;color:#fff;border:none;border-radius:8px;font-size:15px;font-weight:700;margin-bottom:8px">Activar</button>'
      + '<button id="hNo" style="width:100%;padding:10px;background:none;color:#6b7a82;border:none;font-size:14px">Ahora no</button>'
      + '<div id="hErr" style="color:#c0392b;font-size:12.5px;min-height:16px;margin-top:6px"></div></div>';
    document.body.appendChild(ov);
    ov.querySelector('#hNo').onclick = () => ov.remove();
    ov.querySelector('#hSi').onclick = async (e) => {
      e.target.disabled = true;
      const r = await activarHuella();
      if (r.ok) ov.remove(); else { ov.querySelector('#hErr').textContent = r.msg; e.target.disabled = false; }
    };
  }

  async function llamar(path, body, tokenParcial) {
    const headers = { 'Content-Type': 'application/json' };
    const t = tokenParcial || almacen.get();
    if (t) headers['Authorization'] = 'Bearer ' + t;
    const res = await fetch(path, {
      method: body === undefined ? 'GET' : 'POST',
      headers,
      body: body === undefined ? undefined : JSON.stringify(body),
      cache: 'no-store',
    });
    let data = {};
    try { data = await res.json(); } catch (e) {}
    return { ok: res.ok, status: res.status, data };
  }

  // fetch con el token; si la sesión venció, vuelve al login
  async function authFetch(url, opts = {}) {
    const headers = Object.assign({}, opts.headers || {});
    const t = almacen.get();
    if (t) headers['Authorization'] = 'Bearer ' + t;
    const res = await fetch(url, Object.assign({}, opts, { headers }));
    if (res.status === 401) {
      almacen.del();
      if (MadAuth.paginaLogin) location.href = MadAuth.paginaLogin + '?volver=' + encodeURIComponent(location.pathname);
      else location.reload();
      throw new Error('Sesión vencida');
    }
    return res;
  }

  // ── Marca (para cambiar el nombre del servicio, edita solo este bloque) ──
  const MARCA = {
    nombre: 'Sanitas Home',
    lema: 'Médico a domicilio y ambulancia con GPS',
    servicios: 'MAD · UME',
    pie: 'Un servicio de Sanitas Perú EPS',
    beneficios: [
      ['Seguimiento GPS en tiempo real', 'Cada unidad y cada servicio, visibles al instante.'],
      ['Respuesta en minutos', 'Asignación ágil entre empresas y profesionales.'],
      ['Acceso protegido', 'Clave y verificación en dos pasos para cada usuario.'],
    ],
  };
  const PERFIL = {
    coordinador: 'Centro de coordinación',
    empresa: 'Portal de empresas proveedoras',
    proveedor: 'Panel del profesional',
  };

  const IC = {
    pin: '<svg viewBox="0 0 48 48" aria-hidden="true"><path d="M24 7c-6.6 0-12 5.2-12 11.8C12 28 24 41 24 41s12-13 12-22.2C36 12.2 30.6 7 24 7z" fill="#fff"/><path d="M24 13.5v11M18.5 19h11" stroke="#007A87" stroke-width="3.4" stroke-linecap="round" fill="none"/></svg>',
    gps: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="3.2" fill="none" stroke="currentColor" stroke-width="1.8"/><circle cx="12" cy="12" r="8" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M12 1.5v3M12 19.5v3M1.5 12h3M19.5 12h3" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>',
    rayo: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M13 2 4.5 13.5H11L10 22l8.5-11.5H12L13 2z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/></svg>',
    escudo: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 2.5 4.5 5.5v6c0 4.6 3.2 8.4 7.5 10 4.3-1.6 7.5-5.4 7.5-10v-6L12 2.5z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/><path d="m8.8 12 2.4 2.4 4.2-4.6" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    user: '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="8" r="4" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M4 21c0-4.2 3.6-7 8-7s8 2.8 8 7" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>',
    lock: '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="4.5" y="10.5" width="15" height="10.5" rx="2.5" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M8 10.5V8a4 4 0 0 1 8 0v2.5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>',
    ojo: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M2 12s3.7-7 10-7 10 7 10 7-3.7 7-10 7S2 12 2 12z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/><circle cx="12" cy="12" r="3" fill="none" stroke="currentColor" stroke-width="1.8"/></svg>',
    huella: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 10a6 6 0 0 1 12 0v2.5M9 21c-.7-2-1-3.8-1-6v-5a4 4 0 0 1 8 0v5c0 1.6.3 3 1 4.5M12 11v4.5c0 2 .4 3.5 1.2 5M5 14.5v-3M19 15.5c.2 1 .5 2 1 3" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>',
  };

  const CSS = `
  #madAuth{position:fixed;inset:0;z-index:5000;overflow:auto;background:#eef2f7;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Arial,sans-serif;color:#1f2937;-webkit-font-smoothing:antialiased}
  #madAuth *{box-sizing:border-box}
  #madAuth .wrap{min-height:100%;display:grid;grid-template-columns:minmax(0,1.05fr) minmax(0,1fr)}
  #madAuth .marca{position:relative;overflow:hidden;color:#fff;padding:48px 56px;display:flex;flex-direction:column;justify-content:space-between;
    background:radial-gradient(900px 500px at 12% 0%,rgba(0,170,185,.38),transparent 60%),radial-gradient(700px 500px at 100% 100%,rgba(0,87,184,.55),transparent 60%),linear-gradient(155deg,#002a57 0%,#003876 52%,#00616c 130%)}
  #madAuth .marca::before{content:"";position:absolute;inset:0;background-image:linear-gradient(rgba(255,255,255,.045) 1px,transparent 1px),linear-gradient(90deg,rgba(255,255,255,.045) 1px,transparent 1px);background-size:44px 44px;-webkit-mask-image:linear-gradient(180deg,#000,transparent 85%);mask-image:linear-gradient(180deg,#000,transparent 85%)}
  #madAuth .ruta{position:absolute;right:-30px;bottom:90px;width:78%;max-width:520px;opacity:.55;pointer-events:none}
  #madAuth .marca>*:not(.ruta){position:relative}
  #madAuth .logo-fila{display:flex;align-items:center;gap:14px}
  #madAuth .logo{width:54px;height:54px;border-radius:15px;flex:none;background:linear-gradient(135deg,#0057b8,#00a0ad);display:flex;align-items:center;justify-content:center;box-shadow:0 6px 18px rgba(0,0,0,.28),inset 0 0 0 1px rgba(255,255,255,.25)}
  #madAuth .logo svg{width:34px;height:34px}
  #madAuth .nombre{font-size:26px;font-weight:800;letter-spacing:-.3px;line-height:1.05}
  #madAuth .servs{display:inline-block;margin-top:5px;font-size:11.5px;font-weight:700;letter-spacing:2px;padding:3px 9px;border-radius:99px;background:rgba(255,255,255,.14);border:1px solid rgba(255,255,255,.25)}
  #madAuth .hero h2{font-size:34px;line-height:1.15;margin:0 0 14px;font-weight:800;letter-spacing:-.6px;max-width:460px}
  #madAuth .hero>p{font-size:15.5px;line-height:1.5;margin:0 0 30px;color:rgba(255,255,255,.82);max-width:440px}
  #madAuth .ben{list-style:none;margin:0;padding:0;display:grid;gap:16px;max-width:440px}
  #madAuth .ben li{display:flex;gap:13px;align-items:flex-start}
  #madAuth .ben .bi{width:38px;height:38px;border-radius:11px;flex:none;display:flex;align-items:center;justify-content:center;background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.2)}
  #madAuth .ben .bi svg{width:20px;height:20px}
  #madAuth .ben b{display:block;font-size:14.5px;margin-bottom:2px}
  #madAuth .ben span{font-size:13px;color:rgba(255,255,255,.75);line-height:1.4}
  #madAuth .marca .pie{font-size:12px;color:rgba(255,255,255,.65)}
  #madAuth .lado{display:flex;align-items:center;justify-content:center;padding:32px 24px}
  #madAuth .card{width:100%;max-width:410px}
  #madAuth .chip{display:inline-flex;align-items:center;gap:6px;font-size:11.5px;font-weight:700;letter-spacing:.6px;text-transform:uppercase;color:#0057b8;background:#e6f0fb;padding:5px 11px;border-radius:99px;margin-bottom:16px}
  #madAuth .chip::before{content:"";width:7px;height:7px;border-radius:50%;background:#16a34a;box-shadow:0 0 0 3px rgba(22,163,74,.18)}
  #madAuth h3{font-size:25px;line-height:1.2;margin:0 0 6px;color:#0b2545;letter-spacing:-.3px}
  #madAuth .sub,#madAuth .cuerpo p{font-size:14px;color:#5b6b78;margin:0 0 20px;line-height:1.5}
  #madAuth .campo{margin-bottom:15px}
  #madAuth .campo label{display:block;font-size:12.5px;font-weight:700;color:#334155;margin-bottom:6px}
  #madAuth .ctl{position:relative}
  #madAuth .ctl .ico{position:absolute;left:13px;top:50%;transform:translateY(-50%);width:19px;height:19px;color:#8a97a6;pointer-events:none}
  #madAuth .ctl .ico svg{width:100%;height:100%;display:block}
  #madAuth input{width:100%;padding:13px 14px;border:1.5px solid #d3dbe6;border-radius:10px;font-size:16px;background:#fff;color:#111827;outline:none;transition:border-color .15s,box-shadow .15s}
  #madAuth .ctl input{padding-left:42px}
  #madAuth .ctl input[type=password],#madAuth .ctl input.conojo{padding-right:46px}
  #madAuth input:focus{border-color:#0057b8;box-shadow:0 0 0 4px rgba(0,87,184,.14)}
  #madAuth input::placeholder{color:#a3afbd}
  #madAuth input.codigo{text-align:center;letter-spacing:10px;font-size:26px;font-weight:700;padding:14px 8px 14px 18px;margin-bottom:14px}
  #madAuth .ojo{position:absolute;right:6px;top:50%;transform:translateY(-50%);width:38px;height:38px;border:none;background:none;color:#8a97a6;border-radius:8px;cursor:pointer;padding:9px}
  #madAuth .ojo:hover{color:#0057b8;background:#f1f5f9}
  #madAuth .ojo svg{width:100%;height:100%;display:block}
  #madAuth .prim,#madAuth .sec{width:100%;padding:14px;border-radius:10px;font-size:15.5px;font-weight:700;cursor:pointer;border:none;display:flex;align-items:center;justify-content:center;gap:8px;transition:filter .15s,transform .05s}
  #madAuth .prim{background:linear-gradient(135deg,#0057b8,#00479a);color:#fff;box-shadow:0 6px 16px rgba(0,87,184,.28);margin-top:6px}
  #madAuth .prim:hover:not(:disabled){filter:brightness(1.07)}
  #madAuth .prim:active:not(:disabled){transform:translateY(1px)}
  #madAuth .sec{background:#fff;color:#003876;border:2px solid #003876;margin-bottom:14px}
  #madAuth .sec svg{width:20px;height:20px}
  #madAuth button:disabled{opacity:.65;cursor:default}
  #madAuth .error{color:#b42318;font-size:13px;min-height:20px;margin-top:12px;line-height:1.4}
  #madAuth .error:not(:empty){background:#fef3f2;border:1px solid #fecdca;padding:9px 12px;border-radius:9px}
  #madAuth .aviso{font-size:12.5px;color:#92400e;background:#fffbeb;border:1px solid #fde68a;padding:7px 11px;border-radius:8px;margin:-4px 0 12px}
  #madAuth label.rec{display:flex;align-items:center;gap:9px;font-size:13.5px;color:#374151;text-align:left;margin:0 0 14px;cursor:pointer}
  #madAuth label.rec input{width:18px;height:18px;margin:0;padding:0;accent-color:#0057b8}
  #madAuth .qr{display:flex;justify-content:center;margin:8px 0 12px;padding:12px;background:#fff;border:1px solid #e2e8f0;border-radius:12px}
  #madAuth .secreto{font-size:12.5px;color:#5b6b78;background:#f4f6f9;padding:10px 12px;border-radius:9px;word-break:break-all;margin-bottom:14px;line-height:1.5}
  #madAuth .secreto span{font-family:ui-monospace,Menlo,Consolas,monospace;color:#0b2545;font-weight:700}
  #madAuth .pasos{font-size:13px;color:#5b6b78;text-align:left;margin:0 0 12px;padding-left:20px;line-height:1.55}
  #madAuth .seguro{display:flex;align-items:center;justify-content:center;gap:7px;margin-top:26px;font-size:12px;color:#7a8794}
  #madAuth .seguro svg{width:15px;height:15px;color:#16a34a}
  #madAuth .pie-m{display:none}
  @media (max-width:860px){
    #madAuth .wrap{grid-template-columns:1fr;grid-template-rows:auto 1fr}
    #madAuth .marca{padding:22px 22px 26px;border-radius:0 0 26px 26px}
    #madAuth .hero,#madAuth .marca .pie,#madAuth .ruta{display:none}
    #madAuth .logo{width:46px;height:46px;border-radius:13px}
    #madAuth .logo svg{width:29px;height:29px}
    #madAuth .nombre{font-size:22px}
    #madAuth .lado{align-items:flex-start;padding:26px 20px 20px}
    #madAuth h3{font-size:22px}
    #madAuth .pie-m{display:block;text-align:center;font-size:11.5px;color:#8a97a6;margin-top:10px}
  }`;

  function crearUI(titulo) {
    const style = document.createElement('style'); style.textContent = CSS;
    const root = document.createElement('div'); root.id = 'madAuth';
    const bens = MARCA.beneficios.map((b, i) =>
      `<li><span class="bi">${[IC.gps, IC.rayo, IC.escudo][i] || IC.escudo}</span><div><b></b><span></span></div></li>`).join('');
    root.innerHTML = `<div class="wrap">
      <section class="marca">
        <svg class="ruta" viewBox="0 0 520 300" fill="none" aria-hidden="true"><path d="M10 270C90 250 120 170 200 160S320 190 380 120 470 40 510 30" stroke="#7fe3ee" stroke-width="3" stroke-dasharray="3 10" stroke-linecap="round"/><circle cx="10" cy="270" r="7" fill="#fff"/><circle cx="510" cy="30" r="9" fill="#fff"/><circle cx="510" cy="30" r="20" stroke="#7fe3ee" stroke-opacity=".5" stroke-width="2"/></svg>
        <div class="logo-fila"><div class="logo">${IC.pin}</div><div><div class="nombre"></div><span class="servs"></span></div></div>
        <div class="hero"><h2></h2><p></p><ul class="ben">${bens}</ul></div>
        <div class="pie"></div>
      </section>
      <section class="lado"><div class="card">
        <span class="chip"></span>
        <div class="cuerpo"></div>
        <div class="seguro">${IC.lock}<span>Conexión cifrada · Acceso solo para usuarios autorizados</span></div>
        <div class="pie-m"></div>
      </div></section></div>`;
    const t = (sel, txt) => { root.querySelector(sel).textContent = txt; };
    t('.nombre', MARCA.nombre); t('.servs', MARCA.servicios);
    t('.hero h2', MARCA.lema); t('.hero>p', 'Coordina, asigna y sigue cada atención desde un solo lugar.');
    t('.marca .pie', MARCA.pie); t('.pie-m', MARCA.pie);
    t('.chip', titulo);
    root.querySelectorAll('.ben li').forEach((li, i) => {
      li.querySelector('b').textContent = MARCA.beneficios[i][0];
      li.querySelector('div>span').textContent = MARCA.beneficios[i][1];
    });
    document.head.appendChild(style); document.body.appendChild(root);
    return {
      render(html) { root.querySelector('.cuerpo').innerHTML = html; },
      q(sel) { return root.querySelector(sel); },
      quitar() { root.remove(); style.remove(); },
    };
  }

  function iniciar({ rol, titulo }) {
    return new Promise(async (resolve) => {
      // ¿Ya hay una sesión válida para este rol?
      if (almacen.get()) {
        const r = await llamar('/mad/auth/yo');
        if (r.ok && r.data.rol === rol) return resolve(r.data);
        almacen.del();
      }

      const ui = crearUI(titulo || 'Acceso');
      let parcial = null;

      async function enviar(boton, accion) {
        const err = ui.q('.error'); err.textContent = '';
        const txt = boton.textContent;
        boton.disabled = true; boton.textContent = 'Procesando…';
        try { await accion(err); }
        catch (e) { const el = ui.q('.error'); if (el) el.textContent = 'Error de conexión, intenta nuevamente'; }
        finally { boton.disabled = false; boton.textContent = txt; }
      }

      function expirada(r) {
        if (r.status === 401) { pantallaLogin('Tu sesión expiró, vuelve a ingresar'); return true; }
        return false;
      }

      function siguiente(paso) {
        if (paso === 'cambiar_password') pantallaPassword();
        else if (paso === 'enrolar_totp') pantallaEnrolar();
        else pantallaCodigo();
      }

      let huellaAutoIntentada = false;
      async function entrarConHuella() {
        const e0 = ui.q('.error'); if (e0) e0.textContent = '';
        const r = await bio.leer();
        if (!r.ok) {
          if (r.err === 'invalidado') { bio.borrar(); pantallaLogin('Cambió la huella registrada en el celular. Ingresa con tu clave y vuelve a activarla.'); }
          else if (r.err !== 'cancelado') { const e = ui.q('.error'); if (e) e.textContent = 'No se pudo leer la huella. Ingresa con tu clave.'; }
          return;
        }
        let cred = null;
        try { cred = JSON.parse(r.dato); } catch (e) {}
        if (!cred || !cred.u || !cred.t) { bio.borrar(); pantallaLogin('Vuelve a ingresar con tu clave.'); return; }
        const l = await llamar('/mad/auth/biometrico', { usuario: cred.u, token: cred.t });
        if (!l.ok) {
          if (l.status === 401) { bio.borrar(); pantallaLogin(l.data.error || 'Ingresa con tu clave.'); }
          else { const e = ui.q('.error'); if (e) e.textContent = 'Error de conexión, intenta nuevamente'; }
          return;
        }
        if (l.data.usuario.rol !== rol) {
          await llamar('/mad/auth/logout', {}, l.data.token);
          pantallaLogin('Este usuario no tiene acceso a esta pantalla');
          return;
        }
        almacen.set(l.data.token); ui.quitar(); resolve(l.data.usuario);
      }

      function pantallaLogin(mensaje) {
        const conHuella = bio.activo();
        ui.render(`<h3>Iniciar sesión</h3><p class="sub">Ingresa con tu usuario y clave para continuar.</p>
          ${conHuella ? `<button type="button" id="bBio" class="sec">${IC.huella}Entrar con huella</button>` : ''}
          <form novalidate>
          <div class="campo"><label for="u">Usuario</label><div class="ctl"><span class="ico">${IC.user}</span>
            <input id="u" autocomplete="username" autocapitalize="none" autocorrect="off" spellcheck="false" placeholder="Tu usuario"></div></div>
          <div class="campo"><label for="p">Clave</label><div class="ctl"><span class="ico">${IC.lock}</span>
            <input id="p" type="password" autocomplete="current-password" placeholder="Tu clave">
            <button type="button" class="ojo" id="ver" aria-label="Mostrar u ocultar la clave">${IC.ojo}</button></div></div>
          <div class="aviso" id="caps" style="display:none">Bloq Mayús está activado</div>
          <button type="submit" class="prim">Ingresar</button></form><div class="error" role="alert"></div>`);
        ui.q('#ver').onclick = () => { const i = ui.q('#p'); i.type = i.type === 'password' ? 'text' : 'password'; i.focus(); };
        ui.q('#p').addEventListener('keyup', (ev) => {
          try { ui.q('#caps').style.display = ev.getModifierState && ev.getModifierState('CapsLock') ? 'block' : 'none'; } catch (e) {}
        });
        if (!conHuella && !window.MadNativo) setTimeout(() => { try { ui.q('#u').focus(); } catch (e) {} }, 50);
        if (mensaje) ui.q('.error').textContent = mensaje;
        if (conHuella) {
          ui.q('#bBio').onclick = entrarConHuella;
          if (!mensaje && !huellaAutoIntentada) { huellaAutoIntentada = true; setTimeout(entrarConHuella, 300); }
        }
        ui.q('form').onsubmit = (e) => { e.preventDefault(); enviar(ui.q('form button[type=submit]'), async (err) => {
          const r = await llamar('/mad/auth/login', { usuario: ui.q('#u').value, password: ui.q('#p').value,
                                                      token_dispositivo: dispositivo.get() || undefined });
          if (!r.ok) { err.textContent = r.data.error || 'No se pudo ingresar'; return; }
          if (r.data.dispositivo_invalido) dispositivo.del();
          if (r.data.token && r.data.usuario) {            // celular de confianza: entra sin código
            if (r.data.usuario.rol !== rol) {
              await llamar('/mad/auth/logout', {}, r.data.token);
              pantallaLogin('Este usuario no tiene acceso a esta pantalla');
              return;
            }
            almacen.set(r.data.token); ui.quitar(); resolve(r.data.usuario);
            setTimeout(ofrecerHuella, 1200);
            return;
          }
          parcial = r.data.token_parcial;
          siguiente(r.data.siguiente);
        }); };
      }

      function pantallaPassword() {
        ui.render(`<h3>Crea tu nueva clave</h3><p class="sub">Por seguridad, elige una clave de mínimo 10 caracteres, con letras y números.</p>
          <form novalidate>
          <div class="campo"><label for="n1">Nueva clave</label><div class="ctl"><span class="ico">${IC.lock}</span>
            <input id="n1" type="password" autocomplete="new-password" placeholder="Nueva clave"></div></div>
          <div class="campo"><label for="n2">Repite la nueva clave</label><div class="ctl"><span class="ico">${IC.lock}</span>
            <input id="n2" type="password" autocomplete="new-password" placeholder="Repite la nueva clave"></div></div>
          <button type="submit" class="prim">Guardar clave</button></form><div class="error" role="alert"></div>`);
        ui.q('form').onsubmit = (e) => { e.preventDefault(); enviar(ui.q('form button[type=submit]'), async (err) => {
          const n1 = ui.q('#n1').value, n2 = ui.q('#n2').value;
          if (n1 !== n2) { err.textContent = 'Las claves no coinciden'; return; }
          const r = await llamar('/mad/auth/cambiar-password', { nueva_password: n1 }, parcial);
          if (expirada(r)) return;
          if (!r.ok) { err.textContent = r.data.error || 'No se pudo guardar'; return; }
          siguiente(r.data.siguiente);
        }); };
      }

      async function pantallaEnrolar() {
        const r = await llamar('/mad/auth/totp/iniciar', {}, parcial);
        if (expirada(r)) return;
        if (!r.ok) { pantallaLogin(r.data.error || 'No se pudo configurar Google Authenticator'); return; }
        ui.render(`<h3>Activa la verificación en dos pasos</h3><p class="sub">Configura <b>Google Authenticator</b> (obligatorio):</p>
          <ol class="pasos"><li>Instala Google Authenticator en tu celular.</li>
          <li>Toca <b>+</b> y escanea este código QR.</li>
          <li>Escribe el código de 6 dígitos que aparece.</li></ol>
          <div class="qr" id="qr"></div>
          <div class="secreto">¿No puedes escanear? Ingresa esta clave: <span id="sec"></span></div>
          <form novalidate><input id="c" class="codigo" inputmode="numeric" autocomplete="one-time-code" maxlength="6" placeholder="000000">
          ${window.MadNativo ? '<label class="rec"><input type="checkbox" id="rec" checked> Recordar este celular por 30 días</label>' : ''}<button type="submit" class="prim">Activar y entrar</button></form><div class="error" role="alert"></div>`);
        ui.q('#sec').textContent = r.data.secreto;
        if (window.QRCode) new QRCode(ui.q('#qr'), { text: r.data.otpauth_uri, width: 180, height: 180 });
        bindCodigo();
      }

      function pantallaCodigo() {
        ui.render(`<h3>Verificación en dos pasos</h3><p class="sub">Ingresa el código de 6 dígitos de <b>Google Authenticator</b>.</p>
          <form novalidate><input id="c" class="codigo" inputmode="numeric" autocomplete="one-time-code" maxlength="6" placeholder="000000">
          ${window.MadNativo ? '<label class="rec"><input type="checkbox" id="rec" checked> Recordar este celular por 30 días</label>' : ''}<button type="submit" class="prim">Verificar</button></form><div class="error" role="alert"></div>`);
        ui.q('#c').focus();
        bindCodigo();
      }

      function bindCodigo() {
        ui.q('form').onsubmit = (e) => { e.preventDefault(); enviar(ui.q('form button[type=submit]'), async (err) => {
          const r = await llamar('/mad/auth/totp/verificar', { codigo: ui.q('#c').value, recordar: !!(ui.q('#rec') && ui.q('#rec').checked) }, parcial);
          if (expirada(r)) return;
          if (!r.ok) { err.textContent = r.data.error || 'Código incorrecto'; ui.q('#c').value = ''; return; }
          if (r.data.usuario.rol !== rol) {
            await llamar('/mad/auth/logout', {}, r.data.token);
            pantallaLogin('Este usuario no tiene acceso a esta pantalla');
            return;
          }
          if (r.data.token_dispositivo) dispositivo.set(r.data.token_dispositivo);
          almacen.set(r.data.token);
          ui.quitar();
          resolve(r.data.usuario);
          setTimeout(ofrecerHuella, 1200);
        }); };
      }

      pantallaLogin();
    });
  }

  async function cerrarSesion() {
    try { await llamar('/mad/auth/logout', {}); } catch (e) {}
    try { if (window.MadNativo) window.MadNativo.detener(); } catch (e) {}
    almacen.del();
    location.reload();
  }

  const huella = {
    estado() { const d = bio.disponible(); return d !== 'ok' ? d : (bio.activo() ? 'activo' : 'ok'); },
    activar: activarHuella,
    desactivar() { bio.borrar(); },
  };
  const MadAuth = { iniciar, fetch: authFetch, cerrarSesion, paginaLogin: null, huella };
  window.MadAuth = MadAuth;
})();

window.fmtProgramada = function (iso) {
  const TZ = 'America/Lima', d = new Date(iso);
  const dia = x => x.toLocaleDateString('en-CA', { timeZone: TZ });
  const hora = d.toLocaleTimeString('es-PE', { timeZone: TZ, hour: '2-digit', minute: '2-digit' });
  if (dia(d) === dia(new Date())) return `Hoy ${hora}`;
  if (dia(d) === dia(new Date(Date.now() + 86400000))) return `Mañana ${hora}`;
  return d.toLocaleDateString('es-PE', { timeZone: TZ, weekday: 'short', day: '2-digit', month: '2-digit' }) + ` ${hora}`;
};
