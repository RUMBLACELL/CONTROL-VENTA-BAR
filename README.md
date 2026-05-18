<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <title>POS Bar - Dark Mode Dinámico</title>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <style>
        /* COLORES MODO OSCURO */
        :root { 
            --bg-body: #121212; 
            --bg-card: #1e1e1e;
            --bg-panel: #252525;
            --text-main: #e0e0e0;
            --gold: #c5a059; 
            --green: #2ecc71; 
            --purple: #9b59b6; 
            --orange: #e67e22; 
            --red: #e74c3c; 
            --blue: #3498db;
            --border: #333;
        }

        body { 
            font-family: 'Segoe UI', sans-serif; 
            background: var(--bg-body); 
            color: var(--text-main);
            margin: 0; padding: 20px; user-select: none; 
        }

        .container { max-width: 1200px; margin: auto; }
        h1 { text-align: center; color: var(--gold); text-transform: uppercase; letter-spacing: 2px; margin-bottom: 10px; }

        /* CRONÓMETRO ESTILO */
        .cronometro-container {
            background: var(--bg-panel);
            border: 1px solid var(--gold);
            border-radius: 12px;
            padding: 15px;
            text-align: center;
            margin-bottom: 25px;
            max-width: 350px;
            margin-left: auto;
            margin-right: auto;
            box-shadow: 0 0 15px rgba(197, 160, 89, 0.2);
            transition: 0.3s;
        }
        .alerta-activa {
            background: #441111 !important;
            border-color: var(--red) !important;
            animation: pulse-red 1s infinite;
        }
        @keyframes pulse-red {
            0% { box-shadow: 0 0 5px var(--red); }
            50% { box-shadow: 0 0 20px var(--red); }
            100% { box-shadow: 0 0 5px var(--red); }
        }

        #display-tiempo {
            font-family: 'Courier New', monospace;
            font-size: 35px;
            color: var(--gold);
            font-weight: bold;
            display: block;
            margin-bottom: 10px;
        }
        .btn-cron {
            padding: 8px 12px;
            border: none;
            border-radius: 5px;
            cursor: pointer;
            font-weight: bold;
            margin: 0 3px;
            font-size: 11px;
        }
        .btn-start { background: var(--green); color: #000; }
        .btn-pause { background: var(--orange); color: #000; }
        .btn-reset { background: var(--red); color: #fff; }

        /* Fichas y Descuento */
        .fichas-container { display: flex; gap: 10px; justify-content: center; margin-bottom: 25px; flex-wrap: wrap; }
        .btn-ficha { 
            padding: 15px 20px; font-size: 16px; font-weight: bold; color: white; 
            border: none; border-radius: 8px; cursor: pointer; transition: 0.3s; min-width: 120px;
            box-shadow: 0 4px 15px rgba(0,0,0,0.3);
        }
        .btn-ficha:hover { filter: brightness(1.2); transform: translateY(-2px); }
        .f-2 { background: var(--purple); } .f-5 { background: var(--orange); } .f-10 { background: var(--red); }
        .f-15 { background: #001f3f; border: 2px solid var(--gold); }
        .f-desc { background: #444; border: 2px dashed var(--red); color: var(--red); }
        .f-manual { background: #222; border: 2px solid var(--orange); color: var(--orange); }

        /* SECCIÓN CONFIGURACIÓN */
        .config-header {
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 15px;
            margin-bottom: 15px;
            color: var(--gold);
        }
        .icon-gear { font-size: 24px; animation: rotate-gear 8s infinite linear; display: inline-block; cursor: pointer; }
        
        @keyframes rotate-gear {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }

        .btn-config-nombres {
            background: #333; color: var(--gold); border: 1px solid var(--gold);
            padding: 6px 14px; border-radius: 4px; cursor: pointer; font-weight: bold; font-size: 13px;
        }

        .cuadros-fichas-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
            gap: 15px;
            margin-bottom: 30px;
        }
        .cuadro-ficha {
            background: var(--bg-card);
            border: 1px solid var(--border);
            border-radius: 10px;
            padding: 15px;
            text-align: center;
            box-shadow: 0 4px 10px rgba(0,0,0,0.4);
            border-top: 4px solid var(--gold);
        }
        .cuadro-nombre { font-weight: bold; font-size: 16px; margin-bottom: 10px; color: var(--gold); }
        .cuadro-monto { font-size: 22px; font-weight: bold; color: var(--text-main); margin-top: 5px; }

        /* Grilla Productos */
        .grid-productos { display: grid; grid-template-columns: repeat(auto-fill, minmax(160px, 1fr)); gap: 15px; margin-bottom: 30px; }
        .producto-card { 
            background: var(--bg-card); border-radius: 12px; padding: 15px; text-align: center; 
            box-shadow: 0 6px 12px rgba(0,0,0,0.5); display: flex; flex-direction: column; 
            justify-content: space-between; height: 225px; cursor: pointer; border: 2px solid transparent; transition: 0.3s;
            position: relative;
        }
        .seleccionado { border-color: var(--gold) !important; background: #2a261e !important; }
        
        .agotado { 
            opacity: 0.2; 
            filter: grayscale(1); 
            pointer-events: none; 
            background: #000 !important;
        }
        
        .img-container { width: 100%; height: 100px; margin-bottom: 10px; position: relative; }
        .img-container img { width: 100%; height: 100%; object-fit: contain; border-radius: 6px; }
        
        /* Botón para subir fotos */
        .btn-subir-foto {
            position: absolute; bottom: -5px; right: -5px;
            background: rgba(0, 0, 0, 0.75); color: var(--gold);
            border: 1px solid var(--gold); border-radius: 50%;
            width: 26px; height: 26px; font-size: 12px;
            display: flex; align-items: center; justify-content: center;
            cursor: pointer; transition: 0.2s; z-index: 10;
        }
        .btn-subir-foto:hover { transform: scale(1.1); background: var(--gold); color: #000; }

        .nombre { font-weight: bold; font-size: 14px; color: var(--text-main); }
        .precio { color: var(--green); font-weight: bold; font-size: 16px; margin-top: 5px; }

        .paneles-inferiores { display: grid; grid-template-columns: 1.2fr 0.8fr; gap: 20px; }
        .panel { background: var(--bg-panel); padding: 20px; border-radius: 12px; border: 1px solid var(--border); }
        
        .panel-header-flex {
            display: flex;
            justify-content: space-between;
            align-items: center;
            border-bottom: 1px solid var(--border);
            padding-bottom: 10px;
            margin-bottom: 15px;
        }

        .input-fecha {
            background: #1a1a1a; color: var(--gold); border: 1px solid var(--border);
            padding: 6px 12px; border-radius: 6px; font-weight: bold; outline: none; cursor: pointer;
        }

        table { width: 100%; border-collapse: collapse; color: var(--text-main); }
        th { background: #1a1a1a; padding: 12px; text-align: center; color: var(--gold); }
        td { border-bottom: 1px solid var(--border); padding: 10px; text-align: center; }

        .total-box-container {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-top: 15px;
            gap: 10px;
            flex-wrap: wrap;
        }

        .total-box { 
            flex-grow: 1;
            background: #000; color: var(--green); padding: 20px; border-radius: 8px; 
            text-align: right; font-size: 28px; font-weight: bold; 
            border-left: 5px solid var(--green);
        }

        .btn-excel {
            background: #1d6f42; color: white; border: none; padding: 15px 20px; 
            border-radius: 8px; font-weight: bold; cursor: pointer; height: 100%;
            transition: 0.3s; display: flex; align-items: center; gap: 8px;
        }
        .btn-excel:hover { background: #155231; transform: scale(1.02); }

        .btn-cerrar-venta {
            background: var(--orange); color: black; border: none; padding: 15px 20px;
            border-radius: 8px; font-weight: bold; cursor: pointer; height: 100%;
            transition: 0.3s; display: flex; align-items: center; gap: 8px;
        }
        .btn-cerrar-venta:hover { filter: brightness(1.1); transform: scale(1.02); }

        .btn-reiniciar-almacen {
            background: #c0392b; color: white; border: none; padding: 6px 12px;
            border-radius: 6px; font-weight: bold; cursor: pointer; font-size: 12px;
            transition: 0.2s;
        }
        .btn-reiniciar-almacen:hover { background: #e74c3c; }
        
        /* Estado de Bloqueo por Cierre */
        .bloqueado {
            opacity: 0.4;
            pointer-events: none !important;
        }
        
        /* Deshabilitar botones inferiores cuando está bloqueado */
        .bloqueo-inferior {
            opacity: 0.4 !important;
            pointer-events: none !important;
            cursor: not-allowed !important;
        }

        .log-ajuste {
            font-size: 11px;
            color: #ffb703;
            display: block;
            margin-top: 4px;
            font-weight: normal;
        }
        
        .btn-mini { padding: 6px 12px; border-radius: 4px; border: none; cursor: pointer; font-weight: bold; }
        .btn-del { background: var(--red); color: white; }

        /* ESTILOS DE LA VENTANA EMERGENTE PERSONALIZADA */
        .modal-personal {
            display: none; position: fixed; top: 0; left: 0; width: 100%; height: 100%;
            background: rgba(0,0,0,0.85); z-index: 10000; justify-content: center; align-items: center;
        }
        .modal-personal-contenido {
            background: #1e1e1e; border: 2px solid var(--gold); border-radius: 12px;
            width: 90%; max-width: 650px; max-height: 85vh; padding: 25px; overflow-y: auto;
            box-shadow: 0 0 25px rgba(197, 160, 89, 0.4); color: #fff; font-family: monospace;
        }
        .modal-personal-titulo { color: var(--gold); font-size: 18px; text-align: center; font-weight: bold; margin-bottom: 20px; border-bottom: 1px solid var(--border); padding-bottom: 10px; }
        .modal-item-persona { margin-bottom: 25px; padding-bottom: 15px; border-bottom: 1px dashed #444; }
        .modal-persona-header { font-size: 15px; font-weight: bold; color: #fff; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; background: #2a2a2a; padding: 6px 10px; border-radius: 4px; }
        .modal-persona-total { color: var(--green); }
        .modal-persona-mov { padding-left: 15px; color: #bbb; font-size: 13px; margin: 4px 0; }
        .modal-personal-botones { display: flex; gap: 10px; margin-top: 20px; justify-content: flex-end; }
        .btn-modal { padding: 10px 15px; border: none; border-radius: 6px; font-weight: bold; cursor: pointer; }
        .btn-modal-cerrar { background: #444; color: white; }
        .btn-modal-config { background: var(--gold); color: black; }
        .btn-eliminar-persona { background: var(--red); color: white; border: none; padding: 3px 8px; font-size: 11px; border-radius: 4px; cursor: pointer; font-weight: bold; margin-left: 10px; }
        .btn-eliminar-persona:hover { filter: brightness(1.2); }

        ::-webkit-scrollbar { width: 8px; }
        ::-webkit-scrollbar-track { background: #121212; }
        ::-webkit-scrollbar-thumb { background: #333; border-radius: 10px; }

        /* ESTILO EXCLUSIVO OCULTO DE IMPRESIÓN */
        @media print {
            body { background: white !important; color: black !important; padding: 0; margin: 0; }
            .container { display: none !important; }
            .modal-personal { display: none !important; }
            #seccion-ticket { 
                display: block !important; 
                width: 75mm; 
                padding: 4mm; 
                font-family: 'Courier New', monospace; 
                font-size: 12px;
                color: black !important;
            }
            .linea-ticket { border-bottom: 1px dashed black; margin: 6px 0; }
            table.tabla-ticket { width: 100%; }
            table.tabla-ticket td { padding: 4px 0; font-size: 11px; color: black !important; }
        }
    </style>
</head>
<body>

<div id="seccion-ticket" style="display: none;"></div>

<div id="modalReportePersonal" class="modal-personal">
    <div class="modal-personal-contenido">
        <div class="modal-personal-titulo" id="modalTituloFecha">REPORTE DE PERSONAL</div>
        <div id="modalCuerpoPersonal"></div>
        <div class="modal-personal-botones">
            <button class="btn-modal btn-modal-cerrar" onclick="cerrarModalPersonal()">Cerrar Ventana</button>
            <button class="btn-modal btn-modal-config" onclick="reconfigurarEstructuraPersonal()">⚙️ Añadir Nuevo Personal</button>
        </div>
    </div>
</div>

<div class="container">
    <h1>Bar Registro - Modo Oscuro</h1>

    <div class="cronometro-container" id="caja-cron">
        <span id="display-tiempo">00:00:00</span>
        <button class="btn-cron btn-start" onclick="iniciarCronometro()">INICIAR</button>
        <button class="btn-cron btn-pause" onclick="pausarCronometro()">PAUSAR</button>
        <button class="btn-cron btn-reset" onclick="reiniciarCronometro()">REINICIAR</button>
    </div>

    <div id="bloqueVentas">
        <div class="fichas-container">
            <button class="btn-ficha f-2" onclick="sumarFicha(2)">FICHA S/ 2</button>
            <button class="btn-ficha f-5" onclick="sumarFicha(5)">FICHA S/ 5</button>
            <button class="btn-ficha f-10" onclick="sumarFicha(10)">FICHA S/ 10</button>
            <button class="btn-ficha f-15" onclick="sumarFicha(15, true)">FICHA CORONA</button>
            <button class="btn-ficha f-desc" onclick="aplicarDescuento(20)">DESC. CUARTO S/ 20</button>
            <button class="btn-ficha f-manual" onclick="descuentoManual()">DESC. MANUAL</button>
        </div>

        <div class="config-header">
            <span class="icon-gear" onclick="toggleCuadros()">⚙️</span>
            <button class="btn-config-nombres" onclick="configurarPersonal()">Configurar Personal</button>
        </div>
        
        <div class="cuadros-fichas-grid" id="seccionCuadros"></div>
        <div id="panel" class="grid-productos"></div>
    </div>

    <div class="paneles-inferiores">
        <div class="panel">
            <div class="panel-header-flex">
                <h3>Ventas Recientes</h3>
                <input type="date" id="filtroFecha" class="input-fecha" onchange="dibujarVentas(); actualizarCuadrosFichas(); checkBloqueoFecha();">
            </div>
            <div style="max-height: 350px; overflow-y: auto;">
                <table id="tablaVentas">
                    <thead><tr><th>Hora</th><th>Concepto</th><th>Monto</th><th>X</th></tr></thead>
                    <tbody></tbody>
                </table>
            </div>
            <div class="total-box-container">
                <button class="btn-excel" onclick="exportarExcel()">📊 Descargar Excel</button>
                <button class="btn-excel" style="background:#2980b9;" onclick="imprimirVoucher()">🖨️ Imprimir Voucher</button>
                <button class="btn-cerrar-venta" id="btnAccionTurno" onclick="manejarCierreTurno()">🔒 Cerrar Venta (Turno)</button>
                <div class="total-box">TOTAL TURNO: <span id="sumaTotal">S/ 0.00</span></div>
            </div>
        </div>

        <div class="panel">
            <div class="panel-header-flex" style="border-bottom:none; padding-bottom:0; margin-bottom:10px;">
                <h3>Estado de Almacén</h3>
                <button class="btn-reiniciar-almacen" id="btnReiniciarAlmacen" onclick="reiniciarAlmacenACero()">🔄 Reiniciar Almacén a 0</button>
            </div>
            <div style="max-height: 450px; overflow-y: auto;">
                <table id="tablaStock">
                    <thead><tr><th>Producto</th><th>Stock</th><th>Ajuste</th></tr></thead>
                    <tbody></tbody>
                </table>
            </div>
        </div>
    </div>
</div>

<input type="file" id="inputFotoOculto" accept="image/*" style="display: none;" onchange="procesarFotoSeleccionada(event)">

<script>
    // --- CONTRASEÑA DEL SISTEMA ---
    const PASS_SISTEMA = "1234";

    // --- LÓGICA CRONÓMETRO ---
    let tiempoInicio;
    let tiempoTranscurrido = 0;
    let intervaloTiempo;
    let alertaLanzada = false;

    function iniciarCronometro() {
        if (!intervaloTiempo) {
            tiempoInicio = Date.now() - tiempoTranscurrido;
            intervaloTiempo = setInterval(actualizarCronometro, 1000);
        }
    }
    function pausarCronometro() {
        clearInterval(intervaloTiempo);
        intervaloTiempo = null;
    }
    function reiniciarCronometro() {
        clearInterval(intervaloTiempo);
        intervaloTiempo = null;
        tiempoTranscurrido = 0;
        alertaLanzada = false;
        document.getElementById("display-tiempo").innerText = "00:00:00";
        document.getElementById("caja-cron").classList.remove("alerta-activa");
    }
    function actualizarCronometro() {
        tiempoTranscurrido = Date.now() - tiempoInicio;
        let seg = Math.floor(tiempoTranscurrido / 1000);
        let h = Math.floor(seg / 3600);
        let m = Math.floor((seg % 3600) / 60);
        let s = seg % 60;
        if (seg >= 900 && !alertaLanzada) {
            document.getElementById("caja-cron").classList.add("alerta-activa");
            alert("⚠️ ¡ATENCIÓN! Han pasado 15 minutos.");
            alertaLanzada = true;
        }
        document.getElementById("display-tiempo").innerText = 
            `${h.toString().padStart(2,'0')}:${m.toString().padStart(2,'0')}:${s.toString().padStart(2,'0')}`;
    }

    // --- LÓGICA EXCEL ---
    function exportarExcel() {
        const fechaFiltro = document.getElementById('filtroFecha').value;
        const datosFiltrados = historial.filter(h => h.fecha === fechaFiltro && !h.esDescuento);
        if (datosFiltrados.length === 0) return alert("No hay ventas para esta fecha.");
        let sumaTotalFinal = 0;
        const reporte = datosFiltrados.map(h => {
            const persona = personalActivo.find(p => p.id === h.cuadroDestino);
            sumaTotalFinal += h.total;
            return {
                "Fecha": h.fecha,
                "Hora": h.hora,
                "Concepto": h.conceptoPublico || h.concepto, 
                "Personal/Cuadro": persona ? persona.nombre : "N/A",
                "Monto Ficha": h.valorFicha,
                "Total Movimiento": h.total
            };
        });
        reporte.push({});
        reporte.push({"Concepto": "TOTAL GENERAL DEL TURNO", "Total Movimiento": sumaTotalFinal});
        const worksheet = XLSX.utils.json_to_sheet(reporte);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "Reporte");
        XLSX.writeFile(workbook, `Reporte_Bar_${fechaFiltro}.xlsx`);
    }

    // --- LÓGICA VOUCHER ---
    function imprimirVoucher() {
        const fechaFiltro = document.getElementById('filtroFecha').value;
        const datosFiltrados = historial.filter(h => h.fecha === fechaFiltro && !h.esDescuento);
        if (datosFiltrados.length === 0) return alert("No hay datos para imprimir.");

        let sumaTotalFinal = 0;
        let acumulador = {};

        datosFiltrados.forEach(h => {
            sumaTotalFinal += h.total;
            let conceptoImpresion = h.conceptoPublico || h.concepto;
            if (acumulador[conceptoImpresion]) {
                acumulador[conceptoImpresion].cantidad += 1;
                acumulador[conceptoImpresion].total += h.total;
            } else {
                acumulador[conceptoImpresion] = { cantidad: 1, total: h.total };
            }
        });

        let filasHTML = "";
        for (let concepto in acumulador) {
            filasHTML += `
                <tr>
                    <td style="text-align:left;">(${acumulador[concepto].cantidad}) ${concepto}</td>
                    <td style="text-align:right;">S/ ${acumulador[concepto].total.toFixed(2)}</td>
                </tr>
            `;
        }

        const divTicket = document.getElementById('seccion-ticket');
        divTicket.innerHTML = `
            <div style="text-align:center; font-weight:bold; font-size:15px;">BAR</div>
            <div class="linea-ticket"></div>
            <div><b>FECHA:</b> ${fechaFiltro}</div>
            <div class="linea-ticket"></div>
            <table class="tabla-ticket">
                <tbody>${filasHTML}</tbody>
            </table>
            <div class="linea-ticket"></div>
            <div style="text-align:right; font-weight:bold; font-size:13px;">TOTAL: S/ ${sumaTotalFinal.toFixed(2)}</div>
        `;

        window.print();
    }

    // --- LÓGICA SISTEMA ---
    const productos = JSON.parse(localStorage.getItem('bar_productos')) || [
        { id: 1, nombre: 'Cristal', precio: 10, stock: 24 },
        { id: 2, nombre: 'Pilsen', precio: 10, stock: 24 },
        { id: 3, nombre: 'Cusqueña', precio: 12, stock: 24 },
        { id: 4, nombre: 'Corona', precio: 15, stock: 24 },
        { id: 5, nombre: 'Gaseosa', precio: 5, stock: 12 },
        { id: 6, nombre: 'Cigarros', precio: 2, stock: 40 },
        { id: 7, nombre: 'Chistriz', precio: 3, stock: 20 },
        { id: 8, nombre: 'Cuates', precio: 3, stock: 20 },
        { id: 9, nombre: 'Agua', precio: 3, stock: 15 },
        { id: 10, nombre: 'Piqueos', precio: 5, stock: 10 }
    ];

    let historial = JSON.parse(localStorage.getItem('bar_historial')) || [];
    let turnosCerrados = JSON.parse(localStorage.getItem('bar_turnos_cerrados')) || {};
    let seleccionado = null;
    let timer = null;
    let personalActivo = JSON.parse(localStorage.getItem('personalActivo')) || [{ id: 1, nombre: 'Persona 1' }];
    let idProductoParaFoto = null;

    document.getElementById('filtroFecha').value = new Date().toISOString().split('T')[0];

    function guardarDatosLocales() {
        localStorage.setItem('bar_productos', JSON.stringify(productos));
        localStorage.setItem('bar_historial', JSON.stringify(historial));
        localStorage.setItem('bar_turnos_cerrados', JSON.stringify(turnosCerrados));
    }

    function dibujarCuadrosEstructurales() {
        const contenedor = document.getElementById('seccionCuadros');
        contenedor.innerHTML = personalActivo.map(p => `
            <div class="cuadro-ficha">
                <div class="cuadro-nombre">${p.nombre}</div>
                <div class="cuadro-monto" id="monto-dinamico-${p.id}">S/ 0.00</div>
            </div>
        `).join('');
    }

    function configurarPersonal() {
        const fechaFiltro = document.getElementById('filtroFecha').value;
        document.getElementById('modalTituloFecha').innerText = `--- REPORTE DE PERSONAL Y FICHAS (${fechaFiltro}) ---`;
        
        let htmlContenido = "";
        
        personalActivo.forEach(p => {
            let movimientos = historial.filter(h => h.fecha === fechaFiltro && h.cuadroDestino === p.id);
            let totalPersona = movimientos.reduce((acc, curr) => acc + curr.valorFicha, 0);
            
            htmlContenido += `
                <div class="modal-item-persona">
                    <div class="modal-persona-header">
                        <span>PERSONAL: <b>${p.nombre.toUpperCase()}</b></span>
                        <div>
                            <span class="modal-persona-total">SUMA FICHAS: S/ ${totalPersona.toFixed(2)}</span>
                            <button class="btn-eliminar-persona" onclick="eliminarPersonaDirecto(${p.id}, '${p.nombre}')">❌ Eliminar</button>
                        </div>
                    </div>
                    <div><b>[ HISTORIAL DE MOVIMIENTOS ]:</b></div>
            `;
            
            if (movimientos.length === 0) {
                htmlContenido += `<div class="modal-persona-mov">   • Sin movimientos registrados hoy.</div>`;
            } else {
                movimientos.forEach(m => {
                    let prefijo = m.esDescuento ? "[DESCUENTO] " : "";
                    htmlContenido += `<div class="modal-persona-mov">   • [${m.hora}] ${prefijo}Ficha S/ ${m.valorFicha.toFixed(2)} -> ${m.concepto.split(' (')[0]}</div>`;
                });
            }
            
            htmlContenido += `</div>`;
        });
        
        document.getElementById('modalCuerpoPersonal').innerHTML = htmlContenido;
        document.getElementById('modalReportePersonal').style.display = "flex";
    }

    function eliminarPersonaDirecto(id, nombre) {
        if (!confirm(`¿Estás seguro de que deseas eliminar a "${nombre}" del sistema?\n(Los registros de ventas previos no se borrarán, pero ya no aparecerá en la interfaz activa).`)) return;
        
        personalActivo = personalActivo.filter(p => p.id !== id);
        localStorage.setItem('personalActivo', JSON.stringify(personalActivo));
        
        dibujarCuadrosEstructurales();
        actualizarCuadrosFichas();
        configurarPersonal();
    }

    function cerrarModalPersonal() {
        document.getElementById('modalReportePersonal').style.display = "none";
    }

    function reconfigurarEstructuraPersonal() {
        cerrarModalPersonal();
        let pass = prompt("Ingresa la contraseña para añadir nuevo personal:");
        if (pass !== PASS_SISTEMA) return alert("Contraseña incorrecta.");

        let quiereAnadir = confirm("¿Quieres añadir un nuevo personal aparte de los que ya están agregados?");
        if (!quiereAnadir) return;

        let nombreNuevo = prompt("Ingresa el nombre del nuevo personal:");
        if (!nombreNuevo || nombreNuevo.trim() === "") {
            alert("Nombre inválido. No se agregó a nadie.");
            return;
        }

        let idUnicoNuevo = Date.now() + Math.floor(Math.random() * 1000);
        
        personalActivo.push({ id: idUnicoNuevo, nombre: nombreNuevo.trim() });
        localStorage.setItem('personalActivo', JSON.stringify(personalActivo));
        
        dibujarCuadrosEstructurales();
        actualizarCuadrosFichas();
        alert(`¡"${nombreNuevo}" ha sido añadido con éxito en S/ 0.00!`);
    }

    function render() {
        const contenedor = document.getElementById('panel');
        contenedor.innerHTML = productos.map(p => {
            const agotadoClass = p.stock <= 0 ? 'agotado' : '';
            const img = localStorage.getItem(`img_${p.id}`) || 'https://via.placeholder.com/100/1e1e1e/gold?text=Logo';
            return `
            <div class="producto-card ${seleccionado?.id === p.id ? 'seleccionado' : ''} ${agotadoClass}" onclick="manejarClicProducto(${p.id})">
                <div class="img-container">
                    <img src="${img}">
                    <div class="btn-subir-foto" title="Cambiar foto" onclick="solicitarFoto(event, ${p.id})">📷</div>
                </div>
                <div class="nombre">${p.nombre}</div>
                <div class="precio">S/ ${p.precio.toFixed(2)}</div>
            </div>
        `}).join('');
        dibujarStock();
    }

    function solicitarFoto(event, id) {
        event.stopPropagation(); 
        
        let pass = prompt("Ingresa la contraseña para cambiar la foto de este producto:");
        if (pass !== PASS_SISTEMA) {
            alert("Contraseña incorrecta. Acción denegada.");
            return;
        }

        idProductoParaFoto = id;
        
        setTimeout(() => {
            document.getElementById('inputFotoOculto').click();
        }, 50);
    }

    function manejarClicProducto(id) {
        let p = productos.find(x => x.id === id);
        if (p.stock <= 0) return;
        if (timer == null) {
            timer = setTimeout(() => {
                timer = null;
                seleccionado = (seleccionado?.id === id) ? null : p;
                render();
            }, 250);
        } else {
            clearTimeout(timer);
            timer = null;
            seleccionado = null;
            venderDirecto(p);
        }
    }

    function venderDirecto(p) {
        if (p.stock > 0) {
            p.stock--;
            registrar(p.id, `Venta Directa: ${p.nombre} (S/ ${p.precio.toFixed(2)})`, `Venta Directa: ${p.nombre} (S/ ${p.precio.toFixed(2)})`, p.precio, 0, null, false);
            render();
        }
    }

    function obtenerPersonaPorIndicePublico() {
        let msg = "Asignar a:\n" + personalActivo.map((p, index) => `${index + 1}: ${p.nombre}`).join('\n');
        let entrada = prompt(msg, "1");
        
        if (entrada === null) return null;
        let indice = parseInt(entrada) - 1; 
        
        if (isNaN(indice) || indice < 0 || indice >= personalActivo.length) {
            alert("Selección inválida.");
            return null;
        }
        return personalActivo[indice]; 
    }

    function sumarFicha(monto, esCorona = false) {
        if (esCorona && seleccionado?.nombre !== 'Corona') return alert("Solo con Corona");
        if (seleccionado && seleccionado.stock <= 0) return alert("Agotado");
        
        let persona = obtenerPersonaPorIndicePublico();
        if (!persona) return;
        
        let conceptoInterno = seleccionado ? 
            `${seleccionado.nombre} (S/ ${seleccionado.precio.toFixed(2)}) + Ficha S/ ${monto.toFixed(2)} (${persona.nombre})` : 
            `Ficha S/ ${monto.toFixed(2)} (${persona.nombre})`;
            
        let conceptopublico = seleccionado ? 
            `${seleccionado.nombre} (S/ ${seleccionado.precio.toFixed(2)}) + Ficha S/ ${monto.toFixed(2)}` : 
            `Ficha S/ ${monto.toFixed(2)}`;

        let total = (seleccionado?.precio || 0) + monto;
        if (seleccionado) seleccionado.stock--;
        registrar(seleccionado?.id, conceptoInterno, conceptopublico, total, monto, persona.id, false);
        seleccionado = null; render();
    }

    function aplicarDescuento(monto) {
        let persona = obtenerPersonaPorIndicePublico();
        if (!persona) return;
        registrar(null, `Desc. Cuarto S/ ${monto.toFixed(2)} (${persona.nombre})`, `Desc. Cuarto S/ ${monto.toFixed(2)}`, 0, -monto, persona.id, true);
    }

    function descuentoManual() {
        let monto = prompt("¿Cuánto dinero deseas restar?", "0");
        if (monto === null || isNaN(monto) || monto <= 0) return;
        
        let persona = obtenerPersonaPorIndicePublico();
        if (!persona) return;

        registrar(null, `Desc. Manual S/ ${parseFloat(monto).toFixed(2)} (${persona.nombre})`, `Desc. Manual S/ ${parseFloat(monto).toFixed(2)}`, 0, -parseFloat(monto), persona.id, true);
    }

    function registrar(pId, concepto, conceptoPublico, total, valorFicha, cuadroDestino, esDescuento = false) {
        historial.unshift({ 
            id: Date.now(),
            fecha: document.getElementById('filtroFecha').value,
            hora: new Date().toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'}),
            concepto, conceptoPublico, total, valorFicha, cuadroDestino, prodId: pId, esDescuento
        });
        guardarDatosLocales();
        dibujarVentas(); actualizarCuadrosFichas();
    }

    function dibujarVentas() {
        const fecha = document.getElementById('filtroFecha').value;
        const bloqueado = turnosCerrados[fecha] === true;
        const tbody = document.querySelector('#tablaVentas tbody');
        let suma = 0;
        
        tbody.innerHTML = historial.filter(h => h.fecha === fecha && !h.esDescuento).map(h => {
            suma += h.total;
            let mostrarTexto = h.conceptoPublico || h.concepto;
            let claseBloqueoBtn = bloqueado ? "bloqueo-inferior" : "";
            return `<tr>
                <td>${h.hora}</td>
                <td style="text-align:left; padding-left:15px;">${mostrarTexto}</td>
                <td style="color:var(--green); font-weight:bold">S/ ${h.total.toFixed(2)}</td>
                <td><button class="btn-mini btn-del ${claseBloqueoBtn}" onclick="borrar(${h.id})">X</button></td>
            </tr>`;
        }).join('');
        document.getElementById('sumaTotal').innerText = `S/ ${suma.toFixed(2)}`;
    }

    function actualizarCuadrosFichas() {
        const fecha = document.getElementById('filtroFecha').value;
        personalActivo.forEach(p => {
            let total = historial.filter(h => h.fecha === fecha && h.cuadroDestino === p.id)
                                 .reduce((acc, curr) => acc + curr.valorFicha, 0);
            
            const elementoMonto = document.getElementById(`monto-dinamico-${p.id}`);
            if (elementoMonto) {
                elementoMonto.innerText = `S/ ${total.toFixed(2)}`;
            }
        });
    }

    function dibujarStock() {
        const fecha = document.getElementById('filtroFecha').value;
        const bloqueado = turnosCerrados[fecha] === true;
        const tbody = document.querySelector('#tablaStock tbody');
        let claseBloqueoBtn = bloqueado ? "bloqueo-inferior" : "";

        tbody.innerHTML = productos.map(p => {
            let txtAjuste = localStorage.getItem(`ajuste_stock_${p.id}`) || "";
            let logHTML = txtAjuste ? `<span class="log-ajuste">${txtAjuste}</span>` : "";

            return `
                <tr>
                    <td style="text-align:left">
                        <b>${p.nombre}</b>
                        ${logHTML}
                    </td>
                    <td>${p.stock}</td>
                    <td><button class="btn-mini btn-edit ${claseBloqueoBtn}" onclick="ajustar(${p.id})">Ajuste</button></td>
                </tr>
            `;
        }).join('');
    }

    function ajustar(id) {
        const pass = prompt("Ingresa la contraseña para registrar el ingreso de stock:");
        if (pass !== PASS_SISTEMA) return alert("Contraseña incorrecta.");

        let prod = productos.find(x => x.id === id);
        
        setTimeout(() => {
            const entrada = prompt(`¿Cuánta cantidad de "${prod.nombre}" está INGRESANDO al almacén actualmente?`, "0");
            
            if (entrada !== null && entrada.trim() !== "") { 
                let cantidadIngreso = parseInt(entrada.trim());

                if (isNaN(cantidadIngreso) || cantidadIngreso < 0) {
                    alert("Por favor, ingresa una cantidad numérica válida mayor o igual a 0.");
                    return;
                }

                let nuevoStock = prod.stock + cantidadIngreso;

                let mensajeAjuste = "";
                if (cantidadIngreso > 0) {
                    mensajeAjuste = `[Ingresó: +${cantidadIngreso} | Dejó: ${nuevoStock}]`;
                } else {
                    mensajeAjuste = `[Dejó: ${nuevoStock}]`;
                }

                localStorage.setItem(`ajuste_stock_${id}`, mensajeAjuste);

                prod.stock = nuevoStock; 
                guardarDatosLocales();
                render(); 
            }
        }, 100);
    }

    // --- AGREGADO: FUNCIÓN EXCLUSIVA PARA REINICIAR SOLO EL ALMACÉN DE CERO ---
    function reiniciarAlmacenACero() {
        const pass = prompt("Ingresa la contraseña para REINICIAR TODO EL ALMACÉN A 0:");
        if (pass !== PASS_SISTEMA) return alert("Contraseña incorrecta. Acción denegada.");

        if (!confirm("⚠️ ¿Estás completamente seguro de poner TODOS los productos del almacén en 0?\n(Esto no afectará tus ventas del día, fotos, cuadros ni personal activo).")) return;

        productos.forEach(p => {
            p.stock = 0;
            // Limpiar los registros de texto individuales [Ingresó / Dejó]
            localStorage.removeItem(`ajuste_stock_${p.id}`);
        });

        guardarDatosLocales();
        render();
        alert("¡El inventario de almacén se ha reiniciado por completo a 0 unidades!");
    }

    function borrar(id) {
        if(!confirm("¿Confirmas que deseas eliminar este registro?")) return;
        
        let item = historial.find(h => h.id === id);
        if(item?.prodId) {
            let p = productos.find(x => x.id === item.prodId);
            if(p) p.stock++;
        }
        historial = historial.filter(h => h.id !== id);
        guardarDatosLocales();
        render(); 
        dibujarVentas(); 
        actualizarCuadrosFichas();
    }

    function manejarCierreTurno() {
        const fechaActual = document.getElementById('filtroFecha').value;
        
        if (turnosCerrados[fechaActual]) {
            let pass = prompt("El turno está cerrado. Ingresa la contraseña para DESBLOQUEARLO:");
            if (pass === PASS_SISTEMA) {
                turnosCerrados[fechaActual] = false;
                guardarDatosLocales();
                checkBloqueoFecha();
                alert("Sistema desbloqueado. Ya puedes operar de nuevo.");
            } else {
                alert("Contraseña incorrecta.");
            }
        } else {
            if (confirm(`¿Estás seguro de cerrar la venta del día ${fechaActual}? No se podrán ingresar, modificar ni eliminar transacciones.`)) {
                turnosCerrados[fechaActual] = true;
                guardarDatosLocales();
                checkBloqueoFecha();
            }
        }
    }

    function checkBloqueoFecha() {
        const fechaActual = document.getElementById('filtroFecha').value;
        const bloqueado = turnosCerrados[fechaActual] === true;
        const elementoBloqueo = document.getElementById('bloqueVentas');
        const btnTurno = document.getElementById('btnAccionTurno');
        const btnReiniciar = document.getElementById('btnReiniciarAlmacen');

        if (bloqueado) {
            elementoBloqueo.classList.add('bloqueado');
            btnTurno.innerText = "🔓 Desbloquear Sistema";
            btnTurno.style.background = "var(--red)";
            btnTurno.style.color = "white";
            if(btnReiniciar) btnReiniciar.classList.add('bloqueo-inferior');
        } else {
            elementoBloqueo.classList.remove('bloqueado');
            btnTurno.innerText = "🔒 Cerrar Venta (Turno)";
            btnTurno.style.background = "var(--orange)";
            btnTurno.style.color = "black";
            if(btnReiniciar) btnReiniciar.classList.remove('bloqueo-inferior');
        }
        
        dibujarVentas();
        dibujarStock();
    }

    function toggleCuadros() {
        const grid = document.getElementById('seccionCuadros');
        grid.style.display = (grid.style.display === 'none') ? 'grid' : 'none';
    }

    function procesarFotoSeleccionada(event) {
        const archivo = event.target.files[0];
        if (!archivo) return;

        if (archivo.size > 1024 * 1024) {
            alert("La imagen es muy pesada. Selecciona una de menos de 1MB.");
            return;
        }

        const lector = new FileReader();
        lector.onload = function(e) {
            const base64Img = e.target.result;
            localStorage.setItem(`img_${idProductoParaFoto}`, base64Img);
            render(); 
        };
        lector.readAsDataURL(archivo);
        event.target.value = ""; 
    }

    // Inicialización de la app
    dibujarCuadrosEstructurales();
    render();
    checkBloqueoFecha();
</script>
</body>
</html>
