import React, { useState, useEffect, useRef, useMemo } from 'react';
import { ScatterChart, Scatter, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, ReferenceLine, Area, ComposedChart } from 'recharts';
import { Plus, Trash2, RefreshCw, Layers, Box, Activity, FileText, CheckCircle, XCircle, Move, Upload, Database, ChevronDown, Save, Table, Menu, X, Download } from 'lucide-react';
import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';

// --- 0. MOTOR DE CÁLCULO (SIN CAMBIOS) ---
const calculateMasonryResults = (data) => {
    const { L, H, t, fm, vm, fy, castilloB, castilloAs, sh, shearDiam, fyh, loads, fan = 1 } = data;

    const FR_cortante = 0.7;
    const FR_compresion = 0.6;
    const At = L * t; 
    const k = 0.8; 
    const e_t = 0.05;
    const slenderness = (k * H) / (30 * t);
    const FE = Math.max(0.6, Math.min((1 - 2 * e_t) * (1 - Math.pow(slenderness, 2)), 0.9));
    const PR0_kg = FR_compresion * FE * (fm * At + 2 * castilloAs * fy); 
    const PR0 = PR0_kg / 1000;
    const d_prime = L - castilloB; 
    const MR0_kgcm = castilloAs * fy * d_prime; 
    const MR0 = MR0_kgcm / 100000; 
    const Pt_kg = 0.8 * (2 * castilloAs * fy);
    const Pt = Pt_kg / 1000;

    const interactionData = [];
    const steps = 50; 
    const minP = -Pt;
    const maxP = PR0;

    for (let i = 0; i <= steps; i++) {
        const Pi = minP + (i / steps) * (maxP - minP);
        let Mi = 0;
        if (Pi >= 0) {
            const PR3 = PR0 / 3;
            if (Pi <= PR3) {
                const FR_baja = 0.8;
                const Mn = castilloAs * fy * d_prime; 
                Mi = (FR_baja * Mn + 0.3 * (Pi * 1000) * d_prime) / 100000;
            } else {
                const FR_alta = 0.6;
                const Mn = castilloAs * fy * d_prime;
                const term1 = 1.5 * FR_alta * Mn + 0.15 * (PR0_kg) * d_prime;
                Mi = (term1 * (1 - Pi / PR0)) / 100000;
            }
        } else {
            const FR_baja = 0.8;
            const Mn = castilloAs * fy * d_prime;
            const M_at_zero = (FR_baja * Mn) / 100000;
            Mi = M_at_zero * (1 - Math.abs(Pi) / Pt);
        }
        if (Mi < 0) Mi = 0;
        interactionData.push({ M: Mi, P: Pi });
    }

    let globalStatus = 'OK';
    let maxRatio = 0;

    const detailedResults = loads.map(load => {
        const Pu_v_kg = Math.abs(load.pu_v) * 1000; 
        const isTension = load.pu_v < 0;
        const ratioHL = H / L;
        
        let f = ratioHL <= 0.2 ? 1.5 : (ratioHL >= 1.0 ? 1.0 : 1.5 - 0.625 * (ratioHL - 0.2));
        let VmR_kg = 0;
        let vmr_val = 0;
        let vmr_limit = 0;
        
        if (!isTension) {
            vmr_val = FR_cortante * (0.5 * vm * At + 0.3 * Pu_v_kg) * f;
            vmr_limit = 1.5 * FR_cortante * vm * At;
            VmR_kg = Math.min(vmr_val, vmr_limit);
        }

        let ph = 0;
        let av_unit = (Math.PI * Math.pow(shearDiam, 2)) / 4; 
        ph = av_unit / (sh * t);
        let ph_fyh = Math.min(ph * fyh, 0.1 * fm * fan);
        if(av_unit === 0) ph_fyh = 0;

        let k0 = ratioHL <= 1.0 ? 1.3 :(ratioHL >= 1.5? 1.0:1.3-0.6*(ratioHL-1));
        let k1 = 1 - 0.045 * ph_fyh;
        let ns = fm >= 90 ? 0.75 : (fm <= 60 ? 0.55 : 0.55 + ((fm-60)/30)*0.20);
        
        let n = 0;
        if (isTension) { n = k1 * ns; }
        else if (ph_fyh > 0) { n = (VmR_kg / (FR_cortante * ph_fyh * At)) * (k0 * k1 - 1) + ns; }
        if (n < 0) n = 0;

        const VsR_kg = FR_cortante * n * ph_fyh * At;
        const VR_total = (VmR_kg + VsR_kg) / 1000; 
        const shearRatio = Math.abs(load.vu) / (VR_total || 0.001);

        const targetP = load.pu;
        let M_cap = 0;
        let pmStatus = 'OK';
        let pmRatio = 0;

        if (targetP > PR0 || targetP < -Pt) {
            pmStatus = 'FALLA P';
            pmRatio = 999; 
        } else {
            for(let i=0; i < interactionData.length - 1; i++) {
                const p1 = interactionData[i].P;
                const p2 = interactionData[i+1].P;
                const m1 = interactionData[i].M;
                const m2 = interactionData[i+1].M;

                if ((targetP >= p1 && targetP <= p2) || (targetP >= p2 && targetP <= p1)) {
                    const fraction = (targetP - p1) / (p2 - p1);
                    M_cap = m1 + fraction * (m2 - m1);
                    break;
                }
            }
            pmRatio = Math.abs(load.mu) / (M_cap || 0.001);
            if (pmRatio > 1) pmStatus = 'FALLA M';
        }

        if (shearRatio > 1 || pmRatio > 1) globalStatus = 'FALLA';
        maxRatio = Math.max(maxRatio, shearRatio, pmRatio);

        return {
            id: load.id, name: load.name, 
            Vu: Math.abs(load.vu), VR: VR_total, VmR: VmR_kg / 1000, VsR: VsR_kg / 1000,
            shearRatio, shearStatus: shearRatio <= 1 ? 'OK' : 'FALLA',
            Pu: load.pu, Pu_v: load.pu_v, Mu: Math.abs(load.mu), M_cap,
            pmRatio, pmStatus,
            details: { f, n, ph_fyh, k0, k1, ns, ph, Pu_v_kg, isTension, vmr_val, vmr_limit }
        };
    });

    return { interactionData, PR0, MR0, Pt, FE, detailedResults, At, globalStatus, maxRatio };
};

const App = () => {
  // --- ESTADO UI RESPONSIVE ---
  const [isSidebarOpen, setIsSidebarOpen] = useState(false);
  const [showGlobalReport, setShowGlobalReport] = useState(false);

  // --- 1. ESTADOS DE BASE DE DATOS (EXCEL) ---
  const [dbMode, setDbMode] = useState(false);
  const [wallsDB, setWallsDB] = useState([]);
  const [selectedWallId, setSelectedWallId] = useState(null);

  // --- 2. ESTADOS DE GEOMETRÍA Y MATERIALES ---
  const [L, setL] = useState(300);
  const [H, setH] = useState(250);
  const [t, setT] = useState(15);
  const [fm, setFm] = useState(15);
  const [vm, setVm] = useState(3.5);
  const [fy, setFy] = useState(4200);
  
  // Castillos
  const [castilloB, setCastilloB] = useState(15);
  const [castilloH, setCastilloH] = useState(15);
  const [castilloAs, setCastilloAs] = useState(2.85);
  
  // Cortante
  const [shearType, setShearType] = useState('bars');
  const [sh, setSh] = useState(40);
  const [shearDiam, setShearDiam] = useState(0.4);
  const [fyh, setFyh] = useState(4200);
  const [fan, setFan] = useState(1);

  // Cargas
  const [loads, setLoads] = useState([
    { id: 1, name: 'Carga Gravitacional', pu: 15, pu_v: 15, mu: 2, vu: 3 },
    { id: 2, name: 'Sismo +X', pu: 12, pu_v: 10, mu: 8, vu: 7 },
  ]);
  const [newLoad, setNewLoad] = useState({ name: '', pu: '', pu_v: '', mu: '', vu: '' });

  // UI
  const [resultTab, setResultTab] = useState('summary');

  // --- 3. MANEJO DE EXCEL ---
  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const wb = XLSX.read(data, { type: 'array' });

        const wsMuros = wb.Sheets["Muros"];
        if (!wsMuros) { alert("No se encontró la hoja 'Muros'"); return; }
        const dataMuros = XLSX.utils.sheet_to_json(wsMuros);

        const wsCargas = wb.Sheets["Cargas"];
        const dataCargas = wsCargas ? XLSX.utils.sheet_to_json(wsCargas) : [];

        const processedWalls = dataMuros.map(row => ({
            id: row.ID,
            L: Number(row.L), H: Number(row.H), t: Number(row.t),
            fm: Number(row.fm), vm: Number(row.vm), fy: Number(row.fy),
            castilloB: Number(row.CastilloB || 15), castilloH: Number(row.CastilloH || 15), castilloAs: Number(row.CastilloAs || 2.85),
            shearType: String(row.ShearType).toLowerCase() === 'malla' ? 'mesh' : 'bars',
            sh: Number(row.Sh || 40), shearDiam: Number(row.Diam || 0.4), fyh: Number(row.Fyh || 4200), fan: Number(row.Fan !== undefined ? row.Fan : 1),
            loads: dataCargas.filter(c => String(c.WallID) === String(row.ID)).map((c, i) => ({
                id: i,
                name: c.Name || `Carga ${i+1}`,
                pu: Number(c.P_flex || 0),
                mu: Number(c.M_flex || 0),
                pu_v: Number(c.P_shear || c.P_flex || 0),
                vu: Number(c.V_shear || 0)
            }))
        }));

        if (processedWalls.length > 0) {
            setWallsDB(processedWalls);
            setDbMode(true);
            loadWallData(processedWalls[0]);
        }
      } catch (error) {
        console.error("Error al procesar el archivo:", error);
        alert("Ocurrió un error al leer el archivo. Verifica que sea un Excel válido.");
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = null; // Permite cargar el mismo archivo varias veces
  };

  const loadWallData = (wall) => {
      setSelectedWallId(wall.id);
      setL(wall.L); setH(wall.H); setT(wall.t);
      setFm(wall.fm); setVm(wall.vm); setFy(wall.fy);
      setCastilloB(wall.castilloB); setCastilloH(wall.castilloH); setCastilloAs(wall.castilloAs);
      setShearType(wall.shearType); setSh(wall.sh); setShearDiam(wall.shearDiam); setFyh(wall.fyh); setFan(wall.fan !== undefined ? wall.fan : 1);
      setLoads(wall.loads);
  };

  const handleWallChange = (e) => {
      const wallId = e.target.value;
      const wall = wallsDB.find(w => w.id == wallId);
      if (wall) loadWallData(wall);
  };

  const saveCurrentWallChanges = () => {
      if (!dbMode || !selectedWallId) return;
      const updatedWalls = wallsDB.map(wall => {
          if (wall.id === selectedWallId) {
              return {
                  ...wall,
                  L, H, t, fm, vm, fy,
                  castilloB, castilloH, castilloAs,
                  shearType, sh, shearDiam, fyh, fan,
                  loads
              };
          }
          return wall;
      });
      setWallsDB(updatedWalls);
      alert(`Cambios guardados para el muro ${selectedWallId}`);
  };

  const handleExportExcel = () => {
      if (!wallsDB || wallsDB.length === 0) return alert("No hay datos para exportar");

      const dataMuros = wallsDB.map(w => ({
          ID: w.id, L: w.L, H: w.H, t: w.t, fm: w.fm, vm: w.vm, fy: w.fy,
          CastilloB: w.castilloB, CastilloH: w.castilloH, CastilloAs: w.castilloAs,
          ShearType: w.shearType === 'mesh' ? 'malla' : 'varilla',
          Sh: w.sh, Diam: w.shearDiam, Fyh: w.fyh, Fan: w.fan !== undefined ? w.fan : 1
      }));

      const dataCargas = [];
      wallsDB.forEach(w => {
          w.loads.forEach(l => {
              dataCargas.push({
                  WallID: w.id, Name: l.name, P_flex: l.pu, M_flex: l.mu, P_shear: l.pu_v, V_shear: l.vu
              });
          });
      });

      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(dataMuros), "Muros");
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(dataCargas), "Cargas");
      XLSX.writeFile(wb, "Mamposteria_Revisada.xlsx");
  };

  const results = useMemo(() => {
    const currentData = { L, H, t, fm, vm, fy, castilloB, castilloAs, shearType, sh, shearDiam, fyh, loads };
    return calculateMasonryResults(currentData);
  }, [L, H, t, fm, vm, fy, castilloB, castilloAs, shearType, sh, shearDiam, fyh, loads]);


  // --- MOTOR DE REPORTE PDF (VERSIÓN CORREGIDA Y PULIDA) ---
  const handleGeneratePDF = async (targetWalls = []) => {
      let wallsToPrint = targetWalls;
      if (wallsToPrint.length === 0) {
          wallsToPrint = [{
             id: selectedWallId || 'Muro_Actual',
             L, H, t, fm, vm, fy, castilloB, castilloH, castilloAs, shearType, sh, shearDiam, fyh, loads
          }];
      }

      const doc = new jsPDF();
      
      // 1. HELPER: Dibujar Gráfico P-M
      const drawPMDiagram = (doc, startX, startY, width, height, result, loadsData) => {
          const { interactionData } = result;
          
          // Escalas
          const allM = [...interactionData.map(d=>d.M), ...loadsData.map(l=>Math.abs(l.mu)), 0];
          const allP = [...interactionData.map(d=>d.P), ...loadsData.map(l=>l.pu), 0];
          let maxM = Math.max(...allM) * 1.1 || 5;
          const rangeP = Math.max(...allP) - Math.min(...allP);
          let maxP = Math.max(...allP) + rangeP * 0.1 || 10;
          let minP = Math.min(...allP) - rangeP * 0.1 || -2;

          const mapX = (m) => startX + (m / maxM) * width;
          const mapY = (p) => startY + height - ((p - minP) / (maxP - minP)) * height;

          // Fondo y Grid
          doc.setFillColor(252, 252, 252);
          doc.rect(startX, startY, width, height, 'F');
          doc.setDrawColor(220, 220, 220); 
          doc.setLineWidth(0.1);
          
          for(let i=1; i<=4; i++) {
              let valX = (maxM / 5) * i;
              let xPos = mapX(valX);
              doc.line(xPos, startY, xPos, startY + height);
          }
          const stepY = (maxP - minP) / 5;
          for(let i=1; i<=4; i++) {
              let valY = minP + stepY * i;
              let yPos = mapY(valY);
              doc.line(startX, yPos, startX + width, yPos);
          }

          // Marco Ejes
          doc.setDrawColor(100);
          doc.setLineWidth(0.3);
          doc.rect(startX, startY, width, height, 'S'); 
          
          // Eje Cero
          const yZero = mapY(0);
          if (yZero > startY && yZero < startY + height) {
              doc.setDrawColor(150);
              doc.line(startX, yZero, startX + width, yZero);
          }

          // Curva Resistencia
          doc.setDrawColor(234, 88, 12); // Orange
          doc.setLineWidth(0.6);
          for(let i=0; i<interactionData.length-1; i++) {
              doc.line(mapX(interactionData[i].M), mapY(interactionData[i].P), mapX(interactionData[i+1].M), mapY(interactionData[i+1].P));
          }

          // Puntos de Carga
          loadsData.forEach((l, idx) => {
              const cx = mapX(Math.abs(l.mu));
              const cy = mapY(l.pu);
              if(cx >= startX && cx <= startX + width && cy >= startY && cy <= startY + height) {
                   doc.setFillColor(idx % 2 === 0 ? 37 : 124, idx % 2 === 0 ? 99 : 58, idx % 2 === 0 ? 235 : 237); 
                   doc.circle(cx, cy, 1.2, 'F');
              }
          });

          // Textos Ejes
          doc.setFontSize(7);
          doc.setTextColor(80);
          
          // X
          doc.text("0", startX, startY + height + 3);
          doc.text((maxM/2).toFixed(1), startX + width/2, startY + height + 3, {align: 'center'});
          doc.text(maxM.toFixed(1) + " Tm", startX + width, startY + height + 3, {align: 'right'});
          doc.text("Momento Mu", startX + width/2, startY + height + 7, {align:'center'});

          // Y (AJUSTADO: acercado al eje, x - 5 en lugar de x - 8)
          doc.text(maxP.toFixed(1), startX - 1, startY + 2, {align:'right'});
          doc.text("0", startX - 1, mapY(0), {align:'right'});
          doc.text(minP.toFixed(1), startX - 1, startY + height, {align:'right'});
          
          // Titulo Y Rotado (Acercado: startX - 6)
          doc.text("Carga Pu (Ton)", startX - 6, startY + height/2, {angle: 90, align:'center'});

          // Leyenda
          const legW = 30, legH = 10;
          const legX = startX + width - legW - 2;
          const legY = startY + 2;
          doc.setFillColor(255, 255, 255);
          doc.rect(legX, legY, legW, legH, 'F');
          doc.setDrawColor(200);
          doc.rect(legX, legY, legW, legH, 'S');
          
          doc.setDrawColor(234, 88, 12); doc.setLineWidth(0.6);
          doc.line(legX + 2, legY + 3, legX + 8, legY + 3);
          doc.setTextColor(0); doc.setFontSize(6);
          doc.text("Resistencia", legX + 10, legY + 4);
          
          doc.setFillColor(37, 99, 235);
          doc.circle(legX + 5, legY + 7, 1, 'F');
          doc.text("Cargas Act.", legX + 10, legY + 8);
      };

      // 2. HELPER: Barras de Cortante (Con Leyenda y Paginación)
      const drawShearVisuals = (doc, startX, startY, width, resDetails) => {
          let currentY = startY;

          // --- HEADER & LEYENDA (NUEVO) ---
          doc.setFontSize(9); doc.setTextColor(0); doc.setFont(undefined, 'bold');
          doc.text("Análisis Gráfico de Cortante (Vu vs VR)", startX, currentY);
          currentY += 4;

          // Dibujar Leyenda Explicativa
          doc.setFontSize(7); doc.setFont(undefined, 'normal');
          const legendY = currentY;
          
          // Cuadro VmR
          doc.setFillColor(147, 197, 253); 
          doc.rect(startX, legendY, 3, 3, 'F');
          doc.text("VmR (Mamp.)", startX + 4, legendY + 2.5);
          
          // Cuadro VsR
          doc.setFillColor(59, 130, 246); 
          doc.rect(startX + 25, legendY, 3, 3, 'F');
          doc.text("VsR (Acero)", startX + 29, legendY + 2.5);
          
          // Línea Vu
          doc.setDrawColor(0); doc.setLineWidth(0.5);
          doc.line(startX + 50, legendY, startX + 50, legendY+3);
          doc.text("Vu (Actuante)", startX + 52, legendY + 2.5);

          currentY += 6; // Espacio tras leyenda

          // --- BUCLE BARRAS (Con paginación) ---
          const barHeight = 3;
          const spacing = 7;

          resDetails.forEach(r => {
              // VERIFICAR SALTO DE PÁGINA
              if (currentY > 275) {
                  doc.addPage();
                  currentY = 20; // Resetear arriba
                  
                  // Opcional: Repetir título en nueva hoja
                  doc.setFontSize(9); doc.setFont(undefined, 'bold');
                  doc.text("Cont. Análisis de Cortante", startX, currentY);
                  doc.setFont(undefined, 'normal');
                  currentY += 6;
              }

              doc.setFontSize(7);
              // Etiqueta Nombre
              doc.text(`${r.name}`, startX, currentY);
              
              const maxVal = Math.max(r.Vu, r.VR) * 1.2 || 1;
              const barWidthTotal = width - 40; 
              const barStartX = startX + 35; 

              const wVmR = (r.VmR / maxVal) * barWidthTotal;
              const wVsR = (r.VsR / maxVal) * barWidthTotal;
              const wVu = (r.Vu / maxVal) * barWidthTotal;

              // Fondo Track
              doc.setFillColor(240, 240, 240);
              doc.rect(barStartX, currentY - 2, barWidthTotal, barHeight, 'F');

              // Barra Resistencia
              doc.setFillColor(147, 197, 253); 
              doc.rect(barStartX, currentY - 2, wVmR, barHeight, 'F');
              doc.setFillColor(59, 130, 246); 
              doc.rect(barStartX + wVmR, currentY - 2, wVsR, barHeight, 'F');

              // Marcador Vu
              const vuColor = r.shearRatio > 1 ? [220, 38, 38] : [22, 163, 74];
              doc.setDrawColor(...vuColor);
              doc.setLineWidth(0.8);
              doc.line(barStartX + wVu, currentY - 3, barStartX + wVu, currentY + barHeight + 1);
              
              // Texto Ratio
              doc.setTextColor(...vuColor);
              doc.text(`Ratio: ${r.shearRatio.toFixed(2)}`, barStartX + barWidthTotal + 2, currentY + 1);
              doc.setTextColor(0);

              currentY += spacing;
          });
          return currentY;
      };

      // --- GENERACIÓN REPORTES ---
      for (let i = 0; i < wallsToPrint.length; i++) {
          const w = wallsToPrint[i];
          const calc = calculateMasonryResults(w);

          if (i > 0) doc.addPage();

          // Header
          doc.setFillColor(15, 23, 42); 
          doc.rect(0, 0, 210, 20, 'F');
          doc.setFontSize(14); doc.setTextColor(255);
          doc.text(`Reporte Estructural: Muro ${w.id}`, 14, 13);
          doc.setFontSize(8); doc.setTextColor(150);
          doc.text(new Date().toLocaleDateString(), 195, 13, {align: 'right'});

          // Datos (Columna Izq)
          let cursorY = 35;
          doc.setTextColor(0); doc.setFontSize(10); doc.setFont(undefined, 'bold');
          doc.text("Geometría y Materiales", 14, cursorY);
          doc.setFont(undefined, 'normal'); doc.setFontSize(8); cursorY += 5;
          
          const lineHeight = 4;
          doc.text(`Dimensiones: L=${w.L}, H=${w.H}, t=${w.t} cm`, 14, cursorY); cursorY += lineHeight;
          doc.text(`Mampostería: f'm=${w.fm}, v'm=${w.vm} kg/cm²`, 14, cursorY); cursorY += lineHeight;
          doc.text(`Acero: fy=${w.fy}, fyh=${w.fyh} kg/cm²`, 14, cursorY); cursorY += lineHeight;
          doc.text(`Castillos: ${w.castilloB}x${w.castilloH} (As=${w.castilloAs} cm²)`, 14, cursorY); cursorY += lineHeight;
          doc.text(`Refuerzo: ${w.shearType==='mesh'?'Malla':'Var.'} ${w.shearDiam} @ ${w.sh} cm`, 14, cursorY); cursorY += lineHeight + 3;

          doc.setFontSize(10); doc.setFont(undefined, 'bold');
          doc.text("Resumen de Capacidad", 14, cursorY);
          doc.setFont(undefined, 'normal'); doc.setFontSize(8); cursorY += 5;
          doc.text(`PR0 (Comp. Pura): ${calc.PR0.toFixed(2)} Ton`, 14, cursorY); cursorY += lineHeight;
          doc.text(`MR0 (Flex. Pura): ${calc.MR0.toFixed(2)} Tm`, 14, cursorY); cursorY += lineHeight;
          const statusColor = calc.globalStatus === 'OK' ? [22, 163, 74] : [220, 38, 38];
          doc.setTextColor(...statusColor); doc.setFont(undefined, 'bold');
          doc.text(`Estado Global: ${calc.globalStatus}`, 14, cursorY);
          doc.setTextColor(0); doc.setFont(undefined, 'normal');

          const dataColumnBottom = cursorY + 10;

          // Gráfico P-M (Columna Der)
          // X=90 para dar buen margen a la izq
          drawPMDiagram(doc, 90, 30, 100, 65, calc, w.loads);
          const chartBottom = 30 + 65 + 10;

          // Sección Cortante Visual (Dinámica)
          let startY_Shear = Math.max(dataColumnBottom, chartBottom);
          if (startY_Shear > 220) { doc.addPage(); startY_Shear = 20; }

          const endY_Shear = drawShearVisuals(doc, 14, startY_Shear, 100, calc.detailedResults);

          // Tabla Resultados
          let startY_Table = endY_Shear + 10;
          if (startY_Table > 250) { doc.addPage(); startY_Table = 20; }

          const tableData = calc.detailedResults.map(r => [
              r.name,
              r.Pu.toFixed(2), r.Mu.toFixed(2), r.pmRatio.toFixed(2),
              r.Vu.toFixed(2), r.VR.toFixed(2), r.shearRatio.toFixed(2),
              (r.pmStatus === 'OK' && r.shearStatus === 'OK') ? 'PASA' : 'FALLA'
          ]);

          autoTable(doc, {
              startY: startY_Table,
              head: [['Carga', 'Pu', 'Mu', 'R. PM', 'Vu', 'VR', 'R. Cort', 'Estado']],
              body: tableData,
              theme: 'striped',
              headStyles: { fillColor: [51, 65, 85], fontSize: 8 },
              bodyStyles: { fontSize: 7, cellPadding: 2 },
              halign: 'center',
              columnStyles: { 0: { halign: 'left', cellWidth: 35 } } 
          });
      }

      doc.save(`Reporte_Muros_${new Date().getTime()}.pdf`);
  };

  // NAVEGACIÓN GRÁFICA (Hooks originales)
  const [graphDomain, setGraphDomain] = useState({ x: [0, 20], y: [-10, 50] });
  const graphContainerRef = useRef(null);
  const isDraggingGraph = useRef(false);
  const lastMouseGraph = useRef({ x: 0, y: 0 });

  useEffect(() => {
    if(results.interactionData.length > 0) {
        const diagramM = results.interactionData.map(d=>d.M);
        const diagramP = results.interactionData.map(d=>d.P);
        const loadM = loads.map(l=>Math.abs(l.mu));
        const loadP = loads.map(l=>l.pu);
        const maxM = Math.max(...diagramM, ...loadM, 5);
        const maxP = Math.max(...diagramP, ...loadP, 20);
        const minP = Math.min(...diagramP, ...loadP, -5); 
        const rangeX = maxM;
        const rangeY = maxP - minP;
        // eslint-disable-next-line react-hooks/set-state-in-effect
        setGraphDomain({ x: [-rangeX * 0.1, maxM + rangeX * 0.1], y: [minP - rangeY * 0.1, maxP + rangeY * 0.1] });
    }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [results.interactionData]);

  const handleGraphWheel = (e) => {
    e.preventDefault();
    const scaleFactor = 1.1;
    const direction = e.deltaY > 0 ? 1 : -1;
    const factor = direction > 0 ? scaleFactor : 1 / scaleFactor;
    const currentRangeX = graphDomain.x[1] - graphDomain.x[0];
    const currentRangeY = graphDomain.y[1] - graphDomain.y[0];
    const midX = (graphDomain.x[0] + graphDomain.x[1]) / 2;
    const midY = (graphDomain.y[0] + graphDomain.y[1]) / 2;
    setGraphDomain({
        x: [midX - (currentRangeX * factor) / 2, midX + (currentRangeX * factor) / 2],
        y: [midY - (currentRangeY * factor) / 2, midY + (currentRangeY * factor) / 2]
    });
  };

  const handleGraphMouseMove = (e) => {
    if (!isDraggingGraph.current || !graphContainerRef.current) return;
    const dx = e.clientX - lastMouseGraph.current.x;
    const dy = e.clientY - lastMouseGraph.current.y;
    lastMouseGraph.current = { x: e.clientX, y: e.clientY };
    const container = graphContainerRef.current;
    const rangeX = graphDomain.x[1] - graphDomain.x[0];
    const rangeY = graphDomain.y[1] - graphDomain.y[0];
    const scaleX = rangeX / container.clientWidth;
    const scaleY = rangeY / container.clientHeight;
    setGraphDomain(prev => ({
        x: [prev.x[0] - dx * scaleX, prev.x[1] - dx * scaleX],
        y: [prev.y[0] + dy * scaleY, prev.y[1] + dy * scaleY] 
    }));
  };

  const [wallView, setWallView] = useState({ x: 0, y: 0, scale: 1 });
  const isDraggingWall = useRef(false);
  const lastMouseWall = useRef({ x: 0, y: 0 });

  const handleWallWheel = (e) => {
      e.stopPropagation(); 
      const scaleAmount = -e.deltaY * 0.001;
      const newScale = Math.min(Math.max(0.1, wallView.scale + scaleAmount), 10);
      setWallView(prev => ({ ...prev, scale: newScale }));
  };

  const handleWallMouseMove = (e) => {
      if (!isDraggingWall.current) return;
      e.stopPropagation();
      const dx = e.clientX - lastMouseWall.current.x;
      const dy = e.clientY - lastMouseWall.current.y;
      lastMouseWall.current = { x: e.clientX, y: e.clientY };
      setWallView(prev => ({ ...prev, x: prev.x + dx, y: prev.y + dy }));
  };

  const addManualLoad = () => {
      if(newLoad.pu && newLoad.mu && newLoad.vu) {
          const pFlex = parseFloat(newLoad.pu);
          const pShear = newLoad.pu_v ? parseFloat(newLoad.pu_v) : pFlex; 
          setLoads([...loads, { 
              id: Date.now(), name: newLoad.name || `C${loads.length+1}`, 
              pu: pFlex, pu_v: pShear, mu: parseFloat(newLoad.mu), vu: parseFloat(newLoad.vu) 
          }]);
          setNewLoad({ name: '', pu: '', pu_v: '', mu: '', vu: '' });
      }
  };

  // --- MODAL GLOBAL ---
  const renderGlobalReportModal = () => {
      const globalData = wallsDB.map(w => {
          const calc = calculateMasonryResults(w);
          return { ...w, ...calc };
      });

      return (
          <div className="fixed inset-0 bg-black/50 z-50 flex items-center justify-center p-4">
              <div className="bg-white w-full max-w-4xl h-[80vh] rounded-lg shadow-2xl flex flex-col overflow-hidden">
                  <div className="p-4 bg-slate-900 text-white flex justify-between items-center shrink-0">
                      <h2 className="font-bold text-lg flex items-center gap-2"><Table/> Reporte Global de Muros ({wallsDB.length})</h2>
                      <button onClick={() => setShowGlobalReport(false)} className="text-slate-400 hover:text-white"><X/></button>
                  </div>
                  <div className="flex-1 overflow-auto p-4">
                      <table className="w-full text-xs border-collapse">
                          <thead className="bg-slate-100 text-slate-600 sticky top-0 shadow-sm z-10">
                              <tr>
                                  <th className="p-2 text-left">ID Muro</th>
                                  <th className="p-2 text-center">Dimensiones</th>
                                  <th className="p-2 text-center">Ratio Max</th>
                                  <th className="p-2 text-center">Estado</th>
                                  <th className="p-2 text-center">Acciones</th>
                              </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                              {globalData.map((row) => (
                                  <tr key={row.id} className={`hover:bg-slate-50 ${row.globalStatus === 'FALLA' ? 'bg-red-50/50' : ''}`}>
                                      <td className="p-2 font-bold text-slate-700">{row.id}</td>
                                      <td className="p-2 text-center text-slate-500">{row.L}x{row.H}x{row.t}</td>
                                      <td className="p-2 text-center font-mono">
                                          <span className={`px-2 py-1 rounded font-bold ${row.maxRatio > 1 ? 'bg-red-100 text-red-600' : 'bg-green-100 text-green-600'}`}>
                                              {row.maxRatio.toFixed(2)}
                                          </span>
                                      </td>
                                      <td className="p-2 text-center">
                                          {row.globalStatus === 'OK' 
                                            ? <span className="text-green-600 font-bold flex justify-center items-center gap-1"><CheckCircle size={14}/> OK</span>
                                            : <span className="text-red-600 font-bold flex justify-center items-center gap-1"><XCircle size={14}/> FALLA</span>
                                          }
                                      </td>
                                      <td className="p-2 text-center">
                                          <button 
                                            onClick={() => {
                                                loadWallData(wallsDB.find(w => w.id === row.id));
                                                setShowGlobalReport(false);
                                            }}
                                            className="bg-blue-600 hover:bg-blue-700 text-white px-3 py-1 rounded text-[10px] font-bold shadow-sm transition-colors"
                                          >
                                              Revisar
                                          </button>
                                      </td>
                                  </tr>
                              ))}
                          </tbody>
                      </table>
                  </div>
                  <div className="p-4 border-t border-slate-200 bg-slate-50 flex justify-end gap-2 shrink-0">
                      <button onClick={() => handleGeneratePDF(wallsDB)} className="bg-slate-800 hover:bg-slate-700 text-white px-4 py-2 rounded text-xs font-bold flex items-center gap-2">
                          <FileText size={14}/> PDF Reporte Completo
                      </button>
                  </div>
              </div>
          </div>
      );
  };

  return (
    <div className="flex flex-col h-[100dvh] bg-slate-50 text-slate-800 font-sans overflow-hidden">
      <header className="bg-slate-900 text-white px-3 py-2 md:px-4 md:py-3 shadow-md flex justify-between items-center z-20 shrink-0">
        <div className="flex items-center gap-2 md:gap-3">
            <button onClick={()=>setIsSidebarOpen(!isSidebarOpen)} className="md:hidden p-1.5 bg-slate-800 rounded text-slate-300">
                <Menu size={18}/>
            </button>
            <div className="bg-orange-600 p-1.5 rounded-lg shadow-lg hidden sm:block"><Activity className="h-5 w-5 text-white" /></div>
            <div>
                <h1 className="text-sm md:text-base font-bold tracking-tight leading-tight">Mampostería <span className="text-orange-400">NTC-23</span></h1>
                {dbMode && <div className="text-[10px] text-emerald-400 flex items-center gap-1"><Database size={8}/> {selectedWallId}</div>}
            </div>
        </div>
        <div className="flex gap-2 items-center">
            {dbMode && (
                <>
                    <button onClick={() => setShowGlobalReport(true)} className="bg-blue-600 hover:bg-blue-700 text-white px-2 py-1.5 md:px-3 rounded text-[10px] md:text-xs font-bold flex items-center gap-1 transition-colors" title="Ver Reporte Global">
                        <Table size={14}/> <span className="hidden sm:inline">Global</span>
                    </button>
                    <button onClick={handleExportExcel} className="bg-emerald-600 hover:bg-emerald-700 text-white px-2 py-1.5 md:px-3 rounded text-[10px] md:text-xs font-bold flex items-center gap-1 transition-colors" title="Descargar Excel Modificado">
                        <Download size={14}/> <span className="hidden sm:inline">Exportar</span>
                    </button>
                </>
            )}
            <label className="cursor-pointer bg-slate-700 hover:bg-slate-600 text-white px-2 py-1.5 md:px-3 rounded text-[10px] md:text-xs font-bold flex items-center gap-1 md:gap-2 transition-colors">
                <Upload size={14} className="shrink-0"/> <span className="hidden sm:inline">Importar</span>
                <input type="file" accept=".xlsx, .xls" className="hidden" onChange={handleFileUpload} />
            </label>
            <div className="flex bg-slate-800 p-1 rounded-lg overflow-x-auto max-w-[200px] md:max-w-none scrollbar-hide ml-2">
                <button onClick={() => setResultTab('pm')} className={`px-3 py-1 rounded text-xs font-bold whitespace-nowrap transition-all ${resultTab==='pm'?'bg-orange-600 text-white shadow':'text-slate-400 hover:text-white'}`}>P-M</button>
                <button onClick={() => setResultTab('shear')} className={`px-3 py-1 rounded text-xs font-bold whitespace-nowrap transition-all ${resultTab==='shear'?'bg-orange-600 text-white shadow':'text-slate-400 hover:text-white'}`}>Corte</button>
                <button onClick={() => setResultTab('summary')} className={`px-3 py-1 rounded text-xs font-bold whitespace-nowrap transition-all ${resultTab==='summary'?'bg-orange-600 text-white shadow':'text-slate-400 hover:text-white'}`}>Resumen</button>
            </div>
        </div>
      </header>
      {showGlobalReport && renderGlobalReportModal()}
      <div className="flex flex-1 overflow-hidden relative">
        {isSidebarOpen && (
            <div className="fixed inset-0 bg-black/50 z-30 md:hidden" onClick={()=>setIsSidebarOpen(false)}></div>
        )}
        <div className={`
            fixed inset-y-0 left-0 z-40 w-80 bg-white border-r border-slate-200 flex flex-col shadow-2xl md:shadow-xl
            transition-transform duration-300 ease-in-out transform
            ${isSidebarOpen ? 'translate-x-0' : '-translate-x-full'}
            md:relative md:translate-x-0 md:z-10
        `}>
            <div className="md:hidden flex justify-between items-center p-4 border-b border-slate-100 bg-slate-50">
                <span className="font-bold text-slate-700">Configuración</span>
                <button onClick={()=>setIsSidebarOpen(false)}><X size={20} className="text-slate-400"/></button>
            </div>
            <div className="flex-1 overflow-y-auto custom-scrollbar p-4 space-y-6 pb-20">
                {dbMode && (
                    <div className="bg-emerald-50 p-3 rounded border border-emerald-200 space-y-2">
                        <label className="text-[10px] font-bold text-emerald-700 uppercase block">Muro Activo</label>
                        <div className="relative">
                            <select value={selectedWallId} onChange={handleWallChange}
                                className="w-full appearance-none bg-white border border-emerald-300 text-emerald-900 text-xs rounded p-2 pr-8 font-bold focus:ring-2 focus:ring-emerald-500 outline-none">
                                {wallsDB.map(w => <option key={w.id} value={w.id}>{w.id}</option>)}
                            </select>
                            <ChevronDown className="absolute right-2 top-2.5 text-emerald-500 pointer-events-none" size={14}/>
                        </div>
                        <button onClick={saveCurrentWallChanges} className="w-full bg-emerald-600 hover:bg-emerald-700 text-white text-xs py-2 rounded flex justify-center items-center gap-2 font-bold shadow-sm transition-colors">
                            <Save size={14}/> Guardar Cambios
                        </button>
                    </div>
                )}
                <Section title="Geometría (cm)" icon={<Box size={14}/>}>
                    <div className="grid grid-cols-3 gap-2">
                        <InputGroup label="L" val={L} set={setL} />
                        <InputGroup label="H" val={H} set={setH} />
                        <InputGroup label="t" val={t} set={setT} />
                    </div>
                </Section>
                <Section title="Materiales (kg/cm²)" icon={<Layers size={14}/>}>
                    <div className="grid grid-cols-2 gap-2">
                        <InputGroup label="f'm" val={fm} set={setFm} />
                        <InputGroup label="v'm" val={vm} set={setVm} />
                        <InputGroup label="fy" val={fy} set={setFy} colSpan={2}/>
                    </div>
                </Section>
                <Section title="Castillos (cm)" icon={<Box size={14}/>}>
                    <div className="grid grid-cols-2 gap-2 mb-2">
                        <InputGroup label="b" val={castilloB} set={setCastilloB} />
                        <InputGroup label="h" val={castilloH} set={setCastilloH} />
                    </div>
                    <InputGroup label="As Total (cm²)" val={castilloAs} set={setCastilloAs} help="Ej: 4#3 = 2.84" />
                </Section>
                <Section title="Refuerzo H. (cm)" icon={<Layers size={14}/>}>
                    <div className="flex gap-2 mb-2 text-xs">
                        <button onClick={()=>setShearType('bars')} className={`flex-1 py-1.5 rounded border transition-colors ${shearType==='bars'?'bg-orange-100 border-orange-300 text-orange-800 font-bold':'bg-white border-slate-300'}`}>Barras</button>
                        <button onClick={()=>setShearType('mesh')} className={`flex-1 py-1.5 rounded border transition-colors ${shearType==='mesh'?'bg-orange-100 border-orange-300 text-orange-800 font-bold':'bg-white border-slate-300'}`}>Malla</button>
                    </div>
                    <div className="grid grid-cols-2 gap-2">
                        <InputGroup label="Sep. S" val={sh} set={setSh} />
                        <InputGroup label={shearType==='bars'?'Diám.':'Calibre'} val={shearDiam} set={setShearDiam} />
                        <InputGroup label="fyh (kg/cm²)" val={fyh} set={setFyh} />
                        <InputGroup label="Factor fan" val={fan} set={setFan} />
                    </div>
                </Section>
                <Section title="Cargas (Ton, Tm)" icon={<FileText size={14}/>}>
                    <div className="space-y-2 mb-3">
                        {loads.map(l => (
                            <div key={l.id} className="bg-slate-50 p-2 rounded border border-slate-200 text-xs flex justify-between items-center group relative">
                                <div className="w-full">
                                    <div className="font-bold text-slate-700 flex justify-between items-center mb-1">
                                        <span className="truncate max-w-[150px]">{l.name}</span>
                                        <button onClick={() => setLoads(loads.filter(lo=>lo.id!==l.id))} className="text-slate-300 hover:text-red-500 p-1"><Trash2 size={12}/></button>
                                    </div>
                                    <div className="grid grid-cols-4 gap-1 text-[10px] text-slate-500 font-mono">
                                        <span className="bg-white px-1 rounded border">Pf:{l.pu}</span> 
                                        <span className="bg-white px-1 rounded border">M:{l.mu}</span>
                                        <span className="bg-white px-1 rounded border">Pv:{l.pu_v}</span> 
                                        <span className="bg-white px-1 rounded border">V:{l.vu}</span>
                                    </div>
                                </div>
                            </div>
                        ))}
                    </div>
                    <div className="bg-slate-100 p-2 rounded border border-slate-200">
                        <input className="w-full text-xs p-1.5 mb-2 border rounded" placeholder="Nombre Carga" value={newLoad.name} onChange={e=>setNewLoad({...newLoad, name:e.target.value})} />
                        <div className="grid grid-cols-2 gap-2 mb-2">
                            <input className="text-xs p-1.5 border rounded" type="number" placeholder="Pu Flex" value={newLoad.pu} onChange={e=>setNewLoad({...newLoad, pu:e.target.value})} />
                            <input className="text-xs p-1.5 border rounded" type="number" placeholder="Mu" value={newLoad.mu} onChange={e=>setNewLoad({...newLoad, mu:e.target.value})} />
                            <input className="text-xs p-1.5 border rounded" type="number" placeholder="Pu Corte" value={newLoad.pu_v} onChange={e=>setNewLoad({...newLoad, pu_v:e.target.value})} />
                            <input className="text-xs p-1.5 border rounded" type="number" placeholder="Vu" value={newLoad.vu} onChange={e=>setNewLoad({...newLoad, vu:e.target.value})} />
                        </div>
                        <button onClick={addManualLoad} className="w-full bg-slate-800 text-white text-xs py-2 rounded hover:bg-slate-700 font-medium flex justify-center items-center gap-1"><Plus size={12}/> Agregar Manual</button>
                    </div>
                </Section>
            </div>
        </div>
        <div className="flex-1 flex flex-col p-2 md:p-3 gap-2 md:gap-3 bg-slate-100 overflow-hidden">
            <div className="bg-white rounded-lg shadow-sm border border-slate-200 shrink-0 h-72 md:h-[35%] flex flex-col relative overflow-hidden group">
                <div className="absolute top-2 left-3 z-10 flex gap-2">
                    <div className="bg-white/90 backdrop-blur px-2 py-1 rounded border text-[10px] md:text-xs font-bold text-slate-600 shadow-sm flex items-center gap-1 pointer-events-none">
                        <Move size={12}/> Pan/Zoom
                    </div>
                    <button onClick={() => setWallView({x:0, y:0, scale:1})} className="bg-white/90 p-1.5 rounded border text-slate-600 hover:text-orange-600 shadow-sm" title="Reset View"><RefreshCw size={12}/></button>
                </div>
                <div 
                    className="w-full h-full cursor-move bg-slate-50/50 touch-none" 
                    onWheel={handleWallWheel}
                    onMouseDown={(e)=>{e.stopPropagation(); isDraggingWall.current=true; lastMouseWall.current={x:e.clientX,y:e.clientY}}}
                    onMouseMove={handleWallMouseMove}
                    onMouseUp={()=>{isDraggingWall.current=false}}
                    onMouseLeave={()=>{isDraggingWall.current=false}}
                    onTouchStart={(e)=>{e.stopPropagation(); isDraggingWall.current=true; lastMouseWall.current={x:e.touches[0].clientX,y:e.touches[0].clientY}}}
                    onTouchMove={(e)=>{
                        if(!isDraggingWall.current) return;
                        const dx = e.touches[0].clientX - lastMouseWall.current.x;
                        const dy = e.touches[0].clientY - lastMouseWall.current.y;
                        lastMouseWall.current = {x:e.touches[0].clientX,y:e.touches[0].clientY};
                        setWallView(prev => ({...prev, x:prev.x+dx, y:prev.y+dy}));
                    }}
                    onTouchEnd={()=>{isDraggingWall.current=false}}
                >
                    <WallRender L={L} t={t} b={castilloB} h={castilloH} view={wallView} shearType={shearType} shearSpacing={sh} />
                </div>
            </div>
            <div className="flex-1 bg-white rounded-lg shadow-sm border border-slate-200 flex flex-col overflow-hidden min-h-0">
                {resultTab === 'pm' && (
                    <div 
                        className="flex-1 relative p-1 md:p-2 cursor-move touch-none" 
                        ref={graphContainerRef}
                        onWheel={handleGraphWheel}
                        onMouseDown={(e)=>{isDraggingGraph.current=true; lastMouseGraph.current={x:e.clientX,y:e.clientY}}}
                        onMouseMove={handleGraphMouseMove}
                        onMouseUp={()=>{isDraggingGraph.current=false}}
                        onMouseLeave={()=>{isDraggingGraph.current=false}}
                        onTouchStart={(e)=>{isDraggingGraph.current=true; lastMouseGraph.current={x:e.touches[0].clientX,y:e.touches[0].clientY}}}
                        onTouchMove={(e)=>{
                            if(!isDraggingGraph.current || !graphContainerRef.current) return;
                            const dx = e.touches[0].clientX - lastMouseGraph.current.x;
                            const dy = e.touches[0].clientY - lastMouseGraph.current.y;
                            lastMouseGraph.current = {x:e.touches[0].clientX,y:e.touches[0].clientY};
                            
                            const container = graphContainerRef.current;
                            const rangeX = graphDomain.x[1] - graphDomain.x[0];
                            const rangeY = graphDomain.y[1] - graphDomain.y[0];
                            const scaleX = rangeX / container.clientWidth;
                            const scaleY = rangeY / container.clientHeight;
                            
                            setGraphDomain(prev => ({
                                x: [prev.x[0] - dx * scaleX, prev.x[1] - dx * scaleX],
                                y: [prev.y[0] + dy * scaleY, prev.y[1] + dy * scaleY] 
                            }));
                        }}
                        onTouchEnd={()=>{isDraggingGraph.current=false}}
                    >
                        <div className="absolute top-2 right-2 z-10 flex gap-1">
                             <button onClick={() => setGraphDomain({x:[-10,100], y:[-20, 100]})} className="bg-white/90 p-1.5 rounded border text-slate-600 hover:text-orange-600 shadow-sm"><RefreshCw size={14}/></button>
                        </div>
                        <h3 className="text-[10px] md:text-xs font-bold text-center mb-1 text-slate-500 absolute w-full pointer-events-none top-2">Diagrama P-M (Método Optativo)</h3>
                        <ResponsiveContainer width="100%" height="100%">
                            <ComposedChart margin={{top: 30, right: 20, bottom: 20, left: 0}}>
                                <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                                <XAxis dataKey="M" type="number" domain={graphDomain.x} name="Momento" unit="Tm" tick={{fontSize:10, fill:'#64748b'}} allowDataOverflow tickFormatter={(val) => val.toFixed(1)} />
                                <YAxis dataKey="P" type="number" domain={graphDomain.y} name="Carga" unit="Ton" tick={{fontSize:10, fill:'#64748b'}} allowDataOverflow tickFormatter={(val) => val.toFixed(1)} />
                                <Tooltip content={<CustomTooltip />} />
                                <ReferenceLine x={0} stroke="#cbd5e1" />
                                <ReferenceLine y={0} stroke="#cbd5e1" />
                                <Area type="linear" dataKey="P" data={results.interactionData} name="Resistencia" stroke="#ea580c" fill="#ea580c" fillOpacity={0.15} strokeWidth={2} dot={false} activeDot={false} isAnimationActive={false} />
                                {loads.map((l, i) => (
                                    <Scatter key={l.id} name={l.name} data={[{M: Math.abs(l.mu), P: l.pu, name: l.name}]} fill={i%2===0?"#2563eb":"#7c3aed"} shape="circle" />
                                ))}
                            </ComposedChart>
                        </ResponsiveContainer>
                    </div>
                )}
                {resultTab === 'shear' && (
                    <div className="flex-1 flex flex-col overflow-hidden">
                        <div className="p-3 border-b border-slate-100 bg-slate-50 flex justify-between items-center shrink-0">
                            <div>
                                <h3 className="font-bold text-slate-700 text-sm">Revisión Cortante</h3>
                                <p className="text-[10px] text-slate-500">FE: {results.FE.toFixed(2)} | At: {results.At} cm²</p>
                            </div>
                        </div>
                        <div className="flex-1 overflow-y-auto p-3 space-y-3 custom-scrollbar">
                            {results.detailedResults.map(res => (
                                <div key={res.id} className="border rounded-lg p-3 bg-white shadow-sm hover:shadow-md transition-shadow">
                                    <div className="flex justify-between items-center mb-2">
                                        <div className="flex items-center gap-2">
                                            <span className={`p-1 rounded-full ${res.shearStatus === 'OK' ? 'bg-green-100 text-green-700' : 'bg-red-100 text-red-700'}`}>
                                                {res.shearStatus === 'OK' ? <CheckCircle size={14}/> : <XCircle size={14}/>}
                                            </span>
                                            <span className="font-bold text-sm text-slate-800">{res.name}</span>
                                        </div>
                                        <div className="text-right">
                                            <span className="text-[10px] text-slate-400 block">D/C</span>
                                            <span className={`font-mono font-bold ${res.shearRatio > 1 ? 'text-red-600' : 'text-green-600'}`}>{res.shearRatio.toFixed(2)}</span>
                                        </div>
                                    </div>
                                    <div className="grid grid-cols-3 gap-2 text-xs font-mono bg-slate-50 p-2 rounded border border-slate-100 mb-2">
                                        <div><p className="text-slate-400 text-[9px]">P (Corte)</p><p className="font-bold">{res.Pu_v.toFixed(1)}</p></div>
                                        <div><p className="text-slate-400 text-[9px]">Vu (Act)</p><p className="font-bold">{res.Vu.toFixed(2)}</p></div>
                                        <div><p className="text-slate-400 text-[9px]">VR (Res)</p><p className="font-bold text-blue-600">{res.VR.toFixed(2)}</p></div>
                                    </div>
                                    <div className="text-[10px] text-slate-500 font-mono bg-amber-50/50 p-2 rounded border border-amber-100/50 flex flex-col gap-1.5">
                                        <div>
                                            <div className="flex justify-between border-b border-amber-200/50 pb-0.5">
                                                <span className="font-semibold">VmR (Mamp.)</span><span className="font-bold">{res.VmR.toFixed(2)}</span>
                                            </div>
                                            <p className="text-[8px] mt-1 text-slate-400 leading-tight">
                                                {res.details.isTension ? (
                                                    <>
                                                        VmR = 0 (Muro en tensión)<br/>
                                                        = 0
                                                    </>
                                                ) : res.details.vmr_val > res.details.vmr_limit ? (
                                                    <>
                                                        VmR = 1.5 F_R v_m A_t<br/>
                                                        = 1.5(0.7)({vm.toFixed(1)})({results.At.toFixed(1)}) / 1000
                                                    </>
                                                ) : (
                                                    <>
                                                        VmR = F_R (0.5 v_m * A_t + 0.3 P) f<br/>
                                                        = 0.7(0.5({vm.toFixed(1)})({results.At.toFixed(1)}) + 0.3({Math.abs(res.details.Pu_v_kg || 0).toFixed(0)}))({res.details.f.toFixed(2)}) / 1000
                                                    </>
                                                )}
                                            </p>
                                        </div>
                                        <div>
                                            <div className="flex justify-between border-b border-amber-200/50 pb-0.5">
                                                <span className="font-semibold">VsR (Acero)</span><span className="font-bold">{res.VsR.toFixed(2)}</span>
                                            </div>
                                            <p className="text-[8px] mt-1 text-slate-400 leading-tight">
                                                VsR = F_R * η * p_h f_yh * A_t<br/>
                                                = 0.7({res.details.n.toFixed(2)})({res.details.ph_fyh.toFixed(1)})({results.At.toFixed(1)}) / 1000
                                            </p>
                                        </div>
                                    </div>
                                </div>
                            ))}
                        </div>
                    </div>
                )}
                {resultTab === 'summary' && (
                    <div className="flex-1 flex flex-col overflow-hidden">
                        <div className="p-3 border-b border-slate-100 bg-slate-50 shrink-0 flex justify-between items-center">
                            <h3 className="font-bold text-slate-700 text-sm flex items-center gap-2"><Table size={14}/> Resumen (Muro Actual)</h3>
                            <button onClick={()=>handleGeneratePDF([])} className="text-[10px] flex items-center gap-1 bg-slate-200 hover:bg-slate-300 px-2 py-1 rounded text-slate-700 font-bold transition-colors">
                                <FileText size={12}/> PDF Individual
                            </button>
                        </div>
                        <div className="flex-1 overflow-auto p-2 md:p-4 custom-scrollbar">
                            <table className="w-full text-[10px] md:text-xs border-collapse">
                                <thead className="bg-slate-100 text-slate-500 font-bold sticky top-0 z-10 shadow-sm">
                                    <tr>
                                        <th className="p-2 border border-slate-200 text-left bg-slate-100">Carga</th>
                                        <th className="p-2 border border-slate-200 text-center bg-slate-100 hidden sm:table-cell">Pu (Flex)</th>
                                        <th className="p-2 border border-slate-200 text-center bg-slate-100 hidden sm:table-cell">Mu</th>
                                        <th className="p-2 border border-slate-200 text-center bg-slate-100">Ratio P-M</th>
                                        <th className="p-2 border border-slate-200 text-center bg-slate-100 hidden sm:table-cell">Pu (Corte)</th>
                                        <th className="p-2 border border-slate-200 text-center bg-slate-100 hidden sm:table-cell">Vu</th>
                                        <th className="p-2 border border-slate-200 text-center bg-slate-100">Ratio V</th>
                                        <th className="p-2 border border-slate-200 text-center bg-slate-100">Estado</th>
                                    </tr>
                                </thead>
                                <tbody className="bg-white divide-y divide-slate-100">
                                    {results.detailedResults.map(r => {
                                        const globalStatus = r.pmStatus === 'OK' && r.shearStatus === 'OK';
                                        return (
                                            <tr key={r.id} className="hover:bg-slate-50">
                                                <td className="p-2 border border-slate-200 font-medium whitespace-nowrap">{r.name}</td>
                                                <td className="p-2 border border-slate-200 text-right font-mono hidden sm:table-cell">{r.Pu.toFixed(1)}</td>
                                                <td className="p-2 border border-slate-200 text-right font-mono hidden sm:table-cell">{r.Mu.toFixed(1)}</td>
                                                <td className="p-2 border border-slate-200 text-center">
                                                    <span className={`px-1.5 py-0.5 rounded ${r.pmRatio > 1 ? 'bg-red-100 text-red-700' : 'bg-green-100 text-green-700'} font-bold`}>
                                                        {r.pmRatio.toFixed(2)}
                                                    </span>
                                                </td>
                                                <td className="p-2 border border-slate-200 text-right font-mono hidden sm:table-cell">{r.Pu_v.toFixed(1)}</td>
                                                <td className="p-2 border border-slate-200 text-right font-mono hidden sm:table-cell">{r.Vu.toFixed(1)}</td>
                                                <td className="p-2 border border-slate-200 text-center">
                                                    <span className={`px-1.5 py-0.5 rounded ${r.shearRatio > 1 ? 'bg-red-100 text-red-700' : 'bg-green-100 text-green-700'} font-bold`}>
                                                        {r.shearRatio.toFixed(2)}
                                                    </span>
                                                </td>
                                                <td className="p-2 border border-slate-200 text-center">
                                                    {globalStatus ? <CheckCircle size={16} className="text-green-500 mx-auto"/> : <XCircle size={16} className="text-red-500 mx-auto"/>}
                                                </td>
                                            </tr>
                                        )
                                    })}
                                </tbody>
                            </table>
                        </div>
                    </div>
                )}
            </div>
        </div>
      </div>
    </div>
  );
};

// --- COMPONENTES AUXILIARES ---
const Section = ({ title, icon, children }) => (
    <section className="mb-6">
        <h3 className="text-[11px] font-bold text-slate-400 uppercase tracking-wider mb-2 flex items-center gap-2">{icon} {title}</h3>
        {children}
    </section>
);

const InputGroup = ({ label, val, set, colSpan=1, help, readOnly }) => (
    <div className={`col-span-${colSpan}`}>
        <label className="text-[10px] uppercase font-bold text-slate-400 mb-0.5 block truncate" title={label}>{label}</label>
        <input 
            type="number" 
            value={val} 
            onChange={e => set(parseFloat(e.target.value))} 
            className={`w-full border border-slate-200 p-2 rounded text-xs font-medium focus:outline-none focus:ring-2 focus:ring-orange-500 transition-all bg-white text-slate-700`}
            readOnly={readOnly}
        />
        {help && <p className="text-[9px] text-slate-400 mt-0.5 leading-tight">{help}</p>}
    </div>
);

const WallRender = ({ L, t, b, h, view, shearType, shearSpacing }) => {
    const padding = 50;
    const baseWidth = 800;
    const baseHeight = 300;
    const fitScale = (baseWidth - padding * 2) / L;
    const transformStr = `translate(${view.x + baseWidth/2}, ${view.y + baseHeight/2}) scale(${view.scale * fitScale})`;

    return (
        <svg width="100%" height="100%" viewBox={`0 0 ${baseWidth} ${baseHeight}`} className="pointer-events-none select-none">
            <defs>
                <pattern id="hatch" width="8" height="8" patternUnits="userSpaceOnUse" patternTransform="rotate(45)">
                    <rect width="1" height="8" transform="translate(0,0)" fill="#fb923c" opacity="0.3"/>
                </pattern>
                <marker id="arrow" markerWidth="6" markerHeight="6" refX="3" refY="3" orient="auto" markerUnits="strokeWidth">
                    <path d="M0,0 L0,6 L6,3 z" fill="#64748b" />
                </marker>
            </defs>
            <g transform={transformStr}>
                <line x1={-10} y1={0} x2={10} y2={0} stroke="#cbd5e1" strokeWidth={1/fitScale} />
                <line x1={0} y1={-10} x2={0} y2={10} stroke="#cbd5e1" strokeWidth={1/fitScale} />
                <rect x={-L/2} y={-t/2} width={L} height={t} fill="url(#hatch)" stroke="#c2410c" strokeWidth={2/fitScale} />
                <rect x={-L/2} y={-h/2} width={b} height={h} fill="#e2e8f0" stroke="#475569" strokeWidth={2/fitScale} />
                <rect x={L/2 - b} y={-h/2} width={b} height={h} fill="#e2e8f0" stroke="#475569" strokeWidth={2/fitScale} />
                <line x1={-L/2 + b} y1={0} x2={L/2 - b} y2={0} stroke="#f97316" strokeWidth={1/fitScale} strokeDasharray={shearType==='mesh'?"4,2":""} />
                <text x={0} y={-t/2 - 5} fontSize={12/fitScale} fill="#f97316" textAnchor="middle">
                    {shearType === 'bars' ? `Est @ ${shearSpacing}cm` : `Malla @ ${shearSpacing}cm`}
                </text>
                <g transform={`translate(0, ${Math.max(h, t)/2 + 20})`}>
                    <line x1={-L/2} y1={0} x2={L/2} y2={0} stroke="#64748b" strokeWidth={1/fitScale} markerStart="url(#arrow)" markerEnd="url(#arrow)"/>
                    <text x={0} y={-5} fontSize={14/fitScale} fill="#475569" textAnchor="middle">{L} cm</text>
                </g>
            </g>
        </svg>
    );
};

const CustomTooltip = ({ active, payload, label }) => {
    if (active && payload && payload.length) {
      return (
        <div className="bg-white/95 p-2 border border-slate-200 shadow-xl rounded text-xs backdrop-blur-sm z-50">
          <p className="font-bold mb-1 border-b border-slate-100 pb-1 text-slate-700">{label !== undefined ? `M: ${parseFloat(label).toFixed(2)} Tm` : ''}</p>
          {payload.map((p, index) => (
            <div key={index} style={{ color: p.color }} className="flex justify-between gap-3 font-mono">
              <span>{p.name}:</span>
              <span>P={p.payload.P?.toFixed(2)} Ton</span>
            </div>
          ))}
        </div>
      );
    }
    return null;
};

export default App;