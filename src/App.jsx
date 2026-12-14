import React, { useEffect, useMemo, useState } from 'react';

const ESSENTIAL_COLUMNS = [
  'Asiento',
  'Fecha',
  'Fuente',
  'Cuenta Contable',
  'Descripción de Cuenta',
  'Referencia',
  'Débito Dolar',
  'Crédito Dolar',
  'Débito VES',
  'Crédito VES',
];

const DEFAULT_CUENTAS = {
  '1.1.3.01.1.001': 'Cuentas por Cobrar Clientes Nacionales',
  '1.1.1.02.1.009': 'Bancos Nacionales Moneda Nacional',
  '1.1.1.02.1.004': 'Bancos Nacionales Moneda Nacional',
  '1.1.1.02.1.016': 'Bancos Nacionales Moneda Nacional',
  '1.1.1.02.1.112': 'Bancos Nacionales Moneda Nacional',
  '1.1.1.02.6.001': 'Bancos Moneda Extranjera',
  '1.1.1.03.6.026': 'Fondos por Depositar / Tránsito',
  '1.1.1.04.6.003': 'Caja / Efectivo',
  '1.1.1.06.6.003': 'Efectos y Depósitos en Tránsito',
  '1.1.4.01.7.020': 'Transferencias Electrónicas por Conciliar',
  '1.1.4.01.7.021': 'TEF Bancos por Conciliar',
  '1.1.4.01.7.044': 'Cuentas por Cobrar Cruce Relacionadas',
  '1.9.1.01.3.009': 'Cuentas por Cobrar Varios ME',
  '2.1.2.05.1.005': 'Reintegros / Anticipos por Aplicar a Clientes',
  '2.1.3.04.1.001': 'IVA Débito Fiscal / Retenciones por Aplicar',
  '2.1.3.04.1.006': 'Retenciones de IVA Clientes',
  '4.1.1.21.4.001': 'Devoluciones, Rebajas y Ajustes en Ventas',
  '4.1.1.22.4.001': 'Descuentos y Bonificaciones en Ventas',
  '6.1.1.12.1.001': 'Diferencial Cambiario',
  '7.1.3.19.1.012': 'Gastos de Mercadeo / Publicidad / Otros',
};

const COMPANIES = [
  { id: 'febeca', name: 'Febeca', shortLabel: 'FEBECA', logo: '/logos/febeca.png', accent: 'text-neutral-700' },
  { id: 'beval', name: 'Beval', shortLabel: 'BEVAL', logo: '/logos/beval.png', accent: 'text-neutral-700' },
  { id: 'sillaca', name: 'Sillaca', shortLabel: 'SILLACA', logo: '/logos/sillaca.png', accent: 'text-neutral-600' },
  { id: 'prisma', name: 'Prisma', shortLabel: 'PRISMA', logo: '/logos/prisma.png', accent: 'text-neutral-800' },
];

const CONSOLIDATED_COMPANY = {
  id: 'consolidado',
  name: 'Todas las casas (consolidado)',
  shortLabel: 'CONSOLIDADO',
};

const GROUP_META = {
  'Grupo 2': {
    title: 'Grupo 2: Diferencial Cambiario',
    description: 'Diferencial Cambiario',
  },
  'Grupo 3': {
    title: 'Grupo 3: N/C',
    description: 'N/C (Varios Subgrupos)',
  },
  'Grupo 7': {
    title: 'Grupo 7: Devoluciones y Rebajas',
    description: 'Devoluciones y Rebajas (Varios Subgrupos)',
  },
  'Grupo 8': {
    title: 'Grupo 8: Cobranzas',
    description: 'Cobranzas (Varios Subgrupos)',
  },
  'Grupo 9': {
    title: 'Grupo 9: Retenciones - IVA',
    description: 'Retenciones (Varios Subgrupos)',
  },
  'Grupo 10': {
    title: 'Grupo 10: Traspasos',
    description: 'Traspasos',
  },
  'Grupo 13': {
    title: 'Grupo 13: Operaciones Reversadas / Anuladas',
    description: 'Operaciones Reversadas / Anuladas',
  },
  'Grupo 16': {
    title: 'Grupo 16: Cuentas por Cobrar - Varios en ME',
    description: 'Cuentas por Cobrar - Varios en ME',
  },
  'Grupo 17': {
    title: 'Grupo 17: Asientos por Clasificar',
    description: 'Asientos por Clasificar',
  },
};

const ORDERED_GROUPS = [
  'Grupo 2',
  'Grupo 3',
  'Grupo 7',
  'Grupo 8',
  'Grupo 9',
  'Grupo 10',
  'Grupo 13',
  'Grupo 16',
  'Grupo 17',
];

const GOOGLE_CLIENT_ID = import.meta.env.VITE_GOOGLE_CLIENT_ID || '';

function loadGoogleIdentityScript() {
  return new Promise((resolve, reject) => {
    if (window.google?.accounts?.oauth2) {
      resolve(window.google);
      return;
    }
    const existing = document.querySelector('script[data-gis="true"]');
    if (existing) {
      existing.addEventListener('load', () => {
        if (window.google?.accounts?.oauth2) resolve(window.google);
        else reject(new Error('Google Identity Services no quedó disponible.'));
      });
      existing.addEventListener('error', () =>
        reject(new Error('No se pudo cargar el script de Google Identity Services.'))
      );
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://accounts.google.com/gsi/client';
    script.async = true;
    script.defer = true;
    script.dataset.gis = 'true';
    script.onload = () => {
      if (window.google?.accounts?.oauth2) resolve(window.google);
      else reject(new Error('Google Identity Services no quedó disponible.'));
    };
    script.onerror = () =>
      reject(new Error('Error de red al cargar el acceso con Google.'));
    document.head.appendChild(script);
  });
}

function buildDefaultReportTitle(companyId) {
  if (!companyId || companyId === 'consolidado') {
    return 'Análisis de Asientos de Cuentas por Cobrar — PAQUETE CC CONSOLIDADO (SOFTLAND ERP)';
  }
  const found = COMPANIES.find((c) => c.id === companyId);
  const tag = found ? ` ${found.shortLabel}` : '';
  return `Análisis de Asientos de Cuentas por Cobrar — PAQUETE CC${tag} (SOFTLAND ERP)`;
}

function loadSheetJsFromCdn() {
  return new Promise((resolve, reject) => {
    if (window.XLSX) {
      resolve(window.XLSX);
      return;
    }
    const existing = document.querySelector('script[data-sheetjs="true"]');
    if (existing) {
      existing.addEventListener('load', () => resolve(window.XLSX));
      existing.addEventListener('error', () => reject(new Error('No se pudo cargar SheetJS desde CDN.')));
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
    script.async = true;
    script.dataset.sheetjs = 'true';
    script.onload = () => {
      if (window.XLSX) resolve(window.XLSX);
      else reject(new Error('SheetJS no quedó disponible en window.XLSX.'));
    };
    script.onerror = () => reject(new Error('Error de red al cargar SheetJS.'));
    document.head.appendChild(script);
  });
}

function normalizeHeader(name) {
  return String(name || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]/g, '');
}

function parseNumber(val) {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (val == null || val === '') return 0;
  let s = String(val).trim().replace(/\s+/g, '');
  if (/^-?\d{1,3}(\.\d{3})*,\d+$/.test(s)) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (/^-?\d{1,3}(,\d{3})*\.\d+$/.test(s)) {
    s = s.replace(/,/g, '');
  } else {
    s = s.replace(',', '.');
  }
  const n = Number(s);
  if (!Number.isFinite(n)) throw new Error(`Importe inválido: ${val}`);
  return n;
}

function formatDateDisplay(value) {
  if (!value) return '';
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.toISOString().slice(0, 10);
  }
  if (typeof value === 'number' && value > 20000) {
    const utcDays = Math.floor(value - 25569);
    const dt = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(dt.getTime())) return dt.toISOString().slice(0, 10);
  }
  const str = String(value).trim();
  const parsed = new Date(str);
  if (!Number.isNaN(parsed.getTime()) && /\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}/.test(str)) {
    return parsed.toISOString().slice(0, 10);
  }
  return str;
}

function formatMoney(num, decimals = 2) {
  return (Number(num) || 0).toLocaleString('es-VE', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

function mapRawRow(raw, catalog) {
  const indexByNorm = {};
  Object.keys(raw).forEach((key) => {
    indexByNorm[normalizeHeader(key)] = raw[key];
  });

  const pick = (...aliases) => {
    for (const alias of aliases) {
      const k = normalizeHeader(alias);
      if (k in indexByNorm && indexByNorm[k] !== undefined && indexByNorm[k] !== null) {
        return indexByNorm[k];
      }
    }
    return '';
  };

  const asiento = String(pick('Asiento', 'Comprobante', 'NroAsiento')).trim();
  const fecha = formatDateDisplay(pick('Fecha', 'FechaContable'));
  const fuente = String(pick('Fuente', 'Documento', 'DocOrigen')).trim();
  const cuenta = String(pick('Cuenta Contable', 'Cuenta', 'CodCuenta', 'CodigoCuenta')).trim();
  const rawDesc = String(pick('Descripción de Cuenta', 'Descripcion de Cuenta', 'DescripcionCuenta', 'NombreCuenta')).trim();
  const descripcionCuenta = rawDesc || catalog[cuenta] || '';
  const referencia = String(pick('Referencia', 'Glosa', 'Detalle', 'Concepto')).trim();
  const debitoDolar = parseNumber(pick('Débito Dolar', 'Debito Dolar', 'Débito Dólar', 'Debito Dólar', 'DebitoUSD', 'DebUSD'));
  const creditoDolar = parseNumber(pick('Crédito Dolar', 'Credito Dolar', 'Crédito Dólar', 'Credito Dólar', 'CreditoUSD', 'CredUSD'));
  const debitoVES = parseNumber(pick('Débito VES', 'Debito VES', 'Débito Bs', 'Debito Bs', 'DebitoVES', 'DebVES'));
  const creditoVES = parseNumber(pick('Crédito VES', 'Credito VES', 'Crédito Bs', 'Credito Bs', 'CreditoVES', 'CredVES'));

  return {
    NIT: String(pick('NIT','RIF','Cliente')),
    Usuario: String(pick('Usuario','Usuario Registro')),
    Asiento: asiento,
    Fecha: fecha,
    Fuente: fuente,
    'Cuenta Contable': cuenta,
    'Descripción de Cuenta': descripcionCuenta,
    Referencia: referencia,
    'Débito Dolar': debitoDolar,
    'Crédito Dolar': creditoDolar,
    'Débito VES': debitoVES,
    'Crédito VES': creditoVES,
  };
}

function analyzeEntries(rows, thresholdUsd = 5) {
  const validRows = rows.filter(
    (r) =>
      r.Asiento ||
      r.Fuente ||
      r['Cuenta Contable'] ||
      r.Referencia ||
      r['Débito Dolar'] !== 0 ||
      r['Crédito Dolar'] !== 0 ||
      r['Débito VES'] !== 0 ||
      r['Crédito VES'] !== 0
  );

  const byAsiento = new Map();
  validRows.forEach((row, idx) => {
    const key = row.Asiento || `SIN_ASIENTO_${idx + 1}`;
    if (!byAsiento.has(key)) byAsiento.set(key, []);
    byAsiento.get(key).push({ ...row, _idx: idx });
  });

  const detailLines = [];
  const correlativo = [];

  byAsiento.forEach((lines, asientoKey) => {
    const sumDebUsd = lines.reduce((acc, l) => acc + l['Débito Dolar'], 0);
    const sumCredUsd = lines.reduce((acc, l) => acc + l['Crédito Dolar'], 0);
    const sumDebVes = lines.reduce((acc, l) => acc + l['Débito VES'], 0);
    const sumCredVes = lines.reduce((acc, l) => acc + l['Crédito VES'], 0);

    const totalUsd = Math.max(sumDebUsd, sumCredUsd);
    const totalVes = Math.max(sumDebVes, sumCredVes);

    const isBalancedUsd = Math.abs(sumDebUsd - sumCredUsd) <= 0.03;
    const isBalancedVes = Math.abs(sumDebVes - sumCredVes) <= 0.05;

    const fuentesUpper = lines.map((l) => l.Fuente.toUpperCase());
    const cuentasSet = new Set(lines.map((l) => l['Cuenta Contable'].trim()));
    const refsUpper = lines.map((l) => l.Referencia.toUpperCase());
    const joinedRefs = refsUpper.join(' | ');

    let grupo = 'Grupo 17';
    let subgrupo = `${grupo} - General`;

    const isAnulado =
      joinedRefs.includes('NO CORRESPONDE') ||
      joinedRefs.includes('ANULAD') ||
      joinedRefs.includes('REVERS') ||
      (fuentesUpper.some((f) => f.startsWith('N/C')) && fuentesUpper.some((f) => f.startsWith('N/D')));

    if (isAnulado) {
      grupo = 'Grupo 13';
      subgrupo = 'Grupo 13: Operaciones Reversadas / Anuladas';
    } else if (fuentesUpper.some((f) => f.startsWith('O/CRET'))) {
      grupo = 'Grupo 9';
      subgrupo = 'Grupo 9: Retenciones - IVA';
    } else if (
      fuentesUpper.some((f) => f.startsWith('TEFR') || f.startsWith('DEPR') || f.startsWith('RECR')) ||
      [...cuentasSet].some((c) => c.startsWith('1.1.1.') || c.startsWith('1.1.4.01.7.020') || c.startsWith('1.1.4.01.7.021'))
    ) {
      grupo = 'Grupo 8';
      if ([...cuentasSet].some((c) => c.startsWith('1.1.1.03.') || c.startsWith('1.1.1.06.'))) {
        subgrupo = 'Grupo 8: Cobranzas - Fondos por Depositar';
      } else if ([...cuentasSet].some((c) => c.startsWith('1.1.4.01.7.021'))) {
        subgrupo = 'Grupo 8: Cobranzas - TEF (Bancos)';
      } else {
        subgrupo = 'Grupo 8: Cobranzas - Con Diferencial Cambiario';
      }
    } else if ([...cuentasSet].some((c) => c.startsWith('1.9.1.01.3.') || c.startsWith('1.1.4.01.7.044'))) {
      grupo = 'Grupo 16';
      subgrupo = 'Grupo 16: Cuentas por Cobrar - Varios en ME';
    } else if (
      joinedRefs.includes('TRASPASO') &&
      [...cuentasSet].some((c) => c === '4.1.1.21.4.001')
    ) {
      grupo = 'Grupo 10';
      subgrupo = 'Grupo 10: Traspasos';
    } else if (fuentesUpper.some((f) => f.startsWith('N/C'))) {
      grupo = 'Grupo 3';
      if (joinedRefs.includes('AVISO')) {
        subgrupo = 'Grupo 3: N/C - Avisos de Crédito';
      } else if (joinedRefs.includes('DIF') && [...cuentasSet].some((c) => c.startsWith('4.1.1.22.'))) {
        subgrupo = 'Grupo 3: N/C - Posible Error de Cuenta (Ref. Diferencial)';
      } else if (joinedRefs.includes('DSCTO') || joinedRefs.includes('DESCUENTO') || joinedRefs.includes('DIFERENCIA EN PRECIO')) {
        subgrupo = 'Grupo 3: N/C - Descuentos';
      } else {
        subgrupo = 'Grupo 3: N/C - Otros';
      }
    } else if ([...cuentasSet].some((c) => c === '4.1.1.21.4.001')) {
      grupo = 'Grupo 7';
      if (totalUsd <= thresholdUsd && !joinedRefs.includes('DIF')) {
        subgrupo = `Grupo 7: Devoluciones y Rebajas - Limpieza (<= $${thresholdUsd})`;
      } else {
        subgrupo = 'Grupo 7: Devoluciones y Rebajas - Otros Ajustes';
      }
    } else if (
      [...cuentasSet].some((c) => c === '6.1.1.12.1.001') ||
      joinedRefs.includes('DIF. CAMBIARIO') ||
      joinedRefs.includes('DIF EN CAMBIO')
    ) {
      grupo = 'Grupo 2';
      subgrupo = 'Grupo 2: Diferencial Cambiario';
    } else if ([...cuentasSet].some((c) => c === '2.1.2.05.1.005')) {
      grupo = 'Grupo 17';
      subgrupo = 'Grupo 17: Asientos por Clasificar';
    }

    const lineStates = lines.map((l) => {

      const refU = l.Referencia.toUpperCase();
      const cta = l['Cuenta Contable'].trim();

      if (!isBalancedUsd || !isBalancedVes) {
        return `Incidencia: Asiento descuadrado (USD: ${sumDebUsd.toFixed(2)}/${sumCredUsd.toFixed(2)} | VES: ${sumDebVes.toFixed(2)}/${sumCredVes.toFixed(2)}).`;
      }
      if (!l.Asiento || !cta || !l.Fecha || !l.Fuente) return 'Incidencia: Datos esenciales incompletos.';
      if (/PRECARGA ERRADA|NO CORRESPONDE/.test(refU)) return 'Incidencia: Referencia inválida; verificar documento original.';
      if (isAnulado) return 'Incidencia: Posible reverso; verificar documento y contrapartida original.';
      if (!l['Descripción de Cuenta']) return 'Incidencia: Cuenta sin identificar; validar catálogo.';
      if (grupo === 'Grupo 2' && !refU.includes('DIF') && !refU.includes('CAMBIO')) {
        return `Incidencia: Referencia '${l.Referencia}' no parece indicar Diferencial Cambiario.`;
      }
      if (grupo === 'Grupo 3') {
        if (refU.includes('DIF') && cta.startsWith('4.1.1.22.')) {
          return 'Incidencia: Diferencial Cambiario registrado en cuenta de Descuentos/NC.';
        }
        if (lines.length < 3 && !cuentasSet.has('4.1.1.22.4.001')) {
          return 'Incidencia: Asiento de N/C incompleto (Falta cuenta de Descuento 4.1.1.22.4.001).';
        }
      }
      if (grupo === 'Grupo 7' && (refU.includes('DIF') || refU.includes('TASA'))) {
        return "Incidencia: Referencia indica 'Diferencial/Tasa' pero usa cuenta de Devoluciones.";
      }
      if (grupo === 'Grupo 16' && !cuentasSet.has('1.1.4.01.7.044')) {
        return 'Incidencia: Cruce de cuentas sin cuenta 1.1.4.01.7.044.';
      }
      if (grupo === 'Grupo 17') {
        return 'Incidencia: Cuenta Transitoria. Verificar cruce en Mayor antes de mayorizar.';
      }
      return 'Conciliado';
    });

    const hasIncidencia = lineStates.some((st) => st.startsWith('Incidencia'));
    const estadoGlobal = hasIncidencia
      ? 'Incidencia (Revisar)'
      : 'Conciliado';

    correlativo.push({
      Asiento: asientoKey,
      'Estado Global': estadoGlobal,
      Grupo: grupo,
      Fecha: lines[0]?.Fecha || '',
      Fuente: lines[0]?.Fuente || '',
      'Total Asiento ($)': Number(totalUsd.toFixed(2)),
      'Total Asiento (Bs)': Number(totalVes.toFixed(2)),
      _hasIncidencia: hasIncidencia,
    });

    lines.forEach((l, i) => {
      detailLines.push({
        ...l,
        Asiento: asientoKey,
        Grupo: grupo,
        Subgrupo: subgrupo,
        Estado: lineStates[i],
      });
    });
  });

  const directory = ORDERED_GROUPS.map((grp) => {
    const grpCorrelativo = correlativo.filter((c) => c.Grupo === grp);
    const grpLines = detailLines.filter((d) => d.Grupo === grp);
    const hasInc = grpCorrelativo.some((c) => c._hasIncidencia);
    return {
      'Nombre de la Hoja': grp,
      'Descripción del Contenido': GROUP_META[grp].description,
      Observaciones: hasInc ? 'Incidencia Encontrada' : 'Conciliado',
      _asientos: grpCorrelativo.length,
      _lineas: grpLines.length,
      _totalUsd: grpCorrelativo.reduce((a, b) => a + b['Total Asiento ($)'], 0),
      _totalVes: grpCorrelativo.reduce((a, b) => a + b['Total Asiento (Bs)'], 0),
    };
  });

  return {
    directory,
    correlativo,
    detailLines,
    summary: {
      totalAsientos: correlativo.length,
      totalLineas: detailLines.length,
      conciliados: correlativo.filter((c) => c['Estado Global'] === 'Conciliado').length,
      anulados: correlativo.filter((c) => c['Estado Global'] === 'Conciliado (Anulado)').length,
      incidencias: correlativo.filter((c) => c._hasIncidencia).length,
      totalUsd: correlativo.reduce((a, b) => a + b['Total Asiento ($)'], 0),
      totalVes: correlativo.reduce((a, b) => a + b['Total Asiento (Bs)'], 0),
    },
  };
}

function buildSubgroupBlocks(lines) {
  const map = new Map();
  lines.forEach((l) => {
    const key = l.Subgrupo || l.Grupo;
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(l);
  });
  return Array.from(map.entries()).map(([subgrupo, items]) => ({
    subgrupo,
    items,
    debUsd: items.reduce((a, b) => a + b['Débito Dolar'], 0),
    credUsd: items.reduce((a, b) => a + b['Crédito Dolar'], 0),
    debVes: items.reduce((a, b) => a + b['Débito VES'], 0),
    credVes: items.reduce((a, b) => a + b['Crédito VES'], 0),
  }));
}

function CompanyMark({ company, failedLogos, onLogoError }) {
  const showFallback = failedLogos[company.id];
  if (!showFallback) {
    return (
      <img
        src='/logos/prisma.png'
        alt='PRISMA'
        onError={() => onLogoError(company.id)}
        className="h-9 max-w-[125px] object-contain"
      />
    );
  }
  return (
    <span className={`text-xl font-extrabold tracking-tight ${company.accent}`}>
      {company.name}
    </span>
  );
}

function WelcomeScreen({
  onGoogleSuccess,
  onContinueWithoutClientId,
  failedLogos,
  onLogoError,
}) {
  const [isLoadingAuth, setIsLoadingAuth] = useState(false);
  const [authError, setAuthError] = useState('');

  useEffect(() => {
    if (GOOGLE_CLIENT_ID) {
      loadGoogleIdentityScript().catch(() => {});
    }
  }, []);

  async function handleGoogleLoginClick() {
    setAuthError('');
    if (!GOOGLE_CLIENT_ID) {
      setAuthError(
        'Falta configurar VITE_GOOGLE_CLIENT_ID en .env o Vercel para abrir el selector de cuentas Google.'
      );
      return;
    }

    setIsLoadingAuth(true);
    try {
      const google = await loadGoogleIdentityScript();
      const tokenClient = google.accounts.oauth2.initTokenClient({
        client_id: GOOGLE_CLIENT_ID,
        scope: 'openid email profile',
        prompt: 'select_account',
        callback: async (tokenResponse) => {
          if (tokenResponse?.error || !tokenResponse?.access_token) {
            setAuthError('No se completó el inicio de sesión con Google.');
            setIsLoadingAuth(false);
            return;
          }
          try {
            const res = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
              headers: { Authorization: `Bearer ${tokenResponse.access_token}` },
            });
            if (!res.ok) {
              throw new Error('No se pudo obtener el correo de la cuenta de Google.');
            }
            const profile = await res.json();
            if (!profile?.email) {
              throw new Error('La cuenta de Google no devolvió un correo electrónico.');
            }
            onGoogleSuccess({
              email: profile.email,
              name: profile.name || profile.email,
              picture: profile.picture || '',
              mode: 'google',
            });
          } catch (err) {
            setAuthError(err.message || 'Error al leer el perfil de Google.');
          } finally {
            setIsLoadingAuth(false);
          }
        },
        error_callback: () => {
          setAuthError('Se canceló o bloqueó la ventana de Google.');
          setIsLoadingAuth(false);
        },
      });

      tokenClient.requestAccessToken({ prompt: 'select_account' });
    } catch (err) {
      setAuthError(err.message || 'No se pudo iniciar el acceso con Google.');
      setIsLoadingAuth(false);
    }
  }

  return (
    <div className="flex min-h-screen items-center justify-center bg-[#f3f4f6] px-4 py-10">
      <div className="w-full max-w-[440px] rounded-xl border border-neutral-200 bg-white px-8 py-10 text-center shadow-[0_2px_10px_rgba(0,0,0,0.04)]">
        <h1 className="text-[22px] font-bold tracking-tight text-neutral-900">
          Apartados contables
        </h1>
        <p className="mt-1.5 text-xs text-neutral-500">
          Entre con su cuenta de Google.
        </p>

        <div className="mx-auto mt-8 grid max-w-[270px] grid-cols-2 items-center justify-items-center gap-x-8 gap-y-6">
          {COMPANIES.map((company) => (
            <div key={company.id} className="flex h-10 items-center justify-center">
              <CompanyMark
                company={company}
                failedLogos={failedLogos}
                onLogoError={onLogoError}
              />
            </div>
          ))}
        </div>

        <button
          type="button"
          onClick={handleGoogleLoginClick}
          disabled={isLoadingAuth}
          className="mt-8 flex w-full items-center justify-center gap-2.5 rounded-md bg-black px-4 py-2.5 text-xs font-semibold text-white transition hover:bg-neutral-800 active:scale-[0.99] disabled:cursor-not-allowed disabled:opacity-60"
        >
          <svg className="h-4 w-4 shrink-0" viewBox="0 0 24 24" aria-hidden="true">
            <path
              fill="#EA4335"
              d="M12 5c1.6 0 3 .6 4.1 1.7l3.1-3.1C17.3 1.8 14.8 1 12 1 7.4 1 3.5 3.6 1.6 7.4l3.6 2.8C6.1 7.2 8.8 5 12 5z"
            />
            <path
              fill="#4285F4"
              d="M23.5 12.3c0-.8-.1-1.6-.2-2.3H12v4.5h6.5c-.3 1.5-1.1 2.7-2.4 3.6l3.7 2.9c2.2-2 3.7-5 3.7-9.1z"
            />
            <path
              fill="#FBBC05"
              d="M5.2 14.8c-.2-.7-.4-1.5-.4-2.3s.2-1.6.4-2.3L1.6 7.4C.6 9.4 0 11.6 0 14s.6 4.6 1.6 6.6l3.6-2.8z"
            />
            <path
              fill="#34A853"
              d="M12 24c3.2 0 6-1.1 8-3l-3.7-2.9c-1.1.7-2.5 1.2-4.3 1.2-3.2 0-5.9-2.2-6.8-5.1l-3.6 2.8C3.5 20.4 7.4 24 12 24z"
            />
          </svg>
          <span>{isLoadingAuth ? 'Conectando con Google...' : 'Entrar con Google'}</span>
        </button>

        {authError && (
          <div className="mt-4 space-y-2 rounded-lg border border-neutral-200 bg-neutral-50 p-3 text-left text-[11px] text-neutral-900">
            <p className="font-medium">{authError}</p>
            {!GOOGLE_CLIENT_ID && (
              <button
                type="button"
                onClick={onContinueWithoutClientId}
                className="font-semibold underline hover:text-neutral-950"
              >
                Continuar en modo local sin Client ID
              </button>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

function ChooseHouseScreen({
  user,
  onSelectCompany,
  onSignOut,
  failedLogos,
  onLogoError,
}) {
  const displayEmail = user?.email || 'usuario@google.com';

  return (
    <div className="flex min-h-screen bg-[#f5f6f8] text-neutral-900">
      {/* Barra lateral izquierda */}
      <aside className="flex w-56 shrink-0 flex-col justify-between border-r border-neutral-200 bg-white px-5 py-6">
        <div>
          <div className="flex items-center justify-between gap-2">
            <span className="text-sm font-bold tracking-tight text-neutral-900">
              Apartados contables
            </span>
            <button
              type="button"
              onClick={onSignOut}
              title="Cerrar sesión"
              className="flex h-6 w-6 items-center justify-center rounded border border-neutral-200 text-xs text-neutral-500 transition hover:bg-neutral-50 hover:text-neutral-800"
            >
              &lsaquo;
            </button>
          </div>
        </div>

        <div className="space-y-1.5 border-t border-neutral-100 pt-4 text-xs">
          {user?.name && (
            <p className="truncate font-medium text-neutral-700" title={user.name}>
              {user.name}
            </p>
          )}
          <p className="truncate text-neutral-500" title={displayEmail}>
            {displayEmail}
          </p>
          <button
            type="button"
            onClick={onSignOut}
            className="font-semibold text-neutral-900 hover:underline"
          >
            Salir
          </button>
        </div>
      </aside>

      {/* Panel principal */}
      <div className="flex flex-1 flex-col">
        <header className="flex h-14 items-center justify-between border-b border-neutral-200 bg-white px-6">
          <span className="text-sm font-semibold text-neutral-800">Elegir casa</span>
          <span
            title="Seleccione la empresa contable con la que desea trabajar"
            className="flex h-6 w-6 items-center justify-center rounded-full border border-neutral-200 text-xs text-neutral-500"
          >
            ?
          </span>
        </header>

        <main className="flex flex-1 flex-col items-center justify-center px-6 py-10">
          <div className="w-full max-w-4xl text-center">
            <h1 className="text-2xl font-bold tracking-tight text-neutral-900 sm:text-[26px]">
              ¿Con qué casa va a trabajar?
            </h1>
            <p className="mt-1.5 text-xs text-neutral-500">
              Puede cambiarla luego en el selector «Casa» de arriba.
            </p>

            <div className="mt-8 grid gap-4 sm:grid-cols-2 lg:grid-cols-4">
              {COMPANIES.map((company) => (
                <button
                  key={company.id}
                  type="button"
                  onClick={() => onSelectCompany(company.id)}
                  className="group flex h-40 flex-col items-center justify-center rounded-xl border border-neutral-200 bg-white px-4 py-6 shadow-[0_1px_4px_rgba(0,0,0,0.03)] transition hover:-translate-y-0.5 hover:border-neutral-300 hover:shadow-md"
                >
                  <div className="flex h-11 items-center justify-center">
                    <CompanyMark
                      company={company}
                      failedLogos={failedLogos}
                      onLogoError={onLogoError}
                    />
                  </div>
                  <span className="mt-3 text-xs font-medium text-neutral-500 group-hover:text-neutral-700">
                    Contabilidad
                  </span>
                </button>
              ))}
            </div>

            <div className="mt-6 flex justify-center">
              <button
                type="button"
                onClick={() => onSelectCompany(CONSOLIDATED_COMPANY.id)}
                className="rounded-lg border border-neutral-200 bg-white px-5 py-2.5 text-xs font-semibold text-neutral-800 shadow-[0_1px_3px_rgba(0,0,0,0.03)] transition hover:border-neutral-300 hover:bg-neutral-50"
              >
                Ver todas las casas juntas (consolidado)
              </button>
            </div>
          </div>
        </main>
      </div>
    </div>
  );
}

function buildRanges(rows) {
  const eligible = rows.filter(r => r['Estado Global'] === 'Conciliado').map(r => {
    const m = /^(CC)(\d+)$/.exec(r.Asiento); return m && Number.isSafeInteger(Number(m[2])) ? {id:r.Asiento, prefix:m[1], width:m[2].length, n:Number(m[2])} : null;
  }).filter(Boolean).sort((a,b)=>a.prefix.localeCompare(b.prefix)||a.width-b.width||a.n-b.n);
  const ranges=[]; let prev;
  for(const x of eligible) { const last=ranges[ranges.length-1]; if(prev && prev.prefix===x.prefix && prev.width===x.width && x.n===prev.n+1) {last.Hasta=x.id;last.Cantidad++;} else ranges.push({Desde:x.id,Hasta:x.id,Cantidad:1}); prev=x; }
  return ranges;
}
function WorkQueue({analysis,tab,company}) {
  const [query,setQuery]=useState(''); const [page,setPage]=useState(0); const [message,setMessage]=useState('');
  useEffect(()=>{setPage(0);setQuery('');setMessage('');},[tab,analysis]);
  const ranges=useMemo(()=>buildRanges(analysis.correlativo),[analysis]);
  const details=useMemo(()=>{const m=new Map();for(const l of analysis.detailLines){if(!m.has(l.Asiento))m.set(l.Asiento,[]);m.get(l.Asiento).push(l);}return m;},[analysis]);
  const rows=analysis.correlativo.filter(r=>(tab==='Por revisar'?r._hasIncidencia:r['Estado Global']==='Conciliado') && JSON.stringify(r).toLowerCase().includes(query.toLowerCase()));
  async function copy(text){try{await navigator.clipboard.writeText(text);setMessage('Copiado. Confirme la operación en SFL.');}catch{setMessage('No se pudo copiar; seleccione el texto manualmente.');}}
  if(tab==='Mayorizar SFL') return <div className="space-y-4"><h2 className="text-xl font-bold">Rangos consecutivos para SFL</h2><p>Propuesta de prueba: excluye incidencias, reversos y códigos no CC. Verifique el paquete y los rangos antes de mayorizar.</p>{company==='consolidado'?<p>Seleccione una empresa individual para generar rangos.</p>:<><p>{ranges.length} rangos · {ranges.reduce((a,r)=>a+r.Cantidad,0)} asientos</p><button className="bg-black text-white rounded px-4 py-2" onClick={()=>copy(ranges.map(r=>`${r.Desde}\t${r.Hasta}`).join('\n'))}>Copiar todos los rangos</button><table className="w-full text-left"><thead><tr><th>Desde</th><th>Hasta</th><th>Cantidad</th><th>Acción</th></tr></thead><tbody>{ranges.map(r=><tr key={r.Desde} className="border-t"><td>{r.Desde}</td><td>{r.Hasta}</td><td>{r.Cantidad}</td><td><button className="underline p-2" onClick={()=>copy(`${r.Desde}\t${r.Hasta}`)}>Copiar</button></td></tr>)}</tbody></table></>}<p role="status">{message}</p></div>;
  return <div className="space-y-3"><h2 className="text-xl font-bold">{tab} · {rows.length} asientos</h2><input className="border rounded p-2 w-full" placeholder="Buscar asiento, fuente o grupo" value={query} onChange={e=>{setQuery(e.target.value);setPage(0);}}/>{rows.slice(page*30,page*30+30).map(r=>{const lines=details.get(r.Asiento)||[];const reasons=[...new Set(lines.map(l=>l.Estado).filter(x=>x.startsWith('Incidencia')))];return <details key={r.Asiento} className="border rounded p-3"><summary className="cursor-pointer font-semibold">{r.Asiento} · {r.Grupo} · USD {formatMoney(r['Total Asiento ($)'])} · {r.Fecha}</summary>{reasons.map(reason=><p key={reason} className="mt-2">{reason}</p>)}{reasons.length>0&&<p className="font-medium">Acción: verificar documento y contrapartidas en SFL; corregir si procede y volver a cargar el paquete.</p>}<div className="overflow-auto"><table className="w-full text-xs mt-3"><thead><tr>{['Cuenta Contable','Referencia','Fuente','NIT','Usuario','Débito Dolar','Crédito Dolar','Débito VES','Crédito VES'].map(k=><th key={k} className="text-left p-2">{k}</th>)}</tr></thead><tbody>{lines.map((l,i)=><tr key={i} className="border-t">{['Cuenta Contable','Referencia','Fuente','NIT','Usuario','Débito Dolar','Crédito Dolar','Débito VES','Crédito VES'].map(k=><td key={k} className="p-2">{l[k]}</td>)}</tr>)}</tbody></table></div></details>})}<div className="flex gap-4"><button disabled={!page} onClick={()=>setPage(p=>p-1)}>Anterior</button><span>Página {page+1} de {Math.max(1,Math.ceil(rows.length/30))}</span><button disabled={(page+1)*30>=rows.length} onClick={()=>setPage(p=>p+1)}>Siguiente</button></div></div>;
}

export default function App() {
  const [user, setUser] = useState(() => {
    try {
      const raw = sessionStorage.getItem('paquete_cc_google_user');
      return raw ? JSON.parse(raw) : null;
    } catch (_) {
      return null;
    }
  });
  const [selectedCompany, setSelectedCompany] = useState(() => {
    try {
      return sessionStorage.getItem('paquete_cc_company') || '';
    } catch (_) {
      return '';
    }
  });
  const [failedLogos, setFailedLogos] = useState({});

  const [reportTitle, setReportTitle] = useState(() => {
    try {
      const savedCompany = sessionStorage.getItem('paquete_cc_company') || '';
      return buildDefaultReportTitle(savedCompany);
    } catch (_) {
      return buildDefaultReportTitle('');
    }
  });
  const [thresholdUsd, setThresholdUsd] = useState(5);
  const [catalog, setCatalog] = useState(DEFAULT_CUENTAS);
  const [newCuentaCode, setNewCuentaCode] = useState('');
  const [newCuentaDesc, setNewCuentaDesc] = useState('');

  const [rawRows, setRawRows] = useState([]);
  const [fileName, setFileName] = useState('');
  const [activeTab, setActiveTab] = useState('Por revisar');
  const [statusMsg, setStatusMsg] = useState('');
  const [errorMsg, setErrorMsg] = useState('');
  const [isExporting, setIsExporting] = useState(false);

  const mappedRows = useMemo(() => rawRows.map((r) => mapRawRow(r, catalog)), [rawRows, catalog]);
  const analysis = useMemo(() => analyzeEntries(mappedRows, thresholdUsd), [mappedRows, thresholdUsd]);

  const activeCompanyObj = useMemo(() => {
    if (selectedCompany === CONSOLIDATED_COMPANY.id) return CONSOLIDATED_COMPANY;
    return COMPANIES.find((c) => c.id === selectedCompany) || null;
  }, [selectedCompany]);

  function handleGoogleSuccess(profile) {
    setUser(profile);
    try {
      sessionStorage.setItem('paquete_cc_google_user', JSON.stringify(profile));
    } catch (_) {}
  }

  function handleContinueWithoutClientId() {
    const localProfile = {
      email: 'usuario.local@gmail.com',
      name: 'Usuario Local',
      picture: '',
      mode: 'local',
    };
    handleGoogleSuccess(localProfile);
  }

  function handleSelectCompany(companyId, updateTitle = true) {
    if (companyId !== selectedCompany) { setRawRows([]); setFileName(''); setStatusMsg(''); }
    setSelectedCompany(companyId);
    try {
      sessionStorage.setItem('paquete_cc_company', companyId);
    } catch (_) {}
    if (updateTitle) {
      setReportTitle(buildDefaultReportTitle(companyId));
    }
  }

  function handleOpenCompanyPicker() {
    setRawRows([]); setFileName('');
    setSelectedCompany('');
    try {
      sessionStorage.removeItem('paquete_cc_company');
    } catch (_) {}
  }

  function handleSignOut() {
    const currentEmail = user?.email;
    if (currentEmail && window.google?.accounts?.oauth2?.revoke) {
      try {
        window.google.accounts.oauth2.revoke(currentEmail, () => {});
      } catch (_) {}
    }
    setUser(null);
    setRawRows([]); setFileName('');
    setSelectedCompany('');
    try {
      sessionStorage.removeItem('paquete_cc_google_user');
      sessionStorage.removeItem('paquete_cc_company');
    } catch (_) {}
  }

  function handleLogoError(id) {
    setFailedLogos((prev) => ({ ...prev, [id]: true }));
  }

  async function handleFileUpload(file) {
    if (!file) return;
    setRawRows([]); setFileName('');
    setErrorMsg('');
    setStatusMsg('Leyendo archivo de Softland ERP...');
    try {
      const XLSX = await loadSheetJsFromCdn();
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array', cellDates: true });
      const candidates = wb.SheetNames.filter(name => { const h = (XLSX.utils.sheet_to_json(wb.Sheets[name], {header:1, defval:''})[0] || []).map(normalizeHeader); return ESSENTIAL_COLUMNS.every(c => h.includes(normalizeHeader(c))); });
      if (candidates.length !== 1) throw new Error('Se requiere una única hoja de movimientos SFL con las diez columnas originales. No cargue reportes agrupados.');
      const firstSheetName = candidates[0];
      const ws = wb.Sheets[firstSheetName];
      const jsonRows = XLSX.utils.sheet_to_json(ws, { defval: '' });

      if (!jsonRows.length) {
        throw new Error('La primera hoja del archivo está vacía.');
      }

      jsonRows.forEach(r => mapRawRow(r, catalog));
      setRawRows(jsonRows);
      setFileName(file.name);
      setActiveTab('Por revisar');
      setStatusMsg(`Cargados ${jsonRows.length} registros desde "${file.name}" (${firstSheetName}).`);
   fetch('/api/historial', {
  method: 'POST',
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify({
    house_id: selectedCompany,
    archivo_nombre: file.name,
    titulo_reporte: reportTitle || null,
    asientos_total: 0,
    lineas_total: jsonRows.length,
    conciliados: 0,
    incidencias: 0,
    total_usd: 0,
    total_ves: 0,
    usuario_email: user?.email || null,
  }),
}).catch(() => {});
    }
      catch (err) {
      setErrorMsg(err.message || 'Error al procesar el archivo.');
      setStatusMsg('');
    }
  }

  function handleAddCuenta(e) {
    e.preventDefault();
    const code = newCuentaCode.trim();
    const desc = newCuentaDesc.trim();
    if (!code || !desc) return;
    setCatalog((prev) => ({ ...prev, [code]: desc }));
    setNewCuentaCode('');
    setNewCuentaDesc('');
    setStatusMsg(`Cuenta "${code}" guardada en el catálogo.`);
  }

  async function handleImportCatalogExcel(e) {
    const file = e.target.files?.[0];
    if (!file) return;

    setErrorMsg('');
    setStatusMsg(`Importando catálogo desde "${file.name}"...`);

    try {
      const XLSX = await loadSheetJsFromCdn();
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const candidates = wb.SheetNames.filter(name => { const h = (XLSX.utils.sheet_to_json(wb.Sheets[name], {header:1, defval:''})[0] || []).map(normalizeHeader); return ESSENTIAL_COLUMNS.every(c => h.includes(normalizeHeader(c))); });
      if (candidates.length !== 1) throw new Error('Se requiere una única hoja de movimientos SFL con las diez columnas originales. No cargue reportes agrupados.');
      const firstSheetName = candidates[0];
      const ws = wb.Sheets[firstSheetName];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });

      if (!rows.length) {
        throw new Error('La primera hoja del archivo de cuentas está vacía.');
      }

      const sampleKeys = Object.keys(rows[0]);
      const pickKey = (...aliases) => {
        const normAliases = aliases.map((a) => normalizeHeader(a));
        return sampleKeys.find((k) => normAliases.includes(normalizeHeader(k)));
      };

      const codeKey =
        pickKey(
          'Cuenta Contable',
          'Cuenta',
          'Codigo',
          'Código',
          'CodCuenta',
          'CodigoCuenta',
          'NroCuenta',
          'Account'
        ) || sampleKeys[0];

      const descKey =
        pickKey(
          'Descripción de Cuenta',
          'Descripcion de Cuenta',
          'Descripcion',
          'Descripción',
          'Nombre',
          'NombreCuenta',
          'Detalle'
        ) || sampleKeys[1];

      if (!codeKey || !descKey || codeKey === descKey) {
        throw new Error(
          'No se pudieron identificar las columnas de Cuenta y Descripción en el archivo.'
        );
      }

      const nextCatalog = { ...catalog };
      let importedCount = 0;

      rows.forEach((row) => {
        const code = String(row[codeKey] ?? '').trim();
        const desc = String(row[descKey] ?? '').trim();
        if (code && desc) {
          nextCatalog[code] = desc;
          importedCount += 1;
        }
      });

      if (!importedCount) {
        throw new Error('No se encontraron filas válidas con código y descripción de cuenta.');
      }

      setCatalog(nextCatalog);
      setStatusMsg(
        `Catálogo actualizado: ${importedCount} cuentas cargadas desde "${file.name}".`
      );
    } catch (err) {
      setErrorMsg(err.message || 'Error al importar el catálogo de cuentas.');
      setStatusMsg('');
    } finally {
      e.target.value = '';
    }
  }

  async function handleExportExcel() {
    if (!analysis.correlativo.length) return;
    setIsExporting(true);
    setErrorMsg('');
    try {
      const XLSX = await loadSheetJsFromCdn();
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(selectedCompany === 'consolidado' ? [] : buildRanges(analysis.correlativo)), 'Rangos SFL');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(analysis.detailLines.filter(l => l.Estado.startsWith('Incidencia'))), 'Por revisar');

      // 1. Hoja Directorio
      const dirAoa = [
        [reportTitle],
        [],
        ['Nombre de la Hoja', 'Descripción del Contenido', 'Observaciones'],
        ...analysis.directory.map((d) => [
          d['Nombre de la Hoja'],
          d['Descripción del Contenido'],
          d.Observaciones,
        ]),
      ];
      const wsDir = XLSX.utils.aoa_to_sheet(dirAoa);
      wsDir['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 2 } }];
      wsDir['!cols'] = [{ wch: 18 }, { wch: 44 }, { wch: 24 }];
      XLSX.utils.book_append_sheet(wb, wsDir, 'Directorio');

      // 2. Hoja Listado Correlativo
      const lcAoa = [
        [reportTitle],
        [],
        [
          'Asiento',
          'Estado Global',
          'Grupo',
          'Fecha',
          'Fuente',
          'Total Asiento ($)',
          'Total Asiento (Bs)',
        ],
        ...analysis.correlativo.map((c) => [
          c.Asiento,
          c['Estado Global'],
          c.Grupo,
          c.Fecha,
          c.Fuente,
          c['Total Asiento ($)'],
          c['Total Asiento (Bs)'],
        ]),
      ];
      const wsLc = XLSX.utils.aoa_to_sheet(lcAoa);
      wsLc['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 6 } }];
      wsLc['!cols'] = [
        { wch: 16 },
        { wch: 24 },
        { wch: 14 },
        { wch: 14 },
        { wch: 26 },
        { wch: 18 },
        { wch: 20 },
      ];
      XLSX.utils.book_append_sheet(wb, wsLc, 'Listado Correlativo');

      // 3. Hojas por Grupo con subgrupos y fórmulas =SUM(...)
      ORDERED_GROUPS.forEach((grp) => {
        const lines = analysis.detailLines.filter((l) => l.Grupo === grp);
        if (!lines.length) return;

        const blocks = buildSubgroupBlocks(lines);
        const aoa = [[reportTitle], [], [GROUP_META[grp].title], []];
        const merges = [
          { s: { r: 0, c: 0 }, e: { r: 0, c: 10 } },
          { s: { r: 2, c: 0 }, e: { r: 2, c: 10 } },
        ];

        const headers = [
          'Asiento',
          'Fecha',
          'Fuente',
          'Cuenta Contable',
          'Descripción de Cuenta',
          'Referencia',
          'Débito Dolar',
          'Crédito Dolar',
          'Débito VES',
          'Crédito VES',
          'Estado',
        ];

        blocks.forEach((blk) => {
          const subTitleRowIdx = aoa.length;
          aoa.push([blk.subgrupo]);
          merges.push({ s: { r: subTitleRowIdx, c: 0 }, e: { r: subTitleRowIdx, c: 10 } });

          aoa.push(headers);
          const startDataRow = aoa.length + 1;

          blk.items.forEach((item) => {
            aoa.push([
              item.Asiento,
              item.Fecha,
              item.Fuente,
              item['Cuenta Contable'],
              item['Descripción de Cuenta'],
              item.Referencia,
              item['Débito Dolar'],
              item['Crédito Dolar'],
              item['Débito VES'],
              item['Crédito VES'],
              item.Estado,
            ]);
          });

          const endDataRow = aoa.length;
          const shortLabel = blk.subgrupo.includes(' - ')
            ? blk.subgrupo.split(' - ').slice(1).join(' - ')
            : GROUP_META[grp].description;

          const totalRow = new Array(11).fill('');
          totalRow[5] = `TOTALES ${shortLabel}`;
          totalRow[6] = { f: `SUM(G${startDataRow}:G${endDataRow})` };
          totalRow[7] = { f: `SUM(H${startDataRow}:H${endDataRow})` };
          totalRow[8] = { f: `SUM(I${startDataRow}:I${endDataRow})` };
          totalRow[9] = { f: `SUM(J${startDataRow}:J${endDataRow})` };
          aoa.push(totalRow);
          aoa.push([]);
        });

        const wsGrp = XLSX.utils.aoa_to_sheet(aoa);
        wsGrp['!merges'] = merges;
        wsGrp['!cols'] = [
          { wch: 15 },
          { wch: 13 },
          { wch: 25 },
          { wch: 18 },
          { wch: 36 },
          { wch: 42 },
          { wch: 15 },
          { wch: 15 },
          { wch: 17 },
          { wch: 17 },
          { wch: 48 },
        ];
        XLSX.utils.book_append_sheet(wb, wsGrp, grp);
      });

      const outName = fileName
        ? `Reporte_Analisis_${fileName.replace(/\.(xlsx|xls|csv)$/i, '')}.xlsx`
        : 'Reporte_Analisis_Paquete_CC.xlsx';
      XLSX.writeFile(wb, outName);
      setStatusMsg(`Exportado "${outName}" con éxito.`);
    } catch (err) {
      setErrorMsg(err.message || 'No se pudo generar el archivo Excel.');
    } finally {
      setIsExporting(false);
    }
  }

  const activeGroupLines = useMemo(
    () => analysis.detailLines.filter((l) => l.Grupo === activeTab),
    [analysis.detailLines, activeTab]
  );
  const activeGroupBlocks = useMemo(() => buildSubgroupBlocks(activeGroupLines), [activeGroupLines]);

  if (!user) {
    return (
      <WelcomeScreen
        onGoogleSuccess={handleGoogleSuccess}
        onContinueWithoutClientId={handleContinueWithoutClientId}
        failedLogos={failedLogos}
        onLogoError={handleLogoError}
      />
    );
  }

  if (!selectedCompany) {
    return (
      <ChooseHouseScreen
        user={user}
        onSelectCompany={(id) => handleSelectCompany(id, true)}
        onSignOut={handleSignOut}
        failedLogos={failedLogos}
        onLogoError={handleLogoError}
      />
    );
  }

  return (
    <div className="min-h-screen bg-neutral-50 text-neutral-900">
      <header className="border-b border-neutral-200 bg-white">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-4 px-4 py-4">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <span className="inline-block rounded bg-neutral-50 px-2.5 py-0.5 text-xs font-semibold text-neutral-700">
                Softland ERP · Paquete CC
              </span>
              {activeCompanyObj && (
                <span className="inline-block rounded bg-neutral-100 px-2.5 py-0.5 text-xs font-semibold text-neutral-700">
                  Casa: {activeCompanyObj.name}
                </span>
              )}
              {user?.email && (
                <span className="inline-block rounded bg-neutral-100 px-2.5 py-0.5 text-xs text-neutral-600">
                  {user.email}
                </span>
              )}
            </div>
            <img src="/logos/prisma.png" alt="PRISMA" className="h-10 object-contain"/><h1 className="mt-1 text-xl font-bold text-neutral-900">
              PRISMA | Conciliación CC V2
            </h1>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <label className="flex items-center gap-1.5 rounded-lg border border-neutral-300 bg-white px-2.5 py-1.5 text-xs font-semibold text-neutral-700">
              <span className="text-neutral-500">Casa:</span>
              <select
                value={selectedCompany}
                onChange={(e) => handleSelectCompany(e.target.value, true)}
                className="bg-transparent font-semibold text-neutral-900 focus:outline-none"
              >
                {COMPANIES.map((c) => (
                  <option key={c.id} value={c.id}>
                    {c.name}
                  </option>
                ))}
                <option value={CONSOLIDATED_COMPANY.id}>{CONSOLIDATED_COMPANY.name}</option>
              </select>
            </label>

            <button
              type="button"
              onClick={handleOpenCompanyPicker}
              className="rounded-lg border border-neutral-300 bg-white px-3 py-2 text-xs font-semibold text-neutral-700 transition hover:bg-neutral-50"
            >
              Elegir casa
            </button>

            <button
              type="button"
              onClick={handleExportExcel}
              disabled={!analysis.correlativo.length || isExporting}
              className="rounded-lg bg-neutral-600 px-4 py-2 text-sm font-semibold text-white shadow-sm transition hover:bg-neutral-700 disabled:cursor-not-allowed disabled:bg-neutral-300"
            >
              {isExporting ? 'Generando Excel...' : 'Descargar Reporte (.xlsx)'}
            </button>
          </div>
        </div>
      </header>

      <main className="mx-auto max-w-7xl space-y-6 px-4 py-6">
        {/* Carga y parámetros */}
        <section className="grid gap-4 rounded-xl border border-neutral-200 bg-white p-5 shadow-sm lg:grid-cols-3">
          <div
            onDragOver={(e) => e.preventDefault()}
            onDrop={(e) => {
              e.preventDefault();
              const f = e.dataTransfer.files?.[0];
              if (f) handleFileUpload(f);
            }}
            className="flex flex-col items-center justify-center rounded-lg border-2 border-dashed border-neutral-300 bg-neutral-50 p-5 text-center transition hover:border-neutral-400"
          >
            <p className="text-sm font-semibold text-neutral-800">
              Arrastra aquí el diario de Softland (.xlsx, .xls, .csv)
            </p>
            <p className="mt-1 text-xs text-neutral-500">
              Columnas esenciales: {ESSENTIAL_COLUMNS.join(' · ')}
            </p>
            <label className="mt-3 cursor-pointer rounded-md bg-neutral-600 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-neutral-700">
              Seleccionar archivo
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={(e) => handleFileUpload(e.target.files?.[0])}
              />
            </label>
            {fileName && (
              <p className="mt-2 text-xs font-medium text-neutral-700">Archivo: {fileName}</p>
            )}
          </div>

          <div className="space-y-3 lg:col-span-2">
            <div>
              <label className="block text-xs font-semibold uppercase tracking-wider text-neutral-500">
                Título del Encabezado del Reporte
              </label>
              <input
                type="text"
                value={reportTitle}
                onChange={(e) => setReportTitle(e.target.value)}
                className="mt-1 w-full rounded-lg border border-neutral-300 px-3 py-2 text-sm focus:border-neutral-500 focus:outline-none"
              />
            </div>

            <div className="grid gap-3 sm:grid-cols-2">
              <div>
                <label className="block text-xs font-semibold uppercase tracking-wider text-neutral-500">
                  Umbral Limpieza Devoluciones / Ajustes (USD)
                </label>
                <input
                  type="number"
                  step="0.5"
                  min="0"
                  value={thresholdUsd}
                  onChange={(e) => setThresholdUsd(parseFloat(e.target.value) || 0)}
                  className="mt-1 w-full rounded-lg border border-neutral-300 px-3 py-2 text-sm focus:border-neutral-500 focus:outline-none"
                />
              </div>

              <form onSubmit={handleAddCuenta} className="space-y-1.5">
                <span className="block text-xs font-semibold uppercase tracking-wider text-neutral-500">
                  Agregar / Actualizar Cuenta al Catálogo
                </span>
                <div className="flex gap-2">
                  <input
                    type="text"
                    placeholder="Cuenta (ej. 1.1.3.01.1.001)"
                    value={newCuentaCode}
                    onChange={(e) => setNewCuentaCode(e.target.value)}
                    className="w-40 rounded-lg border border-neutral-300 px-2.5 py-1.5 text-xs"
                  />
                  <input
                    type="text"
                    placeholder="Descripción de cuenta"
                    value={newCuentaDesc}
                    onChange={(e) => setNewCuentaDesc(e.target.value)}
                    className="flex-1 rounded-lg border border-neutral-300 px-2.5 py-1.5 text-xs"
                  />
                  <button
                    type="submit"
                    className="rounded-lg bg-neutral-800 px-3 py-1.5 text-xs font-semibold text-white hover:bg-neutral-900"
                  >
                    Guardar
                  </button>
                </div>
                <div className="flex items-center justify-between pt-1">
                  <span className="text-[11px] text-neutral-400">
                    Cuentas en catálogo: {Object.keys(catalog).length}
                  </span>
                  <label className="cursor-pointer rounded-md border border-neutral-300 bg-neutral-50 px-2.5 py-1 text-xs font-semibold text-neutral-700 transition hover:bg-neutral-100">
                    Cargar catálogo (.xlsx / .csv)
                    <input
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      className="hidden"
                      onChange={handleImportCatalogExcel}
                    />
                  </label>
                </div>
              </form>
            </div>

            {statusMsg && <p className="text-xs font-medium text-neutral-700">{statusMsg}</p>}
            {errorMsg && <p className="text-xs font-semibold text-neutral-600">{errorMsg}</p>}
          </div>
        </section>

        {/* Tarjetas resumen */}
        <section className="grid gap-4 sm:grid-cols-2 lg:grid-cols-5">
          <div className="rounded-xl border border-neutral-200 bg-white p-4 shadow-sm">
            <p className="text-xs font-medium text-neutral-500">Asientos Analizados</p>
            <p className="mt-1 text-2xl font-bold text-neutral-900">{analysis.summary.totalAsientos}</p>
            <p className="mt-0.5 text-xs text-neutral-400">{analysis.summary.totalLineas} líneas</p>
          </div>
          <div className="rounded-xl border border-neutral-200 bg-white p-4 shadow-sm">
            <p className="text-xs font-medium text-neutral-500">Conciliados</p>
            <p className="mt-1 text-2xl font-bold text-neutral-600">{analysis.summary.conciliados}</p>
            <p className="mt-0.5 text-xs text-neutral-400">{analysis.summary.anulados} anulados</p>
          </div>
          <div className="rounded-xl border border-neutral-200 bg-white p-4 shadow-sm">
            <p className="text-xs font-medium text-neutral-500">Con Incidencias</p>
            <p className="mt-1 text-2xl font-bold text-neutral-600">{analysis.summary.incidencias}</p>
            <p className="mt-0.5 text-xs text-neutral-400">Requieren revisión</p>
          </div>
          <div className="rounded-xl border border-neutral-200 bg-white p-4 shadow-sm">
            <p className="text-xs font-medium text-neutral-500">Total Asientos ($)</p>
            <p className="mt-1 text-xl font-bold text-neutral-900">
              ${formatMoney(analysis.summary.totalUsd)}
            </p>
          </div>
          <div className="rounded-xl border border-neutral-200 bg-white p-4 shadow-sm">
            <p className="text-xs font-medium text-neutral-500">Total Asientos (Bs)</p>
            <p className="mt-1 text-xl font-bold text-neutral-900">
              Bs. {formatMoney(analysis.summary.totalVes)}
            </p>
          </div>
        </section>

        {/* Pestañas estilo libro de Excel */}
        <section className="rounded-xl border border-neutral-200 bg-white shadow-sm">
          <div className="flex flex-wrap gap-1 border-b border-neutral-200 bg-neutral-50 p-2">
            {['Por revisar', 'Mayorizar SFL', 'Conciliados', 'Directorio', 'Listado Correlativo', ...ORDERED_GROUPS].map((tab) => {
              const isActive = activeTab === tab;
              const dirItem = analysis.directory.find((d) => d['Nombre de la Hoja'] === tab);
              const flagInc = dirItem?.Observaciones === 'Incidencia Encontrada';
              return (
                <button
                  key={tab}
                  type="button"
                  onClick={() => setActiveTab(tab)}
                  className={`flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold transition ${
                    isActive
                      ? 'bg-black text-white shadow-sm'
                      : 'bg-white text-neutral-700 hover:bg-neutral-100'
                  }`}
                >
                  <span>{tab}</span>
                  {flagInc && (
                    <span
                      className={`h-2 w-2 rounded-full ${
                        isActive ? 'bg-neutral-200' : 'bg-neutral-500'
                      }`}
                      title="Incidencia Encontrada"
                    />
                  )}
                </button>
              );
            })}
          </div>

          <div className="p-5">
            {!analysis.correlativo.length ? (
              <div className="py-12 text-center text-sm text-neutral-500">
                Carga un archivo exportado de Softland ERP (.xlsx, .xls o .csv) para visualizar el{' '}
                <strong>Directorio</strong>, el <strong>Listado Correlativo</strong> y cada{' '}
                <strong>Grupo</strong>.
              </div>
            ) : ['Por revisar','Mayorizar SFL','Conciliados'].includes(activeTab) ? (
              <WorkQueue analysis={analysis} tab={activeTab} company={selectedCompany}/>
            ) : activeTab === 'Directorio' ? (
              <div className="overflow-x-auto">
                <h2 className="mb-3 text-base font-bold text-neutral-800">{reportTitle}</h2>
                <table className="w-full border-collapse text-left text-sm">
                  <thead>
                    <tr className="bg-neutral-800 text-white">
                      <th className="border border-neutral-700 px-3 py-2">Nombre de la Hoja</th>
                      <th className="border border-neutral-700 px-3 py-2">Descripción del Contenido</th>
                      <th className="border border-neutral-700 px-3 py-2">Observaciones</th>
                      <th className="border border-neutral-700 px-3 py-2 text-right">Asientos</th>
                      <th className="border border-neutral-700 px-3 py-2 text-right">Total ($)</th>
                      <th className="border border-neutral-700 px-3 py-2 text-right">Total (Bs)</th>
                    </tr>
                  </thead>
                  <tbody>
                    {analysis.directory.map((row) => {
                      const hasInc = row.Observaciones === 'Incidencia Encontrada';
                      return (
                        <tr key={row['Nombre de la Hoja']} className="hover:bg-neutral-50">
                          <td className="border border-neutral-200 px-3 py-2 font-semibold text-neutral-700">
                            <button
                              type="button"
                              onClick={() => setActiveTab(row['Nombre de la Hoja'])}
                              className="hover:underline"
                            >
                              {row['Nombre de la Hoja']}
                            </button>
                          </td>
                          <td className="border border-neutral-200 px-3 py-2">
                            {row['Descripción del Contenido']}
                          </td>
                          <td className="border border-neutral-200 px-3 py-2">
                            <span
                              className={`inline-block rounded-full px-2.5 py-0.5 text-xs font-semibold ${
                                hasInc
                                  ? 'bg-neutral-100 text-neutral-800'
                                  : 'bg-neutral-100 text-neutral-800'
                              }`}
                            >
                              {row.Observaciones}
                            </span>
                          </td>
                          <td className="border border-neutral-200 px-3 py-2 text-right">
                            {row._asientos}
                          </td>
                          <td className="border border-neutral-200 px-3 py-2 text-right font-mono">
                            {formatMoney(row._totalUsd)}
                          </td>
                          <td className="border border-neutral-200 px-3 py-2 text-right font-mono">
                            {formatMoney(row._totalVes)}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            ) : activeTab === 'Listado Correlativo' ? (
              <div className="overflow-x-auto">
                <h2 className="mb-3 text-base font-bold text-neutral-800">
                  Listado Correlativo ({analysis.correlativo.length} asientos)
                </h2>
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="bg-neutral-800 text-white">
                      <th className="border border-neutral-700 px-2.5 py-2">Asiento</th>
                      <th className="border border-neutral-700 px-2.5 py-2">Estado Global</th>
                      <th className="border border-neutral-700 px-2.5 py-2">Grupo</th>
                      <th className="border border-neutral-700 px-2.5 py-2">Fecha</th>
                      <th className="border border-neutral-700 px-2.5 py-2">Fuente</th>
                      <th className="border border-neutral-700 px-2.5 py-2 text-right">
                        Total Asiento ($)
                      </th>
                      <th className="border border-neutral-700 px-2.5 py-2 text-right">
                        Total Asiento (Bs)
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {analysis.correlativo.map((row) => {
                      const isInc = row._hasIncidencia;
                      return (
                        <tr
                          key={row.Asiento}
                          className={isInc ? 'bg-neutral-50/60 hover:bg-neutral-50' : 'hover:bg-neutral-50'}
                        >
                          <td className="border border-neutral-200 px-2.5 py-1.5 font-mono font-semibold">
                            {row.Asiento}
                          </td>
                          <td className="border border-neutral-200 px-2.5 py-1.5">
                            <span
                              className={`rounded px-2 py-0.5 font-semibold ${
                                isInc
                                  ? 'bg-neutral-100 text-neutral-800'
                                  : row['Estado Global'].includes('Anulado')
                                  ? 'bg-neutral-200 text-neutral-700'
                                  : 'bg-neutral-100 text-neutral-800'
                              }`}
                            >
                              {row['Estado Global']}
                            </span>
                          </td>
                          <td className="border border-neutral-200 px-2.5 py-1.5">{row.Grupo}</td>
                          <td className="border border-neutral-200 px-2.5 py-1.5">{row.Fecha}</td>
                          <td className="border border-neutral-200 px-2.5 py-1.5 font-mono">
                            {row.Fuente}
                          </td>
                          <td className="border border-neutral-200 px-2.5 py-1.5 text-right font-mono">
                            {formatMoney(row['Total Asiento ($)'])}
                          </td>
                          <td className="border border-neutral-200 px-2.5 py-1.5 text-right font-mono">
                            {formatMoney(row['Total Asiento (Bs)'])}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            ) : (
              <div className="space-y-6">
                <h2 className="text-base font-bold text-neutral-800">{GROUP_META[activeTab]?.title}</h2>
                {!activeGroupBlocks.length ? (
                  <p className="text-sm text-neutral-500">No hay asientos clasificados en {activeTab}.</p>
                ) : (
                  activeGroupBlocks.map((blk) => (
                    <div key={blk.subgrupo} className="space-y-2 overflow-x-auto">
                      <h3 className="rounded bg-neutral-100 px-3 py-1.5 text-xs font-bold text-neutral-800">
                        {blk.subgrupo}
                      </h3>
                      <table className="w-full border-collapse text-left text-xs">
                        <thead>
                          <tr className="bg-neutral-700 text-white">
                            <th className="border border-neutral-600 px-2 py-1.5">Asiento</th>
                            <th className="border border-neutral-600 px-2 py-1.5">Fecha</th>
                            <th className="border border-neutral-600 px-2 py-1.5">Fuente</th>
                            <th className="border border-neutral-600 px-2 py-1.5">Cuenta Contable</th>
                            <th className="border border-neutral-600 px-2 py-1.5">
                              Descripción de Cuenta
                            </th>
                            <th className="border border-neutral-600 px-2 py-1.5">Referencia</th>
                            <th className="border border-neutral-600 px-2 py-1.5 text-right">
                              Débito Dolar
                            </th>
                            <th className="border border-neutral-600 px-2 py-1.5 text-right">
                              Crédito Dolar
                            </th>
                            <th className="border border-neutral-600 px-2 py-1.5 text-right">
                              Débito VES
                            </th>
                            <th className="border border-neutral-600 px-2 py-1.5 text-right">
                              Crédito VES
                            </th>
                            <th className="border border-neutral-600 px-2 py-1.5">Estado</th>
                          </tr>
                        </thead>
                        <tbody>
                          {blk.items.map((item, idx) => {
                            const isInc = item.Estado.startsWith('Incidencia');
                            return (
                              <tr
                                key={`${item.Asiento}-${idx}`}
                                className={isInc ? 'bg-neutral-50' : 'hover:bg-neutral-50'}
                              >
                                <td className="border border-neutral-200 px-2 py-1 font-mono">
                                  {item.Asiento}
                                </td>
                                <td className="border border-neutral-200 px-2 py-1">{item.Fecha}</td>
                                <td className="border border-neutral-200 px-2 py-1 font-mono">
                                  {item.Fuente}
                                </td>
                                <td className="border border-neutral-200 px-2 py-1 font-mono">
                                  {item['Cuenta Contable']}
                                </td>
                                <td className="border border-neutral-200 px-2 py-1">
                                  {item['Descripción de Cuenta']}
                                </td>
                                <td className="border border-neutral-200 px-2 py-1">
                                  {item.Referencia}
                                </td>
                                <td className="border border-neutral-200 px-2 py-1 text-right font-mono">
                                  {formatMoney(item['Débito Dolar'])}
                                </td>
                                <td className="border border-neutral-200 px-2 py-1 text-right font-mono">
                                  {formatMoney(item['Crédito Dolar'])}
                                </td>
                                <td className="border border-neutral-200 px-2 py-1 text-right font-mono">
                                  {formatMoney(item['Débito VES'])}
                                </td>
                                <td className="border border-neutral-200 px-2 py-1 text-right font-mono">
                                  {formatMoney(item['Crédito VES'])}
                                </td>
                                <td
                                  className={`border border-neutral-200 px-2 py-1 font-medium ${
                                    isInc ? 'text-neutral-800' : 'text-neutral-700'
                                  }`}
                                >
                                  {item.Estado}
                                </td>
                              </tr>
                            );
                          })}
                          <tr className="bg-neutral-100 font-bold text-neutral-900">
                            <td colSpan={6} className="border border-neutral-300 px-2 py-1.5 text-right">
                              TOTALES {blk.subgrupo}
                            </td>
                            <td className="border border-neutral-300 px-2 py-1.5 text-right font-mono">
                              {formatMoney(blk.debUsd)}
                            </td>
                            <td className="border border-neutral-300 px-2 py-1.5 text-right font-mono">
                              {formatMoney(blk.credUsd)}
                            </td>
                            <td className="border border-neutral-300 px-2 py-1.5 text-right font-mono">
                              {formatMoney(blk.debVes)}
                            </td>
                            <td className="border border-neutral-300 px-2 py-1.5 text-right font-mono">
                              {formatMoney(blk.credVes)}
                            </td>
                            <td className="border border-neutral-300 px-2 py-1.5" />
                          </tr>
                        </tbody>
                      </table>
                    </div>
                  ))
                )}
              </div>
            )}
          </div>
        </section>
      </main>
    </div>
  );
}
