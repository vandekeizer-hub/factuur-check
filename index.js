const { app } = require('@azure/functions');

// ── Configuratie ──────────────────────────────────────────────
const DIVISION         = '957785';
const DAYS_THRESHOLD   = 7;
const RECIPIENTS       = [
  'maddy@place-add.nl',
  'paul@place-add.nl',
  'janou@place-add.nl',
  'karin@place-add.nl',
];

// ── Timer: elke werkdag om 11:00 NL tijd (= 09:00 UTC) ───────
app.timer('factuurCheck', {
  schedule: '0 0 9 * * 1-5',
  handler: async (myTimer, context) => {
    context.log('Factuur check gestart');
    try {
      const token        = await getAccessToken();
      const openOrders   = await getOpenDropshipOrders(token);
      const gefilterd    = openOrders.filter(isOuderDanDrempel);

      context.log(`Gevonden: ${gefilterd.length} order(s) ouder dan ${DAYS_THRESHOLD} dagen zonder factuur`);

      if (gefilterd.length === 0) {
        context.log('Geen orders te melden, geen email verstuurd.');
        return;
      }

      await verstuurEmail(token, gefilterd);
      context.log('Email verstuurd.');
    } catch (err) {
      context.log('FOUT:', err.message);
      throw err;
    }
  }
});

// ── Exact Online: token ophalen uit env ───────────────────────
async function getAccessToken() {
  const raw = process.env.EXACT_TOKEN;
  if (!raw) throw new Error('EXACT_TOKEN niet gevonden in environment variables');
  const parsed = JSON.parse(raw);
  const refreshToken = parsed.refresh_token;

  const body = new URLSearchParams({
    grant_type:    'refresh_token',
    refresh_token: refreshToken,
    client_id:     process.env.EXACT_CLIENT_ID,
    client_secret: process.env.EXACT_CLIENT_SECRET,
  });

  const resp = await fetch('https://start.exactonline.nl/api/oauth2/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body,
  });

  if (!resp.ok) {
    const tekst = await resp.text();
    throw new Error(`Token refresh mislukt: ${tekst}`);
  }

  const data = await resp.json();

  // Sla nieuwe token op (zelfde patroon als Verkoopkansen Mailer)
  const nieuweToken = JSON.stringify({
    access_token:  data.access_token,
    refresh_token: data.refresh_token || refreshToken,
    expires_in:    data.expires_in,
    token_type:    data.token_type,
  });
  process.env.EXACT_TOKEN = nieuweToken;

  return data.access_token;
}

// ── Exact Online: open dropship-orders zonder factuur ─────────
async function getOpenDropshipOrders(token) {
  // Stap 1: Haal inkooporders op die gekoppeld zijn aan een verkooporder
  // (SalesOrder veld is niet null = dropshipment via Exact)
  const inkoopUrl = `https://start.exactonline.nl/api/v1/${DIVISION}/purchaseorder/PurchaseOrders`
    + `?$filter=SalesOrder ne null`
    + `&$select=SalesOrder,SalesOrderNumber,OrderDate,ReceiptStatus`
    + `&$top=250`;

  const inkoopResp = await exactGet(inkoopUrl, token);
  const inkoopOrders = inkoopResp?.d?.results ?? [];

  if (inkoopOrders.length === 0) return [];

  // Stap 2: Haal de bijbehorende verkooporders op en check InvoiceStatus
  // InvoiceStatus: 10 = niet gefactureerd, 20 = deels, 30 = volledig
  const verkoopNummers = [...new Set(inkoopOrders.map(o => o.SalesOrderNumber).filter(Boolean))];

  // Verwerk in batches van 20 (OData filter limiet)
  const results = [];
  const batchSize = 20;

  for (let i = 0; i < verkoopNummers.length; i += batchSize) {
    const batch = verkoopNummers.slice(i, i + batchSize);
    const filter = batch.map(n => `OrderNumber eq ${n}`).join(' or ');

    const verkoopUrl = `https://start.exactonline.nl/api/v1/${DIVISION}/salesorder/SalesOrders`
      + `?$filter=(${filter}) and InvoiceStatus eq 10`
      + `&$select=OrderNumber,OrderDate,DeliverTo,DeliverToName,Description,YourRef,InvoiceStatus`
      + `&$top=250`;

    const verkoopResp = await exactGet(verkoopUrl, token);
    const orders = verkoopResp?.d?.results ?? [];
    results.push(...orders);
  }

  return results;
}

// ── Filter: ouder dan drempel ─────────────────────────────────
function isOuderDanDrempel(order) {
  // Exact geeft datum terug als /Date(milliseconds)/
  const ms = parseInt((order.OrderDate || '').replace(/\/Date\((\d+)\)\//, '$1'));
  if (isNaN(ms)) return false;
  const orderDatum = new Date(ms);
  const nu = new Date();
  const dagVerschil = (nu - orderDatum) / (1000 * 60 * 60 * 24);
  return dagVerschil > DAYS_THRESHOLD;
}

// ── Microsoft Graph: email versturen ─────────────────────────
async function verstuurEmail(exactToken, orders) {
  // Graph token ophalen
  const graphToken = await getGraphToken();

  const aantalOrders = orders.length;
  const vandaag = new Date().toLocaleDateString('nl-NL', { day: '2-digit', month: '2-digit', year: 'numeric' });

  // Tabel rijen bouwen
  const rijen = orders.map(o => {
    const ms = parseInt((o.OrderDate || '').replace(/\/Date\((\d+)\)\//, '$1'));
    const datum = isNaN(ms) ? '?' : new Date(ms).toLocaleDateString('nl-NL');
    const nu = new Date();
    const dagOud = isNaN(ms) ? '?' : Math.floor((nu - new Date(ms)) / (1000 * 60 * 60 * 24));

    return `
      <tr>
        <td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;">${o.OrderNumber ?? '—'}</td>
        <td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;">${o.DeliverToName ?? '—'}</td>
        <td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;">${o.YourRef ?? '—'}</td>
        <td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;">${datum}</td>
        <td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;color:#dc2626;font-weight:600;">${dagOud} dagen</td>
      </tr>`;
  }).join('');

  const html = `
  <div style="font-family:Arial,sans-serif;max-width:760px;margin:0 auto;color:#1f2937;">
    <div style="background:#1e3a5f;padding:20px 28px;border-radius:8px 8px 0 0;">
      <h2 style="color:#ffffff;margin:0;font-size:18px;">⚠️ Dropship orders zonder factuur</h2>
      <p style="color:#93c5fd;margin:4px 0 0;font-size:13px;">${vandaag} — automatisch gegenereerd</p>
    </div>
    <div style="background:#f9fafb;padding:20px 28px;border-radius:0 0 8px 8px;">
      <p style="margin:0 0 16px;font-size:14px;">
        De onderstaande <strong>${aantalOrders} verkooporder${aantalOrders !== 1 ? 's' : ''}</strong> 
        ${aantalOrders !== 1 ? 'zijn' : 'is'} gekoppeld aan een dropship inkooporder, 
        maar nog niet gefactureerd en ouder dan ${DAYS_THRESHOLD} dagen.
      </p>
      <table style="width:100%;border-collapse:collapse;background:#ffffff;border-radius:6px;overflow:hidden;font-size:13px;">
        <thead>
          <tr style="background:#e8f0fe;">
            <th style="padding:10px 12px;text-align:left;color:#1e3a5f;">Ordernr.</th>
            <th style="padding:10px 12px;text-align:left;color:#1e3a5f;">Klant</th>
            <th style="padding:10px 12px;text-align:left;color:#1e3a5f;">Uw referentie</th>
            <th style="padding:10px 12px;text-align:left;color:#1e3a5f;">Orderdatum</th>
            <th style="padding:10px 12px;text-align:left;color:#1e3a5f;">Leeftijd</th>
          </tr>
        </thead>
        <tbody>${rijen}</tbody>
      </table>
      <p style="margin:20px 0 0;font-size:12px;color:#6b7280;">
        Controleer in Exact Online of de levering bevestigd is en maak zo nodig de verkoopfactuur aan.
      </p>
    </div>
  </div>`;

  const bericht = {
    message: {
      subject: `⚠️ ${aantalOrders} dropship order${aantalOrders !== 1 ? 's' : ''} zonder factuur — ${vandaag}`,
      body: { contentType: 'HTML', content: html },
      toRecipients: RECIPIENTS.map(email => ({
        emailAddress: { address: email }
      })),
    },
    saveToSentItems: true,
  };

  const sendResp = await fetch(
    `https://graph.microsoft.com/v1.0/users/${process.env.GRAPH_SENDER_EMAIL}/sendMail`,
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${graphToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify(bericht),
    }
  );

  if (!sendResp.ok) {
    const tekst = await sendResp.text();
    throw new Error(`Email versturen mislukt: ${tekst}`);
  }
}

// ── Microsoft Graph token ─────────────────────────────────────
async function getGraphToken() {
  const body = new URLSearchParams({
    grant_type:    'client_credentials',
    client_id:     process.env.AZURE_CLIENT_ID,
    client_secret: process.env.AZURE_CLIENT_SECRET,
    scope:         'https://graph.microsoft.com/.default',
  });

  const resp = await fetch(
    `https://login.microsoftonline.com/${process.env.AZURE_TENANT_ID}/oauth2/v2.0/token`,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body,
    }
  );

  if (!resp.ok) {
    const tekst = await resp.text();
    throw new Error(`Graph token mislukt: ${tekst}`);
  }

  const data = await resp.json();
  return data.access_token;
}

// ── Helper: Exact GET met foutafhandeling ─────────────────────
async function exactGet(url, token) {
  const resp = await fetch(url, {
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: 'application/json',
    },
  });

  if (!resp.ok) {
    const tekst = await resp.text();
    throw new Error(`Exact API fout (${resp.status}): ${tekst}`);
  }

  return resp.json();
}
