// Esportato separatamente per poter testare la lettura senza accesso OneDrive.
function parseReceiptText(text, fallbackYear = new Date().getFullYear()) {
  const lines=String(text||'').split(/\r?\n/).map(s=>s.trim()).filter(Boolean);
  const dates=[];
  for(const line of lines) {
    for(const match of line.matchAll(/\b([0-3]?\d)[.\/-]([01]?\d)[.\/-](\d{2}|\d{4})\b/g)) {
      let y=Number(match[3]); if(y<100)y+=2000;
      const m=Number(match[2]), d=Number(match[1]);
      const dt=new Date(Date.UTC(y,m-1,d));
      if(y>=2020&&y<=fallbackYear+1&&dt.getUTCFullYear()===y&&dt.getUTCMonth()===m-1&&dt.getUTCDate()===d)dates.push(`${y}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}`);
    }
  }
  const candidates=[];
  for (const [index,line] of lines.entries()) {
    const upper=line.toUpperCase();
    const important=/\b(TOTALE|TOTAL|IMPORTO|PAGATO|DA PAGARE)\b/.test(upper);
    if(/SUB\s*TOTAL|SUBTOTALE|IVA\b|RESTO\b|SCO[N]?TO|CONTANTI\s*RICEVUTI/.test(upper))continue;
    for(const match of line.matchAll(/(?:€\s*)?(\d{1,5}(?:[.,]\d{3})*[.,]\d{2}|\d{1,5}[.,]\d{2})(?!\d)/g)) {
      const str=match[1];const normal=str.replace(/\.(?=\d{3}(?:\D|$))/g,'').replace(',', '.');
      const amount=Number(normal);
      if(amount>0&&amount<100000)candidates.push({amount,score:(important?100:0)+index/(lines.length||1)});
    }
  }
  candidates.sort((a,b)=>b.score-a.score);
  return {date:dates[0]||'', total:candidates.length?candidates[0].amount.toFixed(2):'', confidence:candidates[0]?.score>=100?'media':'bassa'};
}
if(typeof module!=='undefined')module.exports={parseReceiptText};
