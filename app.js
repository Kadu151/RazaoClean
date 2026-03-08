(() => {

const fileInput = document.getElementById("fileInput");
const selectFileBtn = document.getElementById("selectFileBtn");
const runCleanBtn = document.getElementById("runCleanBtn");
const downloadBtn = document.getElementById("downloadBtn");

const fileName = document.getElementById("fileName");
const statusText = document.getElementById("statusText");
const rawPreviewBody = document.getElementById("rawPreviewBody");
const cleanPreviewBody = document.getElementById("cleanPreviewBody");
const summary = document.getElementById("summary");

const totaisRazaoLimpo = document.getElementById("totaisRazaoLimpo");
const totalDebitoEl = document.getElementById("totalDebito");
const totalCreditoEl = document.getElementById("totalCredito");

let file = null;
let razaoLimpoFinal = [];

selectFileBtn.onclick = () => fileInput.click();

fileInput.onchange = e => {
  file = e.target.files[0];
  fileName.textContent = file ? file.name : "Nenhum arquivo selecionado";
};

downloadBtn.onclick = () => {

  if (!razaoLimpoFinal.length) {
    statusText.textContent = "Nenhum dado para exportar.";
    return;
  }

  const ws = XLSX.utils.json_to_sheet(razaoLimpoFinal);
  const wb = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(wb, ws, "Razao Limpo");

  XLSX.writeFile(wb, "razao_limpo.xlsx");

};

function setCardPendente(id) {
  const el = document.getElementById(id);
  if (!el) return;
  el.innerHTML = `
    <span class="h-3 w-3 rounded-full bg-amber-400 animate-pulse"></span>
    <span class="text-xl font-bold text-amber-300">Pendente</span>
  `;
}

function setCardProcessando(id) {
  const el = document.getElementById(id);
  if (!el) return;
  el.innerHTML = `
    <span class="h-4 w-4 rounded-full border-2 border-cyan-400 border-t-transparent animate-spin"></span>
    <span class="text-xl font-bold text-cyan-300">Processando</span>
  `;
}

function setCardConcluido(id) {
  const el = document.getElementById(id);
  if (!el) return;
  el.innerHTML = `
    <span class="flex h-6 w-6 items-center justify-center rounded-full bg-emerald-500/20 text-emerald-400">✓</span>
    <span class="text-xl font-bold text-emerald-400">Concluído</span>
  `;
}

function setCardErro(id) {
  const el = document.getElementById(id);
  if (!el) return;
  el.innerHTML = `
    <span class="flex h-6 w-6 items-center justify-center rounded-full bg-red-500/20 text-red-400">✕</span>
    <span class="text-xl font-bold text-red-400">Erro</span>
  `;
}

function resetCards() {
  setCardPendente("cardColunas");
  setCardPendente("cardLinhasLimpas");
  setCardPendente("cardContasDescricoes");
  setCardPendente("cardLinhasPreenchidas");
  setCardPendente("cardTesteSoma");
}

function limpar(valor) {
  return String(valor ?? "").trim();
}

function separarContaDescricao(texto) {

  const partes = limpar(texto)
  .split("-")
  .map(p => p.trim())
  .filter(Boolean);

  let conta = "";
  let descricao = "";

  for (let i = 0; i < partes.length; i++) {

    if (/^\d+(?:\.\d+)+$/.test(partes[i])) {

      conta = partes[i];
      descricao = partes.slice(i + 1).join(" - ").trim();
      break;

    }

  }

  return { conta, descricao };

}

function formatarDataExcel(valor) {

  if (valor === null || valor === undefined || valor === "") return "";

  if (valor instanceof Date && !isNaN(valor)) {

    const d = String(valor.getDate()).padStart(2,"0");
    const m = String(valor.getMonth()+1).padStart(2,"0");
    const y = valor.getFullYear();

    return `${d}/${m}/${y}`;

  }

  if (typeof valor === "number" && valor > 20000 && valor < 60000) {

    const data = XLSX.SSF.parse_date_code(valor);

    if (data) {

      const d = String(data.d).padStart(2,"0");
      const m = String(data.m).padStart(2,"0");
      const y = data.y;

      return `${d}/${m}/${y}`;

    }

  }

  const texto = limpar(valor);

  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(texto)) return texto;

  if (/^\d{4}-\d{2}-\d{2}$/.test(texto)) {

    const [y,m,d] = texto.split("-");
    return `${d}/${m}/${y}`;

  }

  return texto;

}

function ehData(valor) {

  if (!valor) return false;

  if (valor instanceof Date) return true;

  if (typeof valor === "number" && valor > 20000 && valor < 60000) return true;

  const texto = limpar(valor);

  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(texto)) return true;

  if (/^\d{4}-\d{2}-\d{2}$/.test(texto)) return true;

  return false;

}

function paraNumero(valor) {

  if (!valor) return 0;

  if (typeof valor === "number") return valor;

  let texto = String(valor).trim();

  texto = texto.replace(/\s/g,"");

  if (texto.includes(".") && texto.includes(",")) {

    texto = texto.replace(/\./g,"").replace(",", ".");

  } else if (texto.includes(",")) {

    texto = texto.replace(",", ".");

  }

  const n = Number(texto);

  return isNaN(n) ? 0 : n;

}

function formatarMoeda(valor) {

  return valor.toLocaleString("pt-BR",{
    minimumFractionDigits:2,
    maximumFractionDigits:2
  });

}

function aplicarCorTotal(el,valor) {

  el.classList.remove("text-slate-100","text-emerald-400","text-red-400");

  if (valor >= 0) el.classList.add("text-emerald-400");
  else el.classList.add("text-red-400");

}

runCleanBtn.onclick = async () => {

try{

statusText.textContent = "Lendo segunda aba...";
summary.classList.remove("hidden");
resetCards();

setCardProcessando("cardColunas");
setCardProcessando("cardLinhasLimpas");
setCardProcessando("cardContasDescricoes");
setCardProcessando("cardLinhasPreenchidas");
setCardProcessando("cardTesteSoma");

const buffer = await file.arrayBuffer();
const wb = XLSX.read(buffer,{cellDates:true});
const sheet = wb.Sheets[wb.SheetNames[1]];

let rows = XLSX.utils.sheet_to_json(sheet,{defval:"",raw:true});

rows = rows.slice(2);

setCardConcluido("cardColunas");

const rowsComColunas = rows.map(r=>{

const textoBase = limpar(formatarDataExcel(r["DATA"]));

return{
COL1:textoBase,
COL2:textoBase,
COL3:textoBase,
COL4:textoBase,
COL5:textoBase,
...r
}

});

let rowsLimpos = rowsComColunas.map(r=>{

const {conta,descricao} = separarContaDescricao(r.COL1);

return{

"CONTA":conta,
"DESCRIÇÃO":descricao,
"DATA":formatarDataExcel(r["DATA"]),
"LOTE/SUB/DOC/LINHA":limpar(r["LOTE/SUB/DOC/LINHA"]),
"HISTORICO":limpar(r["HISTORICO"]),
"C/PARTIDA":limpar(r["C/PARTIDA"]),
"FILIAL DE ORIGEM":limpar(r["FILIAL DE ORIGEM"]),
"C CUSTO":limpar(r["C CUSTO"]),
"ITEM CONTA":limpar(r["ITEM CONTA"]),
"COD CL VAL":limpar(r["COD CL VAL"]),
"DEBITO":limpar(r["DEBITO"]),
"CREDITO":limpar(r["CREDITO"]),
"SALDO ATUAL":limpar(r["SALDO ATUAL"])

}

});

setCardConcluido("cardContasDescricoes");

let ultimaConta="";

rowsLimpos = rowsLimpos.map(r=>{

let contaAtual = limpar(r["CONTA"]);

if(contaAtual) ultimaConta = contaAtual;
else contaAtual = ultimaConta;

return {...r,"CONTA":contaAtual}

});

let ultimaDescricao="";

rowsLimpos = rowsLimpos.map(r=>{

let desc = limpar(r["DESCRIÇÃO"]);

if(desc) ultimaDescricao = desc;
else desc = ultimaDescricao;

return {...r,"DESCRIÇÃO":desc}

});

setCardConcluido("cardLinhasPreenchidas");

rowsLimpos = rowsLimpos.filter(r=>ehData(r["DATA"]));

setCardConcluido("cardLinhasLimpas");

razaoLimpoFinal = rowsLimpos;

downloadBtn.disabled = false;

const totalDebito = rowsLimpos.reduce((acc,r)=>acc + paraNumero(r["DEBITO"]),0);
const totalCredito = rowsLimpos.reduce((acc,r)=>acc + paraNumero(r["CREDITO"]),0);

if(totaisRazaoLimpo) totaisRazaoLimpo.classList.remove("hidden");

if(totalDebitoEl){

totalDebitoEl.textContent = formatarMoeda(totalDebito);
aplicarCorTotal(totalDebitoEl,totalDebito);

}

if(totalCreditoEl){

totalCreditoEl.textContent = formatarMoeda(totalCredito);
aplicarCorTotal(totalCreditoEl,totalCredito);

}

setCardConcluido("cardTesteSoma");

cleanPreviewBody.innerHTML = rowsLimpos.slice(0,10).map(r=>`

<tr class="border-b border-slate-800">
<td class="px-4 py-3">${r["CONTA"]}</td>
<td class="px-4 py-3">${r["DESCRIÇÃO"]}</td>
<td class="px-4 py-3">${r["DATA"]}</td>
<td class="px-4 py-3">${r["LOTE/SUB/DOC/LINHA"]}</td>
<td class="px-4 py-3">${r["HISTORICO"]}</td>
<td class="px-4 py-3">${r["C/PARTIDA"]}</td>
<td class="px-4 py-3">${r["FILIAL DE ORIGEM"]}</td>
<td class="px-4 py-3">${r["C CUSTO"]}</td>
<td class="px-4 py-3">${r["ITEM CONTA"]}</td>
<td class="px-4 py-3">${r["COD CL VAL"]}</td>
<td class="px-4 py-3">${r["DEBITO"]}</td>
<td class="px-4 py-3">${r["CREDITO"]}</td>
<td class="px-4 py-3">${r["SALDO ATUAL"]}</td>
</tr>

`).join("");

statusText.textContent = "Razão limpo pronto para exportação.";

}catch(error){

console.error(error);

statusText.textContent = "Erro ao processar.";

setCardErro("cardColunas");
setCardErro("cardLinhasLimpas");
setCardErro("cardContasDescricoes");
setCardErro("cardLinhasPreenchidas");
setCardErro("cardTesteSoma");

}

};

})();