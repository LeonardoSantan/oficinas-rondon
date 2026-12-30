/* Recebe as inscrições e grava na planilha.
 1. Crie uma planilha no Google e abra Extensões > Apps Script.
 2. Cole este arquivo e salve.
 3. Implantar > Nova implantação > App da Web.
    Executar como: você. Quem pode acessar: qualquer pessoa.
 4. Copie o endereço terminado em /exec para ENDERECO_PLANILHA, no index.html.
 A planilha em si continua privada: compartilhe só com a equipe. */
function doPost(e) {
  const trava = LockService.getScriptLock();
  try {
    trava.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    const t = v => String(v || "").trim().slice(0, 150);
    // O apóstrofo impede que um texto enviado vire fórmula na planilha.
    const seguro = v => /^[=+\-@]/.test(t(v)) ? "'" + t(v) : t(v);
    const fone = t(d.fone);
    if (!t(d.id) || t(d.nome).length < 2 || !/^[1-9]{2}9\d{8}$/.test(fone)) return resposta(false);

    const livro = SpreadsheetApp.getActiveSpreadsheet();
    const aba = livro.getSheetByName("Inscrições") || livro.insertSheet("Inscrições");
    if (!aba.getLastRow()) aba.appendRow(["Recebida em", "Nome", "WhatsApp", "Oficina", "Data", "Turno", "Local", "Código"]);
    // Mesma pessoa (nome e telefone) na mesma oficina: não duplica.
    // Familiares podem usar o mesmo telefone.
    const repetida = aba.getDataRange().getValues().some(l =>
      String(l[2]) === fone && String(l[7]) === t(d.id) && String(l[1]).toLowerCase() === t(d.nome).toLowerCase());
    if (!repetida) aba.appendRow([new Date(), seguro(d.nome), fone, seguro(d.oficina), seguro(d.data), seguro(d.turno), seguro(d.local), seguro(d.id)]);
    return resposta(true);
  } catch (erro) {
    console.error(erro);
    return resposta(false);
  } finally {
    trava.releaseLock();
  }
}
function resposta(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok })).setMimeType(ContentService.MimeType.JSON);
}
