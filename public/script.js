/* ---------- Inicialização ---------- */
    document.addEventListener("DOMContentLoaded", () => {
      if (window.pdfjsLib && window.pdfjsLib.GlobalWorkerOptions) {
        pdfjsLib.GlobalWorkerOptions.workerSrc =
          "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
      }
      adicionarLinha();
      preencherAnos();
      calcularSaldos();
      document.getElementById("relatorioSelect").addEventListener("change", atualizarContaContabil);
      document.getElementById("exportarExcelBtn").addEventListener("click", exportarExcel);
      document.getElementById("exportarPDFBtn").addEventListener("click", gerarPDF);
      document.getElementById("limparBtn").addEventListener("click", limparTudo);
      // Importar PDF
      document.getElementById("importarPdfBtn").addEventListener("click", () => {
        document.getElementById("uploadPdf").click();
      });
      document.getElementById("uploadPdf").addEventListener("change", (e) => {
        const f = e.target.files?.[0];
        if (f) importarPDF(f);
        e.target.value = "";
      });
      // Importar Excel
      document.getElementById("importarXlsxBtn").addEventListener("click", () => {
        document.getElementById("uploadXlsx").click();
      });
      document.getElementById("uploadXlsx").addEventListener("change", (e) => {
        const f = e.target.files?.[0];
        if (f) importarExcel(f);
        e.target.value = "";
      });
      // NOVOS: Ordenação e Tema
      document.getElementById("ordenarAscBtn").addEventListener("click", () => sortByDate("asc"));
      document.getElementById("ordenarDescBtn").addEventListener("click", () => sortByDate("desc"));
      document.getElementById("temaBtn").addEventListener("click", alternarTema);
    });
    /* ---------- Utilitários ---------- */
    const formatarDataBR = iso => iso ? iso.split("-").reverse().join("/") : "";

    function obterDataHoraNow() {
      const n = new Date();
      return `${n.toLocaleDateString("pt-BR")} às ${n.toLocaleTimeString("pt-BR",{hour:"2-digit",minute:"2-digit"})}`;
    }

    function formatarNomeArquivo(rel, mes, dt) {
      return `relatorio_${rel.replace(/\s+/g,"-")}_${mes.replace(/\s+/g,"-")}_${dt.toLocaleDateString("pt-BR").replace(/\//g,"-")}_${String(dt.getHours()).padStart(2,"0")}-${String(dt.getMinutes()).padStart(2,"0")}`;
    }

    function formatarCampoMoeda(inp) {
      const v = (inp.value.replace(/\D/g, "") || 0) / 100;
      inp.value = v.toLocaleString("pt-BR", {
        style: "currency",
        currency: "BRL"
      });
    }
    /* ---------- Tema ---------- */
    function alternarTema() {
      document.body.classList.toggle("dark");
    }
    /* ---------- Ordenação por Data ---------- */
    function sortByDate(order = "asc") {
      const tbody = document.getElementById("corpoTabela");
      const rows = Array.from(tbody.querySelectorAll("tr"));
      rows.sort((a, b) => {
        const va = a.querySelector('input[type="date"]').value;
        const vb = b.querySelector('input[type="date"]').value;
        const na = va ? new Date(va).getTime() : NaN;
        const nb = vb ? new Date(vb).getTime() : NaN;
        const aEmpty = isNaN(na),
          bEmpty = isNaN(nb);
        if (aEmpty && bEmpty) return 0;
        if (aEmpty) return 1; // datas vazias vão para o fim
        if (bEmpty) return -1;
        return order === "asc" ? (na - nb) : (nb - na);
      });
      rows.forEach(r => tbody.appendChild(r));
      calcularSaldos(); // Recalcula os saldos após reordenar
    }
    /* ---------- Anos ---------- */
    function preencherAnos() {
      const dl = document.getElementById("anos");
      dl.innerHTML = "";
      dl.appendChild(new Option("", ""));
      for (let y = 2024; y <= new Date().getFullYear() + 50; y++) {
        dl.appendChild(new Option(y, y));
      }
    }
    /* ---------- Relatório → Conta ---------- */
    function atualizarContaContabil() {
      const contas = {
        "Alexandre Couto": "4.02.03.02 - Alexandre Couto (Participação no Processo - Alvará/Acordo)",
        "Ana Beatriz Stei": "4.02.03.03 - Ana Beatriz Stei (Participação no Processo - Alvará/Acordo)",
        "Debora Moura": "4.02.03.06 - Debora Moura (Participação no Processo - Alvará/Acordo)",
        "Expedictus": "4.02.03.07 - Expedictus (Participação no Processo - Alvará/Acordo)",
        "Isabela Moraes": "4.02.03.08 - Isabela Moraes (Participação no Processo - Alvará/Acordo)",
        "Jamily Silva": "4.02.03.09 - Jamily Silva (Participação no Processo - Alvará/Acordo)",
        "Vanessa": "4.02.03.10 - Vanessa (Participação no Processo - Alvará/Acordo)",
        "Leonardo Jun": "4.02.03.11 - Leonardo Jun (Participação no Processo - Alvará/Acordo)",
        "Marcio Mesquita": "4.02.03.12 - Marcio Mesquita (Participação no Processo - Alvará/Acordo)",
        "Massau Veronez": "4.02.03.13 - Massau Veronez (Participação no Processo - Alvará/Acordo)",
        "Nadja Costa": "4.02.03.14 - Nadja Costa (Participação no Processo - Alvará/Acordo)",
        "Pedro Villela": "4.02.03.15 - Pedro Villela (Participação no Processo - Alvará/Acordo)",
        "Rafael Ciminelli": "4.02.03.16 - Rafael Ciminelli (Participação no Processo - Alvará/Acordo)",
        "Reinaldo Freire": "4.02.03.17 - Reinaldo Freire (Participação no Processo - Alvará/Acordo)",
        "Willian Larangeira": "4.02.03.20 - W. Larangeira (Participação no Processo - Alvará/Acordo)",
        "Walter Brajowicht": "4.02.03.21 - Walter Brajowi (Participação no Processo - Alvará/Acordo)",
        "Tais": "4.02.03.22 - Tais (Participação no Processo - Alvará/Acordo)",
        "Solange": "4.02.03.23 - Solange (Participação no Processo - Alvará/Acordo)",
        "Michael": "4.02.03.24 - Michael (Participação no Processo - Alvará/Acordo)"
      };
      const valor = document.getElementById("relatorioSelect").value;
      const campo = document.getElementById("contaContabil");
      if (contas[valor]) {
        campo.value = contas[valor];
        campo.readOnly = true;
      } else {
        campo.value = "";
        campo.readOnly = false;
      }
    }
    /* ---------- Tooltip ---------- */
    function toggleTooltip(id, e) {
      e.stopPropagation();
      const b = document.getElementById(id);
      if (!b) return;
      document.querySelectorAll(".tooltip-box").forEach(x => x !== b && (x.style.display = "none"));
      b.style.display = b.style.display === "block" ? "none" : "block";
    }
    document.addEventListener("click", e => {
      if (!e.target.closest(".tooltip-container")) {
        document.querySelectorAll(".tooltip-box").forEach(b => b.style.display = "none");
      }
    });
    /* ---------- Linhas & Saldos ---------- */
    function adicionarLinha(d = "", h = "", db = "R$ 0,00", cr = "R$ 0,00") {
      const linha = document.createElement("tr");
      linha.innerHTML = `
        <td><input type="date"></td>
        <td><textarea></textarea></td>
        <td><input class="debito" type="text"></td>
        <td><input class="credito" type="text"></td>
        <td class="saldo">R$ 0,00</td>
        <td>
          <button class="delete-row-btn" type="button">Apagar</button>
          <button class="repeat-row-btn" type="button">Repetir</button>
        </td>
      `;

      linha.querySelector('input[type="date"]').value = d;
      linha.querySelector("textarea").value = h;
      linha.querySelector(".debito").value = db;
      linha.querySelector(".credito").value = cr;

      linha.querySelectorAll(".debito, .credito").forEach(input => {
        input.addEventListener("input", () => {
          formatarCampoMoeda(input);
          calcularSaldos();
        });
      });

      linha.querySelector(".delete-row-btn").addEventListener("click", () => {
        linha.remove();
        calcularSaldos();
      });

      linha.querySelector(".repeat-row-btn").addEventListener("click", () => {
        adicionarLinha(
          linha.querySelector('input[type="date"]').value,
          linha.querySelector("textarea").value,
          linha.querySelector(".debito").value,
          linha.querySelector(".credito").value
        );
        calcularSaldos();
      });

      document.getElementById("corpoTabela").appendChild(linha);
    }

    function calcularSaldos() {
      let saldoCentavos = Number(document.getElementById("saldoAnteriorInput").value.replace(/\D/g, "")) || 0;
      document.querySelectorAll("#corpoTabela tr").forEach(l => {
        const debitoCentavos = Number(l.querySelector(".debito").value.replace(/\D/g, "")) || 0;
        const creditoCentavos = Number(l.querySelector(".credito").value.replace(/\D/g, "")) || 0;
        saldoCentavos += creditoCentavos - debitoCentavos;
        l.querySelector(".saldo").textContent = (saldoCentavos / 100).toLocaleString("pt-BR", {
          style: "currency",
          currency: "BRL"
        });
      });
      document.getElementById("saldoFinalTexto").textContent = (saldoCentavos / 100).toLocaleString("pt-BR", {
        style: "currency",
        currency: "BRL"
      });
    }
    /* ---------- Inserir linha via Tooltip ---------- */
    function inserirLinhaComHistorico(txt, e) {
      e.stopPropagation();
      document.querySelectorAll(".tooltip-box").forEach(b => b.style.display = "none");
      adicionarLinha("", txt);
      calcularSaldos();
    }
    /* ---------- Limpar Tudo ---------- */
    function limparTudo() {
      document.getElementById("relatorioSelect").value = "";
      document.getElementById("contaContabil").value = "";
      document.getElementById("contaContabil").readOnly = true;
      document.getElementById("mesSelect").selectedIndex = 0;
      document.getElementById("anoSelect").value = "";
      document.getElementById("saldoAnteriorInput").value = "R$ 0,00";
      document.getElementById("corpoTabela").innerHTML = "";
      adicionarLinha();
      document.querySelectorAll(".tooltip-box").forEach(b => b.style.display = "none");
      calcularSaldos();
    }
    /* ---------- Exportar Excel ---------- */
    function exportarExcel() {
      const ws = [
        ["Data", "Histórico", "Débito", "Crédito", "Saldo"]
      ];
      document.querySelectorAll("#corpoTabela tr").forEach(l => ws.push([
        formatarDataBR(l.querySelector('input[type="date"]').value),
        l.querySelector("textarea").value,
        l.querySelector(".debito").value,
        l.querySelector(".credito").value,
        l.querySelector(".saldo").textContent
      ]));
      const agora = new Date(),
        rel = document.getElementById("relatorioSelect").value || "Sem-Nome",
        mes = document.getElementById("mesSelect").value || "Sem-Mês",
        cont = document.getElementById("contaContabil").value || "",
        ano = document.getElementById("anoSelect").value || "",
        sa = document.getElementById("saldoAnteriorInput").value || "R$ 0,00",
        sf = document.getElementById("saldoFinalTexto").textContent || "R$ 0,00";
      ws.unshift(["Relatório:", rel], ["Conta Contábil:", cont], ["Mês:", mes], ["Ano:", ano], ["Saldo Anterior:", sa], [`Documento gerado em ${obterDataHoraNow()}`], []);
      ws.push(["", "", "", "SALDO FINAL", sf]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(ws), "Relatório");
      XLSX.writeFile(wb, formatarNomeArquivo(rel, mes, agora) + ".xlsx");
    }
    /* ---------- Exportar PDF ---------- */
    function gerarPDF() {
      const {
        jsPDF
      } = window.jspdf;
      const doc = new jsPDF();
      doc.setFontSize(12).text("Relatório de Comissões - Marques & Müller", 105, 15, {
        align: "center"
      });
      const agora = new Date(),
        rel = document.getElementById("relatorioSelect").value || "Sem-Nome",
        mes = document.getElementById("mesSelect").value || "Sem-Mês",
        cont = document.getElementById("contaContabil").value || "",
        ano = document.getElementById("anoSelect").value || "",
        sa = document.getElementById("saldoAnteriorInput").value || "R$ 0,00";
      doc.setFontSize(10).text(`Documento gerado em ${obterDataHoraNow()}`, 14, 25);
      doc.setFont(undefined, "bold");
      ["Relatório:", "Conta Contábil:", "Mês:", "Ano:", "Saldo Anterior:"].forEach((lbl, i) => {
        doc.text(lbl, 14, 35 + i * 7);
        doc.text([rel, cont, mes, ano, sa][i], 50, 35 + i * 7);
      });
      doc.setFont(undefined, "normal");
      const headers = [
        ["Data", "Histórico", "Débito", "Crédito", "Saldo"]
      ];
      const body = [...document.querySelectorAll("#corpoTabela tr")].map(l => [
        formatarDataBR(l.querySelector('input[type="date"]').value),
        l.querySelector("textarea").value,
        l.querySelector(".debito").value,
        l.querySelector(".credito").value,
        l.querySelector(".saldo").textContent
      ]);
      doc.autoTable({
        head: headers,
        body,
        startY: 70,
        styles: {
          fontSize: 9,
          halign: "center"
        },
        columnStyles: {
          1: {
            halign: "left",
            cellWidth: 80
          }
        },
        headStyles: {
          fillColor: [31, 78, 121],
          textColor: [255, 255, 255]
        }
      });
      const finalY = doc.lastAutoTable.finalY + 10,
        sf = document.getElementById("saldoFinalTexto").textContent || "R$ 0,00";
      doc.setFontSize(11).text(`SALDO FINAL ${sf}`, 14, finalY);
      const total = doc.internal.getNumberOfPages(),
        ph = doc.internal.pageSize.getHeight();
      for (let i = 1; i <= total; i++) {
        doc.setPage(i).setFontSize(8).text(`Página ${i} de ${total}`, doc.internal.pageSize.getWidth() - 30, ph - 10);
      }
      doc.save(formatarNomeArquivo(rel, mes, agora) + ".pdf");
    }
    /* =========================================================
       Importar PDF (modelo oficial)
       ========================================================= */
    async function lerTokensPDF(file) {
      if (window.pdfjsLib && window.pdfjsLib.GlobalWorkerOptions) {
        pdfjsLib.GlobalWorkerOptions.workerSrc =
          "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
      }
      const buf = await file.arrayBuffer();
      const pdf = await pdfjsLib.getDocument({
        data: buf
      }).promise;
      const tokens = [];
      for (let p = 1; p <= pdf.numPages; p++) {
        const page = await pdf.getPage(p);
        const content = await page.getTextContent();
        content.items.forEach(it => {
          const t = (it.str || "").replace(/\u00A0/g, " ").trim();
          if (t) tokens.push(t);
        });
      }
      return tokens;
    }

    function preencherCabecalhoTokens(tokens) {
      const labels = new Map([
        ["Relatório:", "rel"],
        ["Conta Contábil:", "conta"],
        ["Mês:", "mes"],
        ["Ano:", "ano"],
        ["Saldo Anterior:", "sa"]
      ]);
      const pos = {};
      tokens.forEach((t, i) => {
        if (labels.has(t)) pos[labels.get(t)] = i;
      });

      function valorDepois(idx) {
        if (idx == null) return "";
        const stopSet = new Set([...labels.keys(), "Data", "Histórico", "Débito", "Crédito", "Saldo"]);
        const vals = [];
        for (let j = idx + 1; j < tokens.length; j++) {
          const tk = tokens[j];
          if (stopSet.has(tk)) break;
          vals.push(tk);
          if (vals.join(" ").length > 120) break;
        }
        return vals.join(" ").replace(/\s{2,}/g, " ").trim();
      }
      const nome = valorDepois(pos.rel);
      const conta = valorDepois(pos.conta);
      let mes = valorDepois(pos.mes).toUpperCase();
      const ano = valorDepois(pos.ano).match(/\d{4}/)?.[0] || "";
      const sa = valorDepois(pos.sa).match(/R\$\s*[\d\.\,]+/)?.[0] || "R$ 0,00";
      const meses = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"];
      if (!meses.includes(mes)) {
        const semAcento = mes.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        const found = meses.find(m => m.normalize("NFD").replace(/[\u0300-\u036f]/g, "") === semAcento);
        if (found) mes = found;
      }
      document.getElementById("relatorioSelect").value = nome;
      document.getElementById("anoSelect").value = ano;
      if ([...document.getElementById("mesSelect").options].some(o => o.value === mes)) {
        document.getElementById("mesSelect").value = mes;
      }
      document.getElementById("saldoAnteriorInput").value = sa;
      atualizarContaContabil();
      if (!document.getElementById("contaContabil").value && conta) {
        document.getElementById("contaContabil").value = conta;
      }
    }

    function parsearTabelaTokens(tokens) {
      const linhas = [];
      const isData = t => /^\d{2}\/\d{2}\/\d{4}$/.test(t);
      const isNum = t => /^[\d\.\,]+$/.test(t);
      for (let i = 0; i < tokens.length; i++) {
        if (!isData(tokens[i])) continue;
        const dataBr = tokens[i];
        let j = i + 1;
        const hist = [];
        const valores = [];
        let aguardandoNumero = false;
        while (j < tokens.length && valores.length < 3) {
          const tk = tokens[j];
          if (tk === "Data" && valores.length === 0) break;
          if (tk === "R$") {
            aguardandoNumero = true;
          } else if (aguardandoNumero && isNum(tk)) {
            valores.push(`R$ ${tk}`);
            aguardandoNumero = false;
          } else if (/^R\$\s*[\d\.\,]+$/.test(tk)) {
            valores.push(tk.replace(/\s+/g, " "));
            aguardandoNumero = false;
          } else {
            hist.push(tk);
          }
          j++;
          if (hist.join(" ").length > 2000) break;
        }
        const dataIso = dataBr.split("/").reverse().join("-");
        const deb = valores[0] || "R$ 0,00";
        const cred = valores[1] || "R$ 0,00";
        const historico = hist.join(" ").replace(/\s{2,}/g, " ").trim();
        if (historico || deb !== "R$ 0,00" || cred !== "R$ 0,00") {
          linhas.push({
            dataIso,
            historico,
            deb,
            cred
          });
        }
        i = j - 1;
      }
      return linhas;
    }
    async function importarPDF(file) {
      try {
        if (!window.pdfjsLib) {
          alert("Biblioteca PDF não carregada.");
          return;
        }
        const tokens = await lerTokensPDF(file);
        preencherCabecalhoTokens(tokens);
        const linhas = parsearTabelaTokens(tokens);
        const tbody = document.getElementById("corpoTabela");
        tbody.innerHTML = "";
        if (linhas.length === 0) {
          alert("Não encontrei lançamentos no PDF.");
          adicionarLinha();
          calcularSaldos();
          return;
        }
        linhas.forEach(l => adicionarLinha(l.dataIso, l.historico, l.deb, l.cred));
        calcularSaldos();
      } catch (err) {
        console.error(err);
        alert("Falha ao importar o PDF.");
      }
    }
    /* =========================================================
       Importar Excel — versão corrigida (zera cabeçalho/tabela)
       ========================================================= */
    function brl(num) {
      return Number(num || 0).toLocaleString("pt-BR", {
        style: "currency",
        currency: "BRL"
      });
    }

    function parseBR(v) {
      if (typeof v === "number") return v;
      if (v == null) return 0;
      const s = String(v).replace(/\./g, "").replace(",", ".").replace(/[^\d.-]/g, "");
      const n = parseFloat(s);
      return isNaN(n) ? 0 : n;
    }

    function excelDateToISO(v) {
      if (typeof v === "number") {
        const d = XLSX.SSF.parse_date_code(v);
        if (d) return new Date(Date.UTC(d.y, d.m - 1, d.d)).toISOString().slice(0, 10);
      } else if (typeof v === "string") {
        const m = v.match(/(\d{2})\/(\d{2})\/(\d{4})/);
        if (m) return `${m[3]}-${m[2]}-${m[1]}`;
        const dt = new Date(v);
        if (!isNaN(+dt)) return dt.toISOString().slice(0, 10);
      }
      return "";
    }

    function normalizarNomeAgente(ag) {
      if (!ag) return "";
      const t = String(ag).trim().toUpperCase();
      const mapa = {
        "WALTER": "Walter Brajowicht",
        "WILLIAN": "Willian Larangeira"
      };
      return mapa[t] || acharAgente(ag) || String(ag).trim();
    }
    async function importarExcel(file) {
      try {
        // 0) Zera cabeçalho e tabela antes de preencher
        document.getElementById("relatorioSelect").value = "";
        document.getElementById("contaContabil").value = "";
        document.getElementById("contaContabil").readOnly = false;
        document.getElementById("corpoTabela").innerHTML = "";
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, {
          type: "array"
        });
        const sheetName = wb.SheetNames[0];
        const ws = wb.Sheets[sheetName];
        const aoa = XLSX.utils.sheet_to_json(ws, {
          header: 1,
          raw: true
        });
        // 1) Mês/Ano do título (linha 1, coluna 1)
        const titulo = (aoa[0]?.[0] || "").toString();
        const mTitulo = titulo.match(/(JANEIRO|FEVEREIRO|MAR[ÇC]O|ABRIL|MAIO|JUNHO|JULHO|AGOSTO|SETEMBRO|OUTUBRO|NOVEMBRO|DEZEMBRO)\s+(\d{4})/i);
        if (mTitulo) {
          const mes = mTitulo[1].toUpperCase().replace("MARCO", "MARÇO");
          document.getElementById("mesSelect").value = mes;
          document.getElementById("anoSelect").value = mTitulo[2];
        }
        // 2) Cabeçalho
        let hdr = -1;
        for (let i = 0; i < Math.min(12, aoa.length); i++) {
          const row = (aoa[i] || []).map(c => (c ?? "").toString().toUpperCase().replace(/\s+/g, " ").trim());
          if (row.includes("DATA ALVARA") || row.includes("DATA ALVARÁ")) {
            hdr = i;
            break;
          }
        }
        if (hdr < 0) throw new Error("Cabeçalho (DATA ALVARA) não encontrado.");
        const headerRow = (aoa[hdr] || []).map(c => (c ?? "").toString().toUpperCase().replace(/\s+/g, " ").trim());
        const idx = {
          data: headerRow.findIndex(t => t.includes("DATA ALVAR")),
          autor: headerRow.findIndex(t => t.includes("AUTOR")),
          processo: headerRow.findIndex(t => t.includes("PROCESSO")),
          comissao: headerRow.findIndex(t => t.includes("COMISS")),
          deducao: headerRow.findIndex(t => t.includes("DEDU")),
          agente: headerRow.findIndex(t => t.includes("AGENTE")), dataRepasse: headerRow.findIndex(t => t.includes("DATA REPASSE")), creditado: headerRow.findIndex(t => t.includes("CREDITADO"))
        };
        // 3) Varredura (ignora TOTAL) — 2 lançamentos por linha
        let agenteNome = "";
        const linhas = [];
        for (let r = hdr + 1; r < aoa.length; r++) {
          const row = aoa[r] || [];
          const upperRow = (row.map(c => (c ?? "").toString().toUpperCase()));
          if (upperRow.some(c => c.trim() === "TOTAL")) { const pago = parseBR(idx.creditado >= 0 ? row[idx.creditado] : 0); if (pago > 0) linhas.push({ dataIso: excelDateToISO(idx.dataRepasse >= 0 ? row[idx.dataRepasse] : ""), historico: "REF. PAGAMENTO PARTICIPA\u00C7\u00C3O EM DIVERSOS PROCESSOS", deb: brl(pago), cred: "R$ 0,00" }); break; }
          if (!agenteNome && idx.agente >= 0 && row[idx.agente]) agenteNome = row[idx.agente];
          const dataIso = excelDateToISO(idx.data >= 0 ? row[idx.data] : "");
          const autor = idx.autor >= 0 ? (row[idx.autor] || "").toString().trim() : "";
          const proc = idx.processo >= 0 ? (row[idx.processo] || "").toString().trim() : "";
          const com = parseBR(idx.comissao >= 0 ? row[idx.comissao] : 0);
          const ded = parseBR(idx.deducao >= 0 ? row[idx.deducao] : 0);
          if (com > 0) {
            const histC = `REF. RECEBIMENTO DE HONORÁRIOS PROCESSO Nº ${proc} – Autor: ${autor}`;
            linhas.push({
              dataIso,
              historico: histC,
              deb: "R$ 0,00",
              cred: brl(com)
            });
          }
          if (ded > 0) {
            const histD = `REF. DEDUÇÃO COMPENSATÓRIA PROCESSO Nº ${proc} – Autor: ${autor}`;
            linhas.push({
              dataIso,
              historico: histD,
              deb: brl(ded),
              cred: "R$ 0,00"
            });
          }
        }
        // 4) Preenche tabela
        if (linhas.length === 0) adicionarLinha();
        else linhas.forEach(l => adicionarLinha(l.dataIso, l.historico, l.deb, l.cred));
        // 5) Preenche NOME/CONTA
        const nome = normalizarNomeAgente(agenteNome);
        document.getElementById("relatorioSelect").value = nome || "";
        atualizarContaContabil();
        // 6) Recalcula saldos
        calcularSaldos();
      } catch (err) {
        console.error(err);
        alert("Falha ao importar o Excel. Verifique o arquivo e tente novamente.");
      }
    }

function acharAgente(nome) {
  const partes = s => String(s).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase().replace(/[^A-Z ]/g, " ").split(/\s+/).filter(Boolean).map(x => x.replace(/H/g, "").replace(/Y/g, "I").replace(/(.)\1+/g, "$1").replace(/M$/, "N"));
  const nota = (x, y) => x === y ? 2 : (x.length >= 3 && y.startsWith(x)) ? 1 : 0;
  const busca = partes(nome);
  if (!busca.length) return "";
  let melhor = "", maior = 0, empate = false;
  document.querySelectorAll("#relatorios option").forEach(o => {
    const lista = partes(o.value);
    let k = 0, soma = 0;
    for (const x of busca) {
      while (k < lista.length && !nota(x, lista[k])) k++;
      if (k === lista.length) return;
      soma += nota(x, lista[k++]);
    }
    if (soma > maior) { maior = soma; melhor = o.value; empate = false; }
    else if (soma === maior) empate = true;
  });
  return empate ? "" : melhor;
}