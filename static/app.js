const input = document.querySelector("#pdfInput");
const fileList = document.querySelector("#fileList");
const statusBox = document.querySelector("#status");
const output = document.querySelector("#output");
const clearButton = document.querySelector("#clearButton");

const money = new Intl.NumberFormat("pt-BR", {
  style: "currency",
  currency: "BRL",
});
const integer = new Intl.NumberFormat("pt-BR", {
  maximumFractionDigits: 0,
});

function setStatus(message, isError = false) {
  statusBox.textContent = message;
  statusBox.classList.toggle("hidden", !message);
  statusBox.classList.toggle("error", isError);
}

function renderFiles(files) {
  fileList.innerHTML = "";
  if (!files.length) {
    fileList.textContent = "Nenhum PDF selecionado.";
    return;
  }

  for (const file of files) {
    const pill = document.createElement("span");
    pill.className = "file-pill";
    pill.textContent = file.name;
    fileList.appendChild(pill);
  }
}

function formatMoney(value, fallback) {
  if (typeof value === "number") return money.format(value);
  return fallback || "-";
}

function formatInteger(value) {
  if (typeof value === "number" && Number.isInteger(value)) return integer.format(value);
  return value;
}

function valueOrDash(value) {
  return value === null || value === undefined || value === "" ? "-" : value;
}

function statusLabel(status) {
  if (status === "ok") return "OK";
  if (status === "info") return "Info";
  return "Atenção";
}

function detailValue(value) {
  if (typeof value === "number" && Number.isInteger(value)) return formatInteger(value);
  if (typeof value === "number") return value.toLocaleString("pt-BR");
  if (Array.isArray(value)) return value.join(", ");
  return value;
}

function renderValidation(conferencia, title = "Conferência") {
  const section = document.createElement("section");
  section.className = "wide validation";

  const status = conferencia?.status || "atencao";
  const resumo = conferencia?.resumo || {};
  const itens = conferencia?.itens || [];
  const alerts = itens.filter((item) => item.status === "atencao");

  const titleElement = document.createElement("h3");
  titleElement.textContent = title;

  const badge = document.createElement("span");
  badge.className = `validation-badge ${status}`;
  badge.textContent = statusLabel(status);
  titleElement.appendChild(badge);
  section.appendChild(titleElement);

  const summary = document.createElement("p");
  summary.className = "validation-summary";
  summary.textContent = `OK: ${resumo.ok || 0} | Info: ${resumo.info || 0} | Atenção: ${resumo.atencao || 0}`;
  section.appendChild(summary);

  if (!alerts.length) {
    const ok = document.createElement("p");
    ok.className = "validation-ok";
    ok.textContent = "Conferência sem alertas.";
    section.appendChild(ok);
    return section;
  }

  const list = document.createElement("ul");
  list.className = "validation-list";
  for (const item of alerts) {
    const li = document.createElement("li");
    const message = document.createElement("strong");
    message.textContent = item.mensagem;
    li.appendChild(message);

    const details = Object.entries(item)
      .filter(([key]) => !["status", "mensagem"].includes(key))
      .map(([key, value]) => `${key}: ${detailValue(value)}`)
      .join(" | ");
    if (details) {
      const small = document.createElement("small");
      small.textContent = details;
      li.appendChild(small);
    }
    list.appendChild(li);
  }
  section.appendChild(list);
  return section;
}

function table(headers, rows) {
  const tableElement = document.createElement("table");
  const thead = document.createElement("thead");
  const tbody = document.createElement("tbody");

  const headRow = document.createElement("tr");
  for (const header of headers) {
    const th = document.createElement("th");
    th.textContent = header.label;
    if (header.number) th.className = "number";
    headRow.appendChild(th);
  }
  thead.appendChild(headRow);

  for (const row of rows) {
    const tr = document.createElement("tr");
    for (const header of headers) {
      const td = document.createElement("td");
      const value = header.render(row);
      td.textContent = valueOrDash(header.number ? formatInteger(value) : value);
      if (header.number) td.className = "number";
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }

  tableElement.append(thead, tbody);
  const wrap = document.createElement("div");
  wrap.className = "table-wrap";
  wrap.appendChild(tableElement);
  return wrap;
}

function renderDocument(documentData) {
  const article = document.createElement("article");
  article.className = "document";

  const header = document.createElement("header");
  header.className = "document-header";
  header.innerHTML = `
    <div>
      <h2>${documentData.arquivo}</h2>
      <p class="meta">${valueOrDash(documentData.cliente)} • ${valueOrDash(documentData.periodo?.texto)}</p>
    </div>
    <div class="total-box">
      <span>Valor total</span>
      <strong>${formatMoney(documentData.totais?.valor_total, documentData.totais?.valor_total_texto)}</strong>
    </div>
  `;

  const grid = document.createElement("div");
  grid.className = "content-grid";

  const locacao = document.createElement("section");
  locacao.className = "wide";
  locacao.innerHTML = "<h3>Informações de locação</h3>";
  locacao.appendChild(
    table(
      [
        { label: "Tipo", render: (row) => row.tipo },
        { label: "Equipamento", render: (row) => row.equipamento },
        { label: "Qtd.", number: true, render: (row) => row.quantidade },
        {
          label: "Mensal unitário",
          number: true,
          render: (row) => formatMoney(row.mensal_unitario, row.mensal_unitario_texto),
        },
        {
          label: "Mensal total",
          number: true,
          render: (row) => formatMoney(row.mensal_total, row.mensal_total_texto),
        },
      ],
      documentData.locacao || [],
    ),
  );

  const servicos = document.createElement("section");
  servicos.className = "wide";
  servicos.innerHTML = "<h3>Valores de impressão serviço</h3>";
  servicos.appendChild(
    table(
      [
        { label: "Tipo", render: (row) => row.tipo },
        { label: "Descrição", render: (row) => row.descricao },
        { label: "Impresso no mês", number: true, render: (row) => row.impresso_no_mes },
        {
          label: "Custo unitário",
          number: true,
          render: (row) => formatMoney(row.custo_unitario, row.custo_unitario_texto),
        },
        {
          label: "Total",
          number: true,
          render: (row) => formatMoney(row.total, row.total_texto),
        },
      ],
      documentData.servicos_impressao || [],
    ),
  );

  const totais = document.createElement("section");
  totais.innerHTML = "<h3>Totais</h3>";
  totais.appendChild(
    table(
      [
        { label: "Campo", render: (row) => row.label },
        { label: "Valor", number: true, render: (row) => row.value },
      ],
      [
        { label: "Total A4", value: valueOrDash(documentData.totais?.total_a4) },
        { label: "Total A3", value: valueOrDash(documentData.totais?.total_a3) },
        {
          label: "Total impressão",
          value: formatMoney(documentData.totais?.total_impressao, documentData.totais?.total_impressao_texto),
        },
        {
          label: "Valor total",
          value: formatMoney(documentData.totais?.valor_total, documentData.totais?.valor_total_texto),
        },
      ],
    ),
  );

  const raw = document.createElement("section");
  raw.innerHTML = "<h3>Texto bruto extraído</h3>";
  const pre = document.createElement("pre");
  pre.textContent = documentData.texto_bruto || "";
  raw.appendChild(pre);

  grid.append(locacao, servicos, totais, renderValidation(documentData.conferencia, "Conferência da extração"), raw);
  article.append(header, grid);
  return article;
}

function renderOutput(payload) {
  output.innerHTML = "";
  if (payload.planilha) {
    output.appendChild(renderWorkbook(payload.planilha));
  }
  for (const documentData of payload.documentos || []) {
    output.appendChild(renderDocument(documentData));
  }
}

function renderWorkbook(planilha) {
  const article = document.createElement("article");
  article.className = "document workbook-preview";

  const header = document.createElement("header");
  header.className = "document-header";
  header.innerHTML = `
    <div>
      <h2>Planilha gerada</h2>
      <p class="meta">${planilha.nome_arquivo}</p>
    </div>
    <a class="download-button" href="/downloads/${planilha.download_id}">Baixar Excel</a>
  `;

  const grid = document.createElement("div");
  grid.className = "content-grid";

  const summary = document.createElement("section");
  summary.className = "wide";
  summary.innerHTML = "<h3>Células preenchidas</h3>";
  const summaryRows = (planilha.resumo || []).flatMap((item) =>
    (item.celulas || []).map((cell) => ({
      aba: item.aba,
      mes: item.mes_ano,
      celula: cell.celula,
      tipo: cell.tipo,
      descricao: cell.descricao,
      quantidade: cell.quantidade,
    })),
  );
  summary.appendChild(
    table(
      [
        { label: "Aba", render: (row) => row.aba },
        { label: "Mês", render: (row) => row.mes },
        { label: "Célula", render: (row) => row.celula },
        { label: "Tipo", render: (row) => row.tipo },
        { label: "Descrição", render: (row) => row.descricao },
        { label: "Quantidade", number: true, render: (row) => row.quantidade },
      ],
      summaryRows,
    ),
  );
  grid.appendChild(summary);
  grid.appendChild(renderValidation(planilha.conferencia, "Conferência da planilha"));

  for (const preview of planilha.previews || []) {
    const section = document.createElement("section");
    section.className = "wide";
    section.innerHTML = `<h3>Aba ${preview.aba}</h3>`;
    section.appendChild(previewTable(preview.rows || []));
    grid.appendChild(section);
  }

  article.append(header, grid);
  return article;
}

function previewTable(rows) {
  const wrap = document.createElement("div");
  wrap.className = "table-wrap excel-preview";
  const tableElement = document.createElement("table");

  for (const row of rows) {
    const tr = document.createElement("tr");
    for (const value of row) {
      const td = document.createElement("td");
      td.textContent = valueOrDash(formatInteger(value));
      tr.appendChild(td);
    }
    tableElement.appendChild(tr);
  }

  wrap.appendChild(tableElement);
  return wrap;
}

async function upload(files) {
  const formData = new FormData();
  for (const file of files) {
    formData.append("pdfs", file);
  }

  setStatus("Lendo PDF(s)...");
  const response = await fetch("/api/extract", {
    method: "POST",
    body: formData,
  });
  const payload = await response.json();

  if (!response.ok) {
    throw new Error(payload.erro || "Falha ao extrair dados.");
  }

  setStatus(`${payload.documentos.length} documento(s) processado(s).`);
  renderOutput(payload);
}

input.addEventListener("change", async () => {
  const files = [...input.files].filter((file) => file.type === "application/pdf" || file.name.toLowerCase().endsWith(".pdf"));
  renderFiles(files);
  output.innerHTML = "";

  if (!files.length) {
    setStatus("Selecione pelo menos um PDF.", true);
    return;
  }

  try {
    await upload(files);
  } catch (error) {
    setStatus(error.message, true);
  }
});

clearButton.addEventListener("click", () => {
  input.value = "";
  renderFiles([]);
  output.innerHTML = "";
  setStatus("");
});

renderFiles([]);
