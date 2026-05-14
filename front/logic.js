const tipoSelect = document.getElementById("tipo");
const conteudo = document.getElementById("conteudo-dinamico");

const opcoesPorTipo = {

  "Contracheques": [
    "R.H",
    "Financeiro",
    "Comercial",
    "Logistica",
    "Galpão",
    "Entrega",
    "Recepção",
    "Segurança",
    "Manutenção",
    "Motoristas",
    "T.I",
    "Vendas Balcão",
    "Vendedores"
  ],

  "Vendas": [
    "Christopher",
    "Jose Clebson",
    "Ronaldo Silva",
    "Adalberto Fernandes",
    "Fabio Lopes",
    "Ivan Mendes"
  ]
};

tipoSelect.addEventListener("change", () => {

  const tipo = tipoSelect.value;

  conteudo.innerHTML = "";

  // NADA
  if (!tipo) return;

  // OCUPAÇÃO X
  if (tipo === "Ocupação X Retorno de Viagem") {

    conteudo.innerHTML = `

      <label>Upload da Planilha XLSX</label>

      <input
        type="file"
        id="xlsxFile"
        accept=".xlsx, .xls"
      />

      <div class="buttons">

        <button
          class="primary"
          id="processarBtn"
        >
          Processar Planilha
        </button>

      </div>
    `;

    // ESPERA O HTML SER CRIADO
    setTimeout(() => {

      const botao =
        document.getElementById("processarBtn");

      botao.addEventListener("click", async () => {

        const arquivo =
          document.getElementById("xlsxFile").files[0];

        if (!arquivo) {
          alert("Selecione uma planilha");
          return;
        }

        const formData = new FormData();
        formData.append("file", arquivo);

        // DESABILITA BOTÃO E MOSTRA MENSAGEM
        botao.disabled = true;
        botao.textContent = "⏳ Processando, aguarde...";

        try {

          const response = await fetch("/upload", {
            method: "POST",
            body: formData
          });

         // VERIFICA SE O SERVIDOR RETORNOU ERRO
if (!response.ok) {
  let mensagem = "Erro ao processar planilha";
  try {
    const erro = await response.json();
    mensagem = erro.detail || mensagem;
  } catch (_) {}
  throw new Error(mensagem);
}
          // TRANSFORMA EM ARQUIVO
          const blob = await response.blob();

          // CRIA LINK TEMPORÁRIO
          const url = window.URL.createObjectURL(blob);

          // FAZ DOWNLOAD
          const a = document.createElement("a");
          a.href = url;
          a.download = "resultado.xlsx";
          a.click();

          // VOLTA AO NORMAL APÓS DOWNLOAD
          botao.textContent = "✅ Concluído!";
          setTimeout(() => {
            botao.disabled = false;
            botao.textContent = "Processar Planilha";
          }, 2000);

        } catch (erro) {

          console.error(erro);
          alert(erro.message || "Erro ao processar planilha");

          // VOLTA AO NORMAL EM CASO DE ERRO
          botao.disabled = false;
          botao.textContent = "Processar Planilha";
        }

      });

    }, 100);

    return;
  }

  // CONTRACHEQUES E VENDAS

  const titulo =
    tipo === "Contracheques"
      ? "Selecionar Setores"
      : "Selecionar Supervisores";

  let html = `
    <label>${titulo}</label>
    <div id="destinos"></div>
  `;

  conteudo.innerHTML = html;

  const destinosDiv = document.getElementById("destinos");

  opcoesPorTipo[tipo].forEach(nome => {

    const item = document.createElement("label");

    item.classList.add("destino-item");

    item.innerHTML = `
      <input type="checkbox" value="${nome}">
      ${nome}
    `;

    destinosDiv.appendChild(item);
  });

  // BOTÃO FINAL
  conteudo.innerHTML += `
    <div class="buttons">
      <button class="primary">
        Enviar
      </button>
    </div>
  `;
});