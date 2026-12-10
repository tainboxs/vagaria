document.addEventListener("DOMContentLoaded", () => {
  const form = document.getElementById("analise-form");
  const arquivoInput = document.getElementById("arquivo-curriculo");
  const uploadDropzone = document.getElementById("upload-dropzone");
  const uploadFileName = document.getElementById("upload-file-name");
  const uploadFileSize = document.getElementById("upload-file-size");
  const btnRemoverArquivo = document.getElementById("btn-remover-arquivo");
  const pasteFallback = document.getElementById("paste-fallback");
  const curriculoInput = document.getElementById("curriculo");
  const vagaInput = document.getElementById("vaga");
  const curriculoCount = document.getElementById("curriculo-count");
  const vagaCount = document.getElementById("vaga-count");
  const btnExemplo = document.getElementById("btn-exemplo");
  const btnAnalisar = document.getElementById("btn-analisar");
  const errorBox = document.getElementById("error-box");
  const errorMessage = document.getElementById("error-message");
  const loadingPanel = document.getElementById("loading-panel");
  const resultsSection = document.getElementById("results-section");

  const cargoAlvoBadge = document.getElementById("cargo-alvo-badge");
  const pontosFortesList = document.getElementById("pontos-fortes-list");
  const lacunasList = document.getElementById("lacunas-list");
  const booleanasList = document.getElementById("booleanas-list");

  const vagasCountBadge = document.getElementById("vagas-count-badge");
  const tracksGrid = document.getElementById("tracks-grid");

  const atsSheet = document.getElementById("ats-sheet");
  const btnCopiarCv = document.getElementById("btn-copiar-cv");
  const btnBaixarPdf = document.getElementById("btn-baixar-pdf");
  const btnBaixarDocx = document.getElementById("btn-baixar-docx");
  const toast = document.getElementById("toast");

  let selectedFile = null;
  let latestResumePlainText = "";
  let toastTimer = null;

  const SAMPLE_RESUME = `Mariana Oliveira Santos
São Paulo, SP | mariana.santos@email.com | (11) 99999-0000 | linkedin.com/in/mariana-oliveira

Resumo:
Desenvolvedora Back-end Júnior com 2 anos de experiência atuando no desenvolvimento de APIs REST em Python (Flask e FastAPI) e automação de rotinas com SQL.

Experiência Profissional:
Desenvolvedora Python Júnior — Loja Virtual Conecta (Mar/2024 - Atual)
- Desenvolvimento e manutenção de endpoints REST em Flask integrados a banco de dados PostgreSQL.
- Criação de testes automatizados com Pytest e documentação de rotas internas.
- Otimização de consultas SQL para relatórios diários de pedidos.

Estagiária de Desenvolvimento — TechSul Soluções (Fev/2023 - Fev/2024)
- Apoio na criação de scripts Python para importação de planilhas CSV.
- Versionamento de código com Git e GitHub em entregas quinzenais.

Formação Acadêmica:
Tecnólogo em Análise e Desenvolvimento de Sistemas — FATEC São Paulo (Concluído em 2023)

Habilidades Técnicas:
Python, Flask, FastAPI, PostgreSQL, SQL, Git, GitHub, Pytest, REST APIs, Docker básico.

Idiomas:
Português (Nativo), Inglês (Intermediário - leitura técnica e escrita).`;

  const SAMPLE_JOB = `Desenvolvedor(a) Back-end Python Júnior / Pleno
Requisitos:
- Experiência sólida com Python e frameworks web como Flask, Django ou FastAPI
- Construção e manutenção de APIs RESTful
- Experiência com bancos de dados relacionais (PostgreSQL ou MySQL) e otimização de queries SQL
- Conhecimento em testes automatizados (Pytest) e controle de versão Git
- Desejável vivência com Docker e integração contínua`;

  function showToast(msg) {
    toast.textContent = msg;
    toast.classList.add("visible");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => toast.classList.remove("visible"), 2600);
  }

  function updateCounts() {
    curriculoCount.textContent = `${curriculoInput.value.length} caracteres`;
    vagaCount.textContent = `${vagaInput.value.length} caracteres`;
  }

  curriculoInput.addEventListener("input", updateCounts);
  vagaInput.addEventListener("input", updateCounts);

  function formatFileSize(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function setSelectedFile(file) {
    if (!file) {
      selectedFile = null;
      arquivoInput.value = "";
      uploadDropzone.classList.remove("has-file");
      return;
    }

    const lowerName = file.name.toLowerCase();
    if (!lowerName.endsWith(".pdf") && !lowerName.endsWith(".docx")) {
      showError("Formato inválido. Selecione apenas arquivos .pdf ou .docx.");
      arquivoInput.value = "";
      return;
    }

    hideError();
    selectedFile = file;
    uploadFileName.textContent = file.name;
    uploadFileSize.textContent = formatFileSize(file.size);
    uploadDropzone.classList.add("has-file");
  }

  arquivoInput.addEventListener("change", () => {
    const file = arquivoInput.files && arquivoInput.files[0];
    if (file) {
      setSelectedFile(file);
    }
  });

  ["dragenter", "dragover"].forEach((evtName) => {
    uploadDropzone.addEventListener(evtName, (event) => {
      event.preventDefault();
      event.stopPropagation();
      uploadDropzone.classList.add("dragover");
    });
  });

  ["dragleave", "drop"].forEach((evtName) => {
    uploadDropzone.addEventListener(evtName, (event) => {
      event.preventDefault();
      event.stopPropagation();
      uploadDropzone.classList.remove("dragover");
    });
  });

  uploadDropzone.addEventListener("drop", (event) => {
    const files = event.dataTransfer && event.dataTransfer.files;
    if (files && files.length > 0) {
      setSelectedFile(files[0]);
    }
  });

  btnRemoverArquivo.addEventListener("click", (event) => {
    event.preventDefault();
    event.stopPropagation();
    setSelectedFile(null);
    showToast("Arquivo removido.");
  });

  btnExemplo.addEventListener("click", () => {
    setSelectedFile(null);
    pasteFallback.open = true;
    curriculoInput.value = SAMPLE_RESUME;
    vagaInput.value = SAMPLE_JOB;
    updateCounts();
    showToast("Exemplo preenchido! Clique no botão verde para testar.");
  });

  function showError(message) {
    errorMessage.textContent = message;
    errorBox.classList.add("visible");
  }

  function hideError() {
    errorMessage.textContent = "";
    errorBox.classList.remove("visible");
  }

  function escapeHtml(text) {
    const div = document.createElement("div");
    div.textContent = text;
    return div.innerHTML;
  }

  function copyToClipboard(text, successMsg) {
    if (!navigator.clipboard) {
      const textarea = document.createElement("textarea");
      textarea.value = text;
      document.body.appendChild(textarea);
      textarea.select();
      document.execCommand("copy");
      document.body.removeChild(textarea);
      showToast(successMsg);
      return;
    }
    navigator.clipboard.writeText(text).then(
      () => showToast(successMsg),
      () => showToast("Não foi possível copiar automaticamente.")
    );
  }

  function renderBulletList(container, items, emptyText) {
    container.innerHTML = "";
    if (!items || items.length === 0) {
      const li = document.createElement("li");
      li.textContent = emptyText;
      container.appendChild(li);
      return;
    }
    items.forEach((item) => {
      const li = document.createElement("li");
      li.textContent = item;
      container.appendChild(li);
    });
  }

  function renderBooleanStrings(strings) {
    booleanasList.innerHTML = "";
    if (!strings || strings.length === 0) {
      booleanasList.innerHTML = `<p style="margin:0;color:var(--text-muted);font-size:0.92rem;">Nenhuma string booleana gerada.</p>`;
      return;
    }

    strings.forEach((str) => {
      const row = document.createElement("div");
      row.className = "boolean-item";

      const code = document.createElement("code");
      code.className = "boolean-code";
      code.textContent = str;

      const copyBtn = document.createElement("button");
      copyBtn.type = "button";
      copyBtn.className = "btn btn-soft";
      copyBtn.textContent = "Copiar";
      copyBtn.addEventListener("click", () =>
        copyToClipboard(str, "String booleana copiada!")
      );

      row.appendChild(code);
      row.appendChild(copyBtn);
      booleanasList.appendChild(row);
    });
  }

  function buildPortalLinksForTrack(cargo, palavrasChave) {
    const keywords = Array.isArray(palavrasChave) ? palavrasChave.filter(Boolean) : [];
    const role = (cargo || "").trim();
    const linkedinQuery = [role, ...keywords.slice(0, 2)].filter(Boolean).join(" ") || role;
    const gupyQuery = role || keywords[0] || "";
    const indeedQuery = [role, ...keywords.slice(0, 2)].filter(Boolean).join(" ") || role;

    return {
      linkedinUrl: `https://www.linkedin.com/jobs/search/?keywords=${encodeURIComponent(linkedinQuery)}&location=Brasil`,
      gupyUrl: `https://portal.gupy.io/job-search/term=${encodeURIComponent(gupyQuery)}`,
      indeedUrl: `https://br.indeed.com/jobs?q=${encodeURIComponent(indeedQuery)}&l=Brasil`,
    };
  }

  function renderTracks(cargosCompativeis, diagnostico) {
    tracksGrid.innerHTML = "";
    let tracks = Array.isArray(cargosCompativeis) ? cargosCompativeis : [];

    if (tracks.length === 0 && diagnostico && diagnostico.cargo_alvo_sugerido) {
      tracks = [
        {
          cargo: diagnostico.cargo_alvo_sugerido,
          tipo_trilha: "Trilha Principal",
          motivo_compatibilidade:
            "Trilha principal identificada a partir das competências e experiências do seu currículo original.",
          palavras_chave: Array.isArray(diagnostico.palavras_chave_busca)
            ? diagnostico.palavras_chave_busca.slice(0, 4)
            : [],
        },
      ];
    }

    vagasCountBadge.textContent = `${tracks.length} ${tracks.length === 1 ? "trilha compatível" : "trilhas compatíveis"}`;

    if (tracks.length === 0) {
      tracksGrid.innerHTML = `
        <div class="track-card" style="grid-column: 1 / -1;">
          <p class="track-reason" style="margin:0;">
            Nenhuma trilha de cargo identificada para este currículo.
          </p>
        </div>
      `;
      return;
    }

    tracks.forEach((track, index) => {
      const isPrimary =
        index === 0 ||
        (track.tipo_trilha || "").toLowerCase().includes("principal");
      const card = document.createElement("article");
      card.className = `track-card ${isPrimary ? "is-primary" : "is-correlated"}`;

      const top = document.createElement("div");

      const badge = document.createElement("span");
      badge.className = isPrimary ? "badge-green" : "badge-pink";
      badge.textContent = track.tipo_trilha || (isPrimary ? "Trilha Principal" : "Trilha Correlata");

      const title = document.createElement("h3");
      title.className = "track-title";
      title.textContent = track.cargo || "Cargo compatível";

      const reason = document.createElement("p");
      reason.className = "track-reason";
      reason.textContent =
        track.motivo_compatibilidade ||
        "Compatível com competências e experiências do currículo original.";

      top.appendChild(badge);
      top.appendChild(title);
      top.appendChild(reason);

      const keywords = Array.isArray(track.palavras_chave)
        ? track.palavras_chave.filter(Boolean)
        : [];
      if (keywords.length > 0) {
        const kwWrap = document.createElement("div");
        kwWrap.className = "track-keywords";
        keywords.forEach((kw) => {
          const chip = document.createElement("span");
          chip.className = "track-kw-chip";
          chip.textContent = kw;
          kwWrap.appendChild(chip);
        });
        top.appendChild(kwWrap);
      }

      const links = buildPortalLinksForTrack(track.cargo, keywords);
      const actions = document.createElement("div");
      actions.className = "track-actions";

      const portals = [
        { label: "Buscar no LinkedIn", url: links.linkedinUrl },
        { label: "Buscar na Gupy", url: links.gupyUrl },
        { label: "Buscar no Indeed", url: links.indeedUrl },
      ];

      portals.forEach((portal) => {
        const a = document.createElement("a");
        a.href = portal.url;
        a.target = "_blank";
        a.rel = "noopener noreferrer";
        a.className = "btn-portal";
        a.innerHTML = `<span>${escapeHtml(portal.label)}</span><span aria-hidden="true">↗</span>`;
        actions.appendChild(a);
      });

      card.appendChild(top);
      card.appendChild(actions);
      tracksGrid.appendChild(card);
    });
  }

  function isSectionHeading(line) {
    const normalized = line
      .trim()
      .replace(/[:\-]+$/, "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .toUpperCase();

    const knownSections = new Set([
      "RESUMO PROFISSIONAL",
      "RESUMO",
      "EXPERIENCIA E PROJETOS",
      "EXPERIENCIA PROFISSIONAL",
      "EXPERIENCIA",
      "PROJETOS",
      "FORMACAO ACADEMICA",
      "FORMACAO",
      "EDUCACAO",
      "HABILIDADES TECNICAS",
      "HABILIDADES",
      "COMPETENCIAS TECNICAS",
      "IDIOMAS",
      "PROFESSIONAL SUMMARY",
      "SUMMARY",
      "EXPERIENCE",
      "WORK EXPERIENCE",
      "EXPERIENCE AND PROJECTS",
      "EDUCATION",
      "TECHNICAL SKILLS",
      "SKILLS",
      "LANGUAGES",
    ]);

    return knownSections.has(normalized);
  }

  function renderAtsResume(plainText) {
    latestResumePlainText = plainText || "";
    const lines = latestResumePlainText.split(/\r?\n/);

    const htmlParts = [];
    let seenFirstSection = false;
    let seenName = false;
    let inList = false;

    const closeListIfOpen = () => {
      if (inList) {
        htmlParts.push("</ul>");
        inList = false;
      }
    };

    lines.forEach((rawLine) => {
      const line = rawLine.trim();
      if (!line) {
        closeListIfOpen();
        return;
      }

      if (isSectionHeading(line)) {
        closeListIfOpen();
        seenFirstSection = true;
        htmlParts.push(`<h2>${escapeHtml(line.replace(/:$/, ""))}</h2>`);
        return;
      }

      if (!seenFirstSection) {
        if (!seenName) {
          seenName = true;
          htmlParts.push(`<h1>${escapeHtml(line)}</h1>`);
        } else {
          htmlParts.push(`<p class="ats-contact">${escapeHtml(line)}</p>`);
        }
        return;
      }

      if (/^[-•*]\s+/.test(line)) {
        if (!inList) {
          htmlParts.push("<ul>");
          inList = true;
        }
        const bulletContent = line.replace(/^[-•*]\s+/, "");
        htmlParts.push(`<li>${escapeHtml(bulletContent)}</li>`);
        return;
      }

      closeListIfOpen();

      // Highlight role/company/date lines slightly without breaking ATS simplicity
      if (line.includes("—") || line.includes("|") || /\(\d{4}|Atual/i.test(line)) {
        htmlParts.push(`<p class="ats-subheading">${escapeHtml(line)}</p>`);
      } else {
        htmlParts.push(`<p>${escapeHtml(line)}</p>`);
      }
    });

    closeListIfOpen();
    atsSheet.innerHTML = htmlParts.join("\n");
  }

  form.addEventListener("submit", async (event) => {
    event.preventDefault();
    hideError();

    const curriculoText = curriculoInput.value.trim();
    const vaga = vagaInput.value.trim();

    if (!selectedFile && curriculoText.length < 40) {
      showError("Envie um currículo em PDF/DOCX ou expanda a opção abaixo para colar o texto (mínimo de 40 caracteres).");
      return;
    }

    btnAnalisar.disabled = true;
    loadingPanel.classList.add("visible");
    resultsSection.classList.remove("visible");

    try {
      const formData = new FormData();
      if (selectedFile) {
        formData.append("arquivo", selectedFile);
      } else {
        formData.append("curriculo", curriculoText);
      }
      formData.append("vaga", vaga);

      const response = await fetch("/analisar", {
        method: "POST",
        body: formData,
      });

      const data = await response.json();
      if (!response.ok) {
        throw new Error(data.error || "Falha ao analisar o currículo.");
      }

      const diagnostico = data.diagnostico || {};
      cargoAlvoBadge.textContent = diagnostico.cargo_alvo_sugerido || "Perfil analisado";

      renderBulletList(
        pontosFortesList,
        diagnostico.pontos_fortes,
        "Nenhum ponto forte listado."
      );
      renderBulletList(
        lacunasList,
        diagnostico.lacunas_tecnicas,
        "Nenhuma lacuna técnica relevante identificada."
      );
      renderBooleanStrings(diagnostico.strings_booleanas);
      renderTracks(data.cargos_compativeis, diagnostico);
      renderAtsResume(data.curriculo_ats);

      resultsSection.classList.add("visible");
      resultsSection.scrollIntoView({ behavior: "smooth", block: "start" });
      showToast("Análise concluída com sucesso!");
    } catch (err) {
      console.error("Erro técnico na chamada /analisar:", err);
      showError(err.message || "Ocorreu um erro inesperado ao consultar o agente.");
    } finally {
      btnAnalisar.disabled = false;
      loadingPanel.classList.remove("visible");
    }
  });

  btnCopiarCv.addEventListener("click", () => {
    if (!latestResumePlainText) return;
    copyToClipboard(latestResumePlainText, "Currículo ATS copiado para a área de transferência!");
  });

  btnBaixarPdf.addEventListener("click", () => {
    if (!latestResumePlainText) {
      showToast("Gere seu currículo otimizado primeiro.");
      return;
    }

    if (typeof window.html2pdf === "function") {
      const options = {
        margin: [12, 12, 12, 12],
        filename: "curriculo-otimizado-ats.pdf",
        image: { type: "jpeg", quality: 0.98 },
        html2canvas: { scale: 2, useCORS: true, backgroundColor: "#ffffff" },
        jsPDF: { unit: "mm", format: "a4", orientation: "portrait" },
      };

      btnBaixarPdf.disabled = true;
      btnBaixarPdf.textContent = "Gerando PDF...";

      window
        .html2pdf()
        .set(options)
        .from(atsSheet)
        .save()
        .then(() => {
          showToast("PDF padrão ATS baixado!");
        })
        .catch(() => {
          window.print();
        })
        .finally(() => {
          btnBaixarPdf.disabled = false;
          btnBaixarPdf.textContent = "Baixar em PDF";
        });
    } else {
      window.print();
    }
  });

  btnBaixarDocx.addEventListener("click", async () => {
    if (!latestResumePlainText) {
      showToast("Gere seu currículo otimizado primeiro.");
      return;
    }

    btnBaixarDocx.disabled = true;
    btnBaixarDocx.textContent = "Gerando Word...";

    try {
      const response = await fetch("/baixar-docx", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ curriculo_ats: latestResumePlainText }),
      });

      if (!response.ok) {
        const errData = await response.json().catch(() => ({}));
        throw new Error(errData.error || "Falha ao gerar arquivo .docx.");
      }

      const blob = await response.blob();
      const url = window.URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = "curriculo-otimizado-ats.docx";
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      window.URL.revokeObjectURL(url);
      showToast("Arquivo Word (.docx) baixado!");
    } catch (err) {
      console.error("Erro ao baixar .docx:", err);
      showError(err.message || "Erro ao gerar o arquivo .docx.");
    } finally {
      btnBaixarDocx.disabled = false;
      btnBaixarDocx.textContent = "Baixar em Word (.docx)";
    }
  });
});
