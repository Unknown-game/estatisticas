const steps = document.querySelectorAll(".step");
const sections = document.querySelectorAll(".step-section");
const fileInput = document.getElementById("fileInput");
const uploadArea = document.getElementById("uploadArea");
const confirmUploadBtn = document.getElementById("confirmUploadBtn");
const fileInfo = document.getElementById("fileInfo");
const showTableBtn = document.getElementById("showTableBtn");

let dadosPlanilha = [];
let colunasPlanilha = [];

function mudarEtapa(etapa) {
    steps.forEach((s, i) => s.classList.toggle("active", i === etapa));
    sections.forEach((sec, i) => sec.classList.toggle("active", i === etapa));
}

function converterValor(valor) {
    if (typeof valor !== 'string') valor = String(valor);
    valor = valor.trim();
    const match = valor.match(/([\d,.]+)\s*(mi|m|k|K)?/i);
    if (!match) return valor;
    let numero = match[1].replace(",", ".");
    numero = parseFloat(numero);
    if (isNaN(numero)) return valor;
    if (match[2]) return numero * 1000;
    return numero;
}

function mostrarArquivo(arquivo) {
    if (!arquivo) return;
    fileInfo.innerHTML = `
        <i class="fas fa-file-alt"></i>
        <span>${arquivo.name} (${(arquivo.size/1024).toFixed(1)} KB)</span>
    `;
    fileInfo.style.display = "flex";
    confirmUploadBtn.disabled = false;
}

fileInput.addEventListener("change", function(e) {
    mostrarArquivo(e.target.files[0]);
});

confirmUploadBtn.addEventListener("click", function() {
    const arquivo = fileInput.files[0];
    if (!arquivo) return;

    const leitor = new FileReader();
    leitor.onload = function(ev) {
        try {
            const isCSV = arquivo.name.endsWith('.csv');
            if (isCSV) {
                const texto = ev.target.result;
                const linhas = texto.split("\n").filter(l => l.trim() !== '');
                colunasPlanilha = linhas[1].split(",").map(c => c.trim());
                dadosPlanilha = linhas.slice(2).map(linha => {
                    return linha.split(",").map(valor => {
                        return converterValor(valor.trim().replace(/"/g, ''));
                    });
                });
            } else {
                const data = new Uint8Array(ev.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                colunasPlanilha = jsonData[1] || [];
                dadosPlanilha = jsonData.slice(2).map(row => {
                    return colunasPlanilha.map((_, i) => converterValor(row[i]));
                });
            }

            const metricasContainer = document.getElementById("metricas-container");
            metricasContainer.innerHTML = colunasPlanilha.map((col, i) => {
                const isNumerica = dadosPlanilha.some(row => typeof row[i] === 'number');
                if (!isNumerica) return '';
                
                const exemplos = [];
                for (let j = 0; j < Math.min(3, dadosPlanilha.length); j++) {
                    if (typeof dadosPlanilha[j][i] === 'number') {
                        exemplos.push(dadosPlanilha[j][i]);
                    }
                }
                
                return `
                    <div class="metric-card">
                        <h3>${col}</h3>
                        ${exemplos.length > 0 ? `<p class="exemplos">Dados de exemplo: ${exemplos.join(", ")}${exemplos.length < dadosPlanilha.length ? "..." : ""}</p>` : ""}
                        <div class="metric-options">
                            <label class="metric-option">
                                <input type="checkbox" value="media-${i}">
                                <span>Média</span>
                            </label>
                            <label class="metric-option">
                                <input type="checkbox" value="mediana-${i}">
                                <span>Mediana</span>
                            </label>
                            <label class="metric-option">
                                <input type="checkbox" value="moda-${i}">
                                <span>Moda</span>
                            </label>
                            <label class="metric-option">
                                <input type="checkbox" value="desvio-${i}">
                                <span>Desvio Padrão</span>
                            </label>
                            <label class="metric-option">
                                <input type="checkbox" value="min-${i}">
                                <span>Mínimo</span>
                            </label>
                            <label class="metric-option">
                                <input type="checkbox" value="max-${i}">
                                <span>Máximo</span>
                            </label>
                            <label class="metric-option">
                                <input type="checkbox" value="soma-${i}">
                                <span>Soma</span>
                            </label>
                        </div>
                    </div>
                `;
            }).join('');
            mudarEtapa(1);
        } catch (error) {
            alert("Erro ao processar arquivo. Verifique o formato.");
            console.error(error);
        }
    };
    if (arquivo.name.endsWith('.csv')) {
        leitor.readAsText(arquivo);
    } else {
        leitor.readAsArrayBuffer(arquivo);
    }
});

document.getElementById("selectAll").addEventListener("click", () => {
    document.querySelectorAll("#metricas-container input").forEach(cb => cb.checked = true);
});
document.getElementById("clearAll").addEventListener("click", () => {
    document.querySelectorAll("#metricas-container input").forEach(cb => cb.checked = false);
});

document.getElementById("calculateMetrics").addEventListener("click", function() {
    const checks = document.querySelectorAll("#metricas-container input:checked");
    if (checks.length === 0) {
        alert("Selecione pelo menos uma métrica");
        return;
    }

    // Agrupar métricas por coluna
    const metricasPorColuna = {};
    checks.forEach(check => {
        const [tipo, idx] = check.value.split("-");
        const coluna = colunasPlanilha[idx];
        if (!metricasPorColuna[coluna]) {
            metricasPorColuna[coluna] = [];
        }
        metricasPorColuna[coluna].push(tipo);
    });

    // Calcular resultados
    let resultadosHTML = `
        <h2><i class="fas fa-chart-pie"></i> Resultados da Análise</h2>
        <p class="resumo">Estatísticas calculadas para ${Object.keys(metricasPorColuna).length} coluna(s)</p>
    `;

    for (const coluna in metricasPorColuna) {
        const idx = colunasPlanilha.indexOf(coluna);
        const valores = dadosPlanilha.map(r => r[idx]).filter(v => typeof v === 'number');
        
        if (valores.length === 0) {
            resultadosHTML += `
                <div class="resultado-coluna">
                    <h3>${coluna}</h3>
                    <p class="sem-dados">Sem valores numéricos para cálculo</p>
                </div>
            `;
            continue;
        }

        resultadosHTML += `
            <div class="resultado-coluna">
                <h3>${coluna}</h3>
                <div class="metricas-lista">
        `;

        metricasPorColuna[coluna].forEach(tipo => {
            let resultado;
            switch (tipo) {
                case "media":
                    resultado = (valores.reduce((a,b) => a+b, 0) / valores.length).toFixed(2);
                    resultado = formatarNumero(resultado);
                    resultadosHTML += `
                        <div class="metrica-item">
                            <span class="metrica-nome">Média</span>
                            <span class="metrica-valor">${resultado}</span>
                        </div>
                    `;
                    break;
                case "mediana":
                    valores.sort((a,b) => a-b);
                    const meio = Math.floor(valores.length / 2);
                    resultado = valores.length % 2 ? valores[meio] : ((valores[meio-1] + valores[meio]) / 2).toFixed(2);
                    resultado = formatarNumero(resultado);
                    resultadosHTML += `
                        <div class="metrica-item">
                            <span class="metrica-nome">Mediana</span>
                            <span class="metrica-valor">${resultado}</span>
                        </div>
                    `;
                    break;
                case "moda":
                    const freq = {};
                    valores.forEach(v => freq[v] = (freq[v] || 0) + 1);
                    const max = Math.max(...Object.values(freq));
                    resultado = Object.keys(freq).filter(k => freq[k] === max).join(", ");
                    resultado = formatarNumero(resultado);
                    resultadosHTML += `
                        <div class="metrica-item">
                            <span class="metrica-nome">Moda</span>
                            <span class="metrica-valor">${resultado}</span>
                        </div>
                    `;
                    break;
                case "desvio":
                    const media = valores.reduce((a,b) => a+b, 0) / valores.length;
                    resultado = Math.sqrt(valores.reduce((a,b) => a + Math.pow(b-media, 2), 0) / valores.length).toFixed(2);
                    resultado = formatarNumero(resultado);
                    resultadosHTML += `
                        <div class="metrica-item">
                            <span class="metrica-nome">Desvio Padrão</span>
                            <span class="metrica-valor">${resultado}</span>
                        </div>
                    `;
                    break;
                case "min":
                    resultado = Math.min(...valores);
                    resultado = formatarNumero(resultado);
                    resultadosHTML += `
                        <div class="metrica-item">
                            <span class="metrica-nome">Valor Mínimo</span>
                            <span class="metrica-valor">${resultado}</span>
                        </div>
                    `;
                    break;
                case "max":
                    resultado = Math.max(...valores);
                    resultado = formatarNumero(resultado);
                    resultadosHTML += `
                        <div class="metrica-item">
                            <span class="metrica-nome">Valor Máximo</span>
                            <span class="metrica-valor">${resultado}</span>
                        </div>
                    `;
                    break;
                case "soma":
                    resultado = valores.reduce((a,b) => a+b, 0);
                    resultado = formatarNumero(resultado);
                    resultadosHTML += `
                        <div class="metrica-item">
                            <span class="metrica-nome">Soma Total</span>
                            <span class="metrica-valor">${resultado}</span>
                        </div>
                    `;
                    break;
            }
        });

        resultadosHTML += `
                </div>
            </div>
        `;
    }

    document.getElementById("resultados-container").innerHTML = resultadosHTML;
    mudarEtapa(2);
});

// Função para formatar números com separadores de milhar
function formatarNumero(numero) {
    if (isNaN(numero)) return numero;
    return numero.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
}

document.getElementById("back-to-upload").addEventListener("click", () => mudarEtapa(0));
document.getElementById("back-to-metricas").addEventListener("click", () => mudarEtapa(1));

uploadArea.addEventListener("dragover", e => {
    e.preventDefault();
    uploadArea.style.borderColor = "#4361ee";
});
uploadArea.addEventListener("dragleave", () => {
    uploadArea.style.borderColor = "#adb5bd";
});
uploadArea.addEventListener("drop", e => {
    e.preventDefault();
    uploadArea.style.borderColor = "#adb5bd";
    fileInput.files = e.dataTransfer.files;
    mostrarArquivo(fileInput.files[0]);
    const event = new Event('change');
    fileInput.dispatchEvent(event);
});

showTableBtn.addEventListener("click", () => {
    if (!colunasPlanilha.length || !dadosPlanilha.length) {
        alert("Nenhum dado disponível para mostrar.");
        return;
    }
    const thead = document.getElementById("tabela-head");
    const tbody = document.getElementById("tabela-body");

    thead.innerHTML = "<tr>" + colunasPlanilha.map(c => `<th>${c}</th>`).join("") + "</tr>";

    tbody.innerHTML = dadosPlanilha.map(row => {
        return "<tr>" + row.map(v => `<td>${v !== undefined ? v : ""}</td>`).join("") + "</tr>";
    }).join("");

    document.getElementById("tabela-container").style.display = "block";

    if (!$.fn.DataTable.isDataTable("#dadosTabela")) {
        $("#dadosTabela").DataTable();
    }
});