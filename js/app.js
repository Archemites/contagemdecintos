const STORAGE_KEY = 'cinturados';
const CABECALHO = ['CA', 'NBR', 'Número', 'Condição', 'Data de Registro'];

let cinturados = [];

// Carregar dados do localStorage ao iniciar
function carregarDados() {
    const dados = localStorage.getItem(STORAGE_KEY);
    if (dados) {
        cinturados = JSON.parse(dados);
        atualizarTabela();
    }
}

// Salvar dados no localStorage
function salvarDados() {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(cinturados));
}

// Chave única usada para identificar duplicados (CA + NBR + Número)
function chaveDuplicata(c) {
    return `${c.ca}|${c.nbr}|${c.numero}`.trim().toLowerCase();
}

// ===== Abas (Registro / Lista Atual) =====
document.querySelectorAll('.tab-btn').forEach(botao => {
    botao.addEventListener('click', () => {
        document.querySelectorAll('.tab-btn').forEach(b => {
            b.classList.remove('active');
            b.setAttribute('aria-selected', 'false');
        });
        document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));

        botao.classList.add('active');
        botao.setAttribute('aria-selected', 'true');
        document.getElementById(`tab-${botao.dataset.tab}`).classList.add('active');
    });
});

// Atualiza o texto VÁLIDO/INVÁLIDO ao lado da checkbox em tempo real
document.getElementById('valido').addEventListener('change', function() {
    document.getElementById('condicaoLabel').textContent = this.checked ? 'VÁLIDO' : 'INVÁLIDO';
});

// Relógio do rodapé
function atualizarRelogio() {
    const agora = new Date();
    document.getElementById('clockDisplay').textContent = agora.toLocaleTimeString('pt-BR', { hour12: false });
}
setInterval(atualizarRelogio, 1000);
atualizarRelogio();

// Adicionar cinturão
document.getElementById('cinturaoForm').addEventListener('submit', function(e) {
    e.preventDefault();

    const ca = document.getElementById('ca').value.trim();
    const nbr = document.getElementById('nbr').value.trim();
    const numero = document.getElementById('numero').value.trim();
    const valido = document.getElementById('valido').checked;

    if (!ca || !nbr || !numero) {
        alert('Por favor, preencha todos os campos!');
        return;
    }

    const cinturao = {
        id: Date.now(),
        ca: ca,
        nbr: nbr,
        numero: numero,
        condicao: valido ? 'Válido' : 'Inválido',
        data: new Date().toLocaleDateString('pt-BR')
    };

    cinturados.push(cinturao);
    salvarDados();
    atualizarTabela();

    // Limpar formulário
    this.reset();
    document.getElementById('valido').checked = true;
    document.getElementById('condicaoLabel').textContent = 'VÁLIDO';
});

// Atualizar tabela
function atualizarTabela() {
    const tableWrapper = document.getElementById('tableWrapper');
    document.getElementById('totalCount').textContent = cinturados.length;

    if (cinturados.length === 0) {
        tableWrapper.innerHTML = '<div class="empty-message">// NENHUM REGISTRO ENCONTRADO //</div>';
        return;
    }

    let html = `
        <table>
            <thead>
                <tr>
                    <th>CA</th>
                    <th>NBR</th>
                    <th>Número</th>
                    <th>Condição</th>
                    <th>Data</th>
                    <th>Ação</th>
                </tr>
            </thead>
            <tbody>
    `;

    cinturados.forEach(c => {
        const statusClass = c.condicao === 'Válido' ? 'status-valid' : 'status-invalid';
        html += `
            <tr>
                <td data-label="CA">${c.ca}</td>
                <td data-label="NBR">${c.nbr}</td>
                <td data-label="Número">${c.numero}</td>
                <td data-label="Condição"><span class="status-badge ${statusClass}">${c.condicao}</span></td>
                <td data-label="Data">${c.data}</td>
                <td data-label="Ação"><button class="btn-delete" onclick="deletarCinturao(${c.id})">Del</button></td>
            </tr>
        `;
    });

    html += `
            </tbody>
        </table>
    `;

    tableWrapper.innerHTML = html;
}

// Deletar cinturão
function deletarCinturao(id) {
    if (confirm('Tem certeza que deseja deletar este cinturão?')) {
        cinturados = cinturados.filter(c => c.id !== id);
        salvarDados();
        atualizarTabela();
    }
}

// Exportar para Excel (.xlsx) com cabeçalho estilizado e colunas ajustadas ao conteúdo
async function exportarXLSX() {
    if (cinturados.length === 0) {
        alert('Nenhum cinturão para exportar!');
        return;
    }

    const livro = new ExcelJS.Workbook();
    const planilha = livro.addWorksheet('Cinturões');

    planilha.columns = CABECALHO.map(titulo => ({ header: titulo, key: titulo }));

    cinturados.forEach(c => {
        planilha.addRow([c.ca, c.nbr, c.numero, c.condicao, c.data]);
    });

    // Cabeçalho: fundo azul, texto branco em negrito, centralizado
    const linhaCabecalho = planilha.getRow(1);
    linhaCabecalho.eachCell(celula => {
        celula.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 12 };
        celula.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E5AA8' } };
        celula.alignment = { vertical: 'middle', horizontal: 'center' };
        celula.border = {
            top: { style: 'thin', color: { argb: 'FF0F3D75' } },
            bottom: { style: 'thin', color: { argb: 'FF0F3D75' } },
            left: { style: 'thin', color: { argb: 'FF0F3D75' } },
            right: { style: 'thin', color: { argb: 'FF0F3D75' } }
        };
    });
    linhaCabecalho.height = 22;

    // Corpo: bordas leves, centralizado, zebra listrado para leitura fácil
    for (let i = 2; i <= planilha.rowCount; i++) {
        const linha = planilha.getRow(i);
        linha.eachCell(celula => {
            celula.alignment = { vertical: 'middle', horizontal: 'center' };
            celula.border = {
                top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
                bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
                left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
                right: { style: 'thin', color: { argb: 'FFD9D9D9' } }
            };
            if (i % 2 === 0) {
                celula.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F6FB' } };
            }
        });
        linha.height = 18;
    }

    // Largura de cada coluna ajustada ao maior conteúdo (cabeçalho ou dados), sem precisar redimensionar depois
    planilha.columns.forEach((coluna, idx) => {
        let maiorTamanho = CABECALHO[idx].length;
        planilha.eachRow({ includeEmpty: false }, linha => {
            const valor = linha.getCell(idx + 1).value;
            const tamanho = valor ? String(valor).length : 0;
            if (tamanho > maiorTamanho) maiorTamanho = tamanho;
        });
        coluna.width = maiorTamanho + 4;
    });

    planilha.autoFilter = { from: 'A1', to: `${String.fromCharCode(65 + CABECALHO.length - 1)}1` };
    planilha.views = [{ state: 'frozen', ySplit: 1 }];

    const nomeArquivo = `cinturoes_${new Date().toLocaleDateString('pt-BR').replace(/\//g, '-')}.xlsx`;
    const buffer = await livro.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/octet-stream' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = nomeArquivo;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
}

// Importar de Excel (.xlsx) — só reconhece planilhas geradas por este sistema
function importarXLSX(event) {
    const arquivo = event.target.files[0];
    if (!arquivo) return;

    const leitor = new FileReader();

    leitor.onload = function(e) {
        try {
            const dados = new Uint8Array(e.target.result);
            const livro = XLSX.read(dados, { type: 'array' });
            const primeiraAba = livro.SheetNames[0];
            const planilha = livro.Sheets[primeiraAba];
            const linhas = XLSX.utils.sheet_to_json(planilha, { header: 1 });

            if (!linhas.length) {
                alert('A planilha está vazia.');
                return;
            }

            const cabecalhoLido = (linhas[0] || []).map(v => String(v).trim());
            const cabecalhoValido = CABECALHO.every((col, i) => cabecalhoLido[i] === col);

            if (!cabecalhoValido) {
                alert('Esta planilha não foi gerada por este sistema. Use apenas arquivos exportados pelo botão "Exportar Excel".');
                event.target.value = '';
                return;
            }

            const existentes = new Set(cinturados.map(chaveDuplicata));
            let adicionados = 0;

            for (let i = 1; i < linhas.length; i++) {
                const linha = linhas[i];
                if (!linha || linha.length === 0) continue;

                const [ca, nbr, numero, condicao, data] = linha;
                if (!ca || !nbr || !numero) continue;

                const candidato = {
                    ca: String(ca).trim(),
                    nbr: String(nbr).trim(),
                    numero: String(numero).trim(),
                    condicao: condicao === 'Válido' ? 'Válido' : 'Inválido',
                    data: data ? String(data).trim() : new Date().toLocaleDateString('pt-BR')
                };

                const chave = chaveDuplicata(candidato);
                if (existentes.has(chave)) continue;

                candidato.id = Date.now() + i;
                cinturados.push(candidato);
                existentes.add(chave);
                adicionados++;
            }

            salvarDados();
            atualizarTabela();
            alert(`Importação concluída: ${adicionados} cinturão(ões) novo(s) adicionado(s).`);
        } catch (err) {
            console.error(err);
            alert('Erro ao ler a planilha. Verifique se o arquivo é um .xlsx válido gerado por este sistema.');
        } finally {
            event.target.value = '';
        }
    };

    leitor.readAsArrayBuffer(arquivo);
}

// Limpar tudo
function limparTudo() {
    if (confirm('Tem certeza que deseja deletar TODOS os cinturões? Esta ação não pode ser desfeita!')) {
        cinturados = [];
        salvarDados();
        atualizarTabela();
    }
}

// Inicializar
carregarDados();
