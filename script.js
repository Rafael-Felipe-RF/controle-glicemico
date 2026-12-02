/**
 * Sistema de Controle Glicêmico - Dezembro
 * Gerenciamento de estado em LocalStorage, validação numérica estrita,
 * navegação por teclado e exportação/compartilhamento em Excel (.xlsx).
 */

(() => {
    'use strict';

    // =========================================================================
    // CONSTANTES E CONFIGURAÇÃO
    // =========================================================================
    const STORAGE_KEY = 'controle_glicemico_dezembro_v1';
    const TOTAL_DAYS = 31;
    const EXCEL_FILENAME = 'Controle_Glicemico_Dezembro.xlsx';

    // Mapeamento exato das colunas editáveis e seus cabeçalhos oficiais
    const COLUMNS = [
        { key: 'jejum', label: 'Jejum' },
        { key: 'antesAlmoco', label: 'A. Almoço' },
        { key: 'depoisAlmoco', label: 'D. Almoço' },
        { key: 'antesJantar', label: 'A. Jantar' },
        { key: 'depoisJantar', label: 'D. Jantar' }
    ];

    // Estado em memória
    let records = {};
    let toastTimer = null;

    // Referências do DOM
    const tableBody = document.getElementById('table-body');
    const filledDaysCountEl = document.getElementById('filled-days-count');
    const saveStatusEl = document.getElementById('save-status');
    const saveStatusTextEl = saveStatusEl.querySelector('.status-text');
    const btnClear = document.getElementById('btn-clear');
    const btnShareExcel = document.getElementById('btn-share-excel');
    const toastEl = document.getElementById('toast');

    // =========================================================================
    // INICIALIZAÇÃO
    // =========================================================================
    function init() {
        records = loadFromStorage();
        renderTable();
        updateSummaryAndHighlights();
        bindGlobalEvents();
    }

    // =========================================================================
    // ARMAZENAMENTO (LOCALSTORAGE) COM TRATAMENTO DE ERROS
    // =========================================================================
    function createEmptyDataStructure() {
        const emptyData = {};
        for (let day = 1; day <= TOTAL_DAYS; day++) {
            emptyData[day] = {
                jejum: '',
                antesAlmoco: '',
                depoisAlmoco: '',
                antesJantar: '',
                depoisJantar: ''
            };
        }
        return emptyData;
    }

    function loadFromStorage() {
        const baseData = createEmptyDataStructure();
        try {
            const raw = localStorage.getItem(STORAGE_KEY);
            if (!raw) return baseData;

            const parsed = JSON.parse(raw);
            if (typeof parsed !== 'object' || parsed === null) return baseData;

            // Mescla garantindo integridade estrutural de todos os 31 dias
            for (let day = 1; day <= TOTAL_DAYS; day++) {
                if (parsed[day]) {
                    COLUMNS.forEach(col => {
                        const val = parsed[day][col.key];
                        // Sanitiza na leitura para assegurar apenas inteiros válidos
                        baseData[day][col.key] = sanitizeIntegerString(String(val ?? ''));
                    });
                }
            }
            return baseData;
        } catch (error) {
            console.error('Erro ao ler dados do LocalStorage:', error);
            showToast('Aviso: Não foi possível recuperar dados anteriores.');
            return baseData;
        }
    }

    function saveToStorage() {
        setSaveIndicator('saving', 'Salvando...');
        try {
            localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
            setTimeout(() => {
                setSaveIndicator('saved', 'Salvo');
            }, 180);
        } catch (error) {
            console.error('Erro ao salvar no LocalStorage:', error);
            setSaveIndicator('error', 'Erro ao salvar');
            showToast('Erro ao salvar os dados no navegador. Verifique o espaço disponível.');
        }
    }

    function setSaveIndicator(state, text) {
        saveStatusEl.classList.remove('saving', 'error');
        if (state === 'saving') saveStatusEl.classList.add('saving');
        if (state === 'error') saveStatusEl.classList.add('error');
        saveStatusTextEl.textContent = text;
    }

    // =========================================================================
    // RENDERIZAÇÃO DA TABELA (31 DIAS x 6 COLUNAS)
    // =========================================================================
    function renderTable() {
        const fragment = document.createDocumentFragment();
        let tabIndexCounter = 1;

        for (let day = 1; day <= TOTAL_DAYS; day++) {
            const tr = document.createElement('tr');
            tr.dataset.day = String(day);

            // Coluna 1: Dia (1 a 31)
            const tdDay = document.createElement('td');
            tdDay.className = 'cell-day';
            tdDay.textContent = String(day);
            tr.appendChild(tdDay);

            // Colunas 2 a 6: Campos editáveis de glicemia
            COLUMNS.forEach((col, colIdx) => {
                const td = document.createElement('td');
                const input = document.createElement('input');

                // Atributos otimizados para teclado numérico puro em Android e iOS
                input.type = 'text';
                input.inputMode = 'numeric';
                input.pattern = '[0-9]*';
                input.maxLength = 3;
                input.autocomplete = 'off';
                input.className = 'glucose-input';
                input.placeholder = '—';
                input.tabIndex = tabIndexCounter++;

                // Acessibilidade
                input.setAttribute('aria-label', `Dia ${day}, ${col.label}`);
                input.dataset.day = String(day);
                input.dataset.col = col.key;
                input.dataset.colIndex = String(colIdx);

                // Valor recuperado do LocalStorage
                const savedValue = records[day][col.key];
                input.value = savedValue;
                if (savedValue !== '') {
                    input.classList.add('is-filled');
                }

                // Eventos individuais do campo
                input.addEventListener('input', handleInput);
                input.addEventListener('keydown', handleKeyDown);
                input.addEventListener('focus', handleFocus);

                td.appendChild(input);
                tr.appendChild(td);
            });

            fragment.appendChild(tr);
        }

        tableBody.innerHTML = '';
        tableBody.appendChild(fragment);
    }

    // =========================================================================
    // VALIDAÇÃO, NAVEGAÇÃO E EVENTOS DOS CAMPOS
    // =========================================================================
    function sanitizeIntegerString(value) {
        // Remove qualquer caractere que não seja dígito (bloqueia letras, sinais negativos, pontos, espaços)
        const digitsOnly = value.replace(/\D/g, '');
        // Limita estritamente a 3 dígitos (ex: 0 a 999)
        return digitsOnly.slice(0, 3);
    }

    function handleInput(event) {
        const input = event.target;
        const cleanValue = sanitizeIntegerString(input.value);

        // Atualiza o input caso o usuário tenha colado ou digitado caracteres inválidos
        if (input.value !== cleanValue) {
            input.value = cleanValue;
        }

        const day = Number(input.dataset.day);
        const colKey = input.dataset.col;

        // Atualiza estilo visual do campo
        input.classList.toggle('is-filled', cleanValue !== '');

        // Atualiza estado e persiste automaticamente
        records[day][colKey] = cleanValue;
        saveToStorage();
        updateRowAndSummary(day);
    }

    function handleKeyDown(event) {
        // Bloqueia teclas de sinal ou decimais explicitamente
        if (['-', '+', '.', ',', 'e', 'E'].includes(event.key)) {
            event.preventDefault();
            return;
        }

        // Ao pressionar Enter, avança automaticamente para o próximo campo de glicemia
        if (event.key === 'Enter') {
            event.preventDefault();
            focusNextInput(event.target);
        }
    }

    function handleFocus(event) {
        // Seleciona o conteúdo ao focar para facilitar edição rápida
        const input = event.target;
        requestAnimationFrame(() => {
            if (input.value) {
                input.select();
            }
        });
    }

    function focusNextInput(currentInput) {
        const allInputs = Array.from(tableBody.querySelectorAll('.glucose-input'));
        const currentIndex = allInputs.indexOf(currentInput);

        if (currentIndex > -1 && currentIndex < allInputs.length - 1) {
            const nextInput = allInputs[currentIndex + 1];
            nextInput.focus();
            nextInput.scrollIntoView({ behavior: 'smooth', block: 'center' });
        } else {
            // Último campo do dia 31: remove o foco para fechar o teclado virtual no celular
            currentInput.blur();
            showToast('Último registro do mês alcançado!');
        }
    }

    // =========================================================================
    // DESTAQUE VISUAL DE LINHAS E RESUMO
    // =========================================================================
    function updateRowAndSummary(day) {
        const row = tableBody.querySelector(`tr[data-day="${day}"]`);
        if (row) {
            const hasData = COLUMNS.some(col => records[day][col.key] !== '');
            row.classList.toggle('day-has-data', hasData);
        }
        updateFilledDaysCounter();
    }

    function updateSummaryAndHighlights() {
        for (let day = 1; day <= TOTAL_DAYS; day++) {
            const row = tableBody.querySelector(`tr[data-day="${day}"]`);
            if (row) {
                const hasData = COLUMNS.some(col => records[day][col.key] !== '');
                row.classList.toggle('day-has-data', hasData);
            }
        }
        updateFilledDaysCounter();
    }

    function updateFilledDaysCounter() {
        let count = 0;
        for (let day = 1; day <= TOTAL_DAYS; day++) {
            const hasData = COLUMNS.some(col => records[day][col.key] !== '');
            if (hasData) count++;
        }
        filledDaysCountEl.textContent = String(count);
    }

    // =========================================================================
    // LIMPAR REGISTROS COM CONFIRMAÇÃO
    // =========================================================================
    function bindGlobalEvents() {
        btnClear.addEventListener('click', handleClearRecords);
        btnShareExcel.addEventListener('click', handleExportAndShareExcel);
    }

    function handleClearRecords() {
        const confirmed = window.confirm(
            'Tem certeza que deseja apagar TODOS os registros glicêmicos de dezembro?\n\nEsta ação não pode ser desfeita.'
        );

        if (!confirmed) return;

        try {
            records = createEmptyDataStructure();
            localStorage.removeItem(STORAGE_KEY);
            renderTable();
            updateSummaryAndHighlights();
            setSaveIndicator('saved', 'Limpo');
            showToast('Todos os registros foram apagados com sucesso.');
        } catch (error) {
            console.error('Erro ao limpar registros:', error);
            showToast('Ocorreu um erro ao limpar os registros.');
        }
    }

    // =========================================================================
    // EXPORTAÇÃO E COMPARTILHAMENTO EM EXCEL (.XLSX)
    // =========================================================================
    async function handleExportAndShareExcel() {
        try {
            // Verifica se a biblioteca SheetJS foi carregada corretamente
            if (typeof XLSX === 'undefined') {
                throw new Error('A biblioteca de geração de Excel (SheetJS) não foi carregada. Verifique sua conexão com a internet.');
            }

            // Monta a matriz de dados preservando os cabeçalhos exatos e os valores
            const worksheetData = [
                ['Dia', 'Jejum', 'A. Almoço', 'D. Almoço', 'A. Jantar', 'D. Jantar']
            ];

            for (let day = 1; day <= TOTAL_DAYS; day++) {
                const dayRecord = records[day];
                worksheetData.push([
                    day,
                    dayRecord.jejum !== '' ? Number(dayRecord.jejum) : '',
                    dayRecord.antesAlmoco !== '' ? Number(dayRecord.antesAlmoco) : '',
                    dayRecord.depoisAlmoco !== '' ? Number(dayRecord.depoisAlmoco) : '',
                    dayRecord.antesJantar !== '' ? Number(dayRecord.antesJantar) : '',
                    dayRecord.depoisJantar !== '' ? Number(dayRecord.depoisJantar) : ''
                ]);
            }

            // Cria a planilha e o livro Excel
            const worksheet = XLSX.utils.aoa_to_sheet(worksheetData);

            // Define larguras confortáveis para as colunas no Excel
            worksheet['!cols'] = [
                { wch: 8 },  // Dia
                { wch: 12 }, // Jejum
                { wch: 14 }, // A. Almoço
                { wch: 14 }, // D. Almoço
                { wch: 14 }, // A. Jantar
                { wch: 14 }  // D. Jantar
            ];

            const workbook = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(workbook, worksheet, 'Dezembro');

            // Gera o buffer binário do arquivo .xlsx
            const excelBuffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
            const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
            const blob = new Blob([excelBuffer], { type: mimeType });
            const file = new File([blob], EXCEL_FILENAME, { type: mimeType });

            // Tenta compartilhar via Web Share API (ideal para WhatsApp/E-mail no celular)
            if (navigator.canShare && navigator.canShare({ files: [file] })) {
                try {
                    await navigator.share({
                        title: 'Controle Glicêmico - Dezembro',
                        text: 'Segue a planilha atualizada do Controle Glicêmico de Dezembro.',
                        files: [file]
                    });
                    showToast('Planilha compartilhada com sucesso!');
                    return;
                } catch (shareError) {
                    // Se o usuário cancelou a janela de compartilhamento, não faz download forçado
                    if (shareError.name === 'AbortError') {
                        return;
                    }
                    // Para outros erros de compartilhamento, prossegue para o download automático
                    console.warn('Falha no compartilhamento nativo, iniciando download:', shareError);
                }
            }

            // Fallback automático: Download direto do arquivo Excel
            downloadBlob(blob, EXCEL_FILENAME);
            showToast('Download da planilha iniciado!');

        } catch (error) {
            console.error('Erro na exportação do Excel:', error);
            showToast(`Erro ao gerar planilha: ${error.message}`);
        }
    }

    function downloadBlob(blob, filename) {
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = filename;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    // =========================================================================
    // UTILITÁRIO DE NOTIFICAÇÃO (TOAST)
    // =========================================================================
    function showToast(message) {
        toastEl.textContent = message;
        toastEl.classList.add('show');

        clearTimeout(toastTimer);
        toastTimer = setTimeout(() => {
            toastEl.classList.remove('show');
        }, 3200);
    }

    // Inicializa quando o DOM estiver pronto
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }
})();