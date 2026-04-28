import { db } from './db.js';
import { toast, openModal, el } from './utils.js';

/**
 * Função para importar dados de estoque a partir de um arquivo Excel
 * Esperado: arquivo com colunas: codigo, nome, categoria, unidade, estoque, minimo, local, notas
 */
export async function importFromExcel(file) {
    try {
        // Validar tipo de arquivo
        const validTypes = ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'application/vnd.ms-excel', 'text/csv'];
        if (!validTypes.some(type => file.type.includes(type)) && !file.name.endsWith('.xlsx') && !file.name.endsWith('.xls') && !file.name.endsWith('.csv')) {
            throw new Error('Por favor, selecione um arquivo Excel (.xlsx, .xls) ou CSV válido');
        }

        // Ler arquivo
        const arrayBuffer = await file.arrayBuffer();
        
        // Verificar se é CSV
        if (file.name.endsWith('.csv')) {
            return await parseCSV(new TextDecoder().decode(arrayBuffer));
        }

        // Usar SheetJS para Excel
        if (!window.XLSX) {
            throw new Error('Biblioteca XLSX não carregada. Recarregue a página e tente novamente.');
        }

        const workbook = window.XLSX.read(arrayBuffer, { type: 'array' });
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = window.XLSX.utils.sheet_to_json(worksheet);

        return jsonData;
    } catch (err) {
        throw new Error(`Erro ao ler arquivo: ${err.message}`);
    }
}

/**
 * Parse CSV simples
 */
function parseCSV(csvText) {
    const lines = csvText.split('\n').filter(line => line.trim());
    if (lines.length < 2) throw new Error('Arquivo CSV vazio ou inválido');

    const headers = lines[0].split(',').map(h => h.trim().toLowerCase());
    const data = [];

    for (let i = 1; i < lines.length; i++) {
        const values = lines[i].split(',').map(v => v.trim());
        const row = {};
        headers.forEach((header, idx) => {
            row[header] = values[idx] || '';
        });
        data.push(row);
    }

    return data;
}

/**
 * Validar e mapear dados importados para o formato do banco
 */
export function validateAndMapData(importedData) {
    const errors = [];
    const mappedData = [];

    importedData.forEach((row, idx) => {
        const lineNum = idx + 2; // +1 para header, +1 para 0-based index
        const mapped = {};

        // Mapear possíveis variações de nomes de coluna
        const code = row.codigo || row.code || row['Código'] || row['Code'] || '';
        const name = row.nome || row.name || row['Nome'] || row['Name'] || '';
        const category = row.categoria || row.category || row['Categoria'] || row['Category'] || '';
        const unit = row.unidade || row.unit || row['Unidade'] || row['Unit'] || '';
        const quantity = row.estoque || row.quantity || row.stock || row['Estoque'] || row['Quantity'] || '0';
        const minStock = row.minimo || row.min_stock || row['Mínimo'] || row['Min Stock'] || '0';
        const location = row.local || row.location || row['Local'] || row['Location'] || '';
        const notes = row.notas || row.notes || row['Notas'] || row['Notes'] || '';

        // Validações obrigatórias
        if (!code || !code.toString().trim()) {
            errors.push(`Linha ${lineNum}: Código é obrigatório`);
            return;
        }
        if (!name || !name.toString().trim()) {
            errors.push(`Linha ${lineNum}: Nome é obrigatório`);
            return;
        }

        // Mapear dados
        mapped.code = code.toString().trim();
        mapped.name = name.toString().trim();
        mapped.category = category.toString().trim();
        mapped.unit = unit.toString().trim();
        mapped.quantity = Math.max(0, Number(quantity) || 0);
        mapped.min_stock = Math.max(0, Number(minStock) || 0);
        mapped.location = location.toString().trim();
        mapped.notes = notes.toString().trim();
        mapped.created_at = new Date().toISOString();

        mappedData.push(mapped);
    });

    return { mappedData, errors };
}

/**
 * Processar importação com opções de conflito
 */
export async function processImport(mappedData, conflictMode = 'skip') {
    const results = {
        success: 0,
        skipped: 0,
        updated: 0,
        errors: []
    };

    for (const item of mappedData) {
        try {
            const existing = await db.getByIndex('materials', 'code', item.code);

            if (existing) {
                if (conflictMode === 'skip') {
                    results.skipped++;
                } else if (conflictMode === 'update') {
                    await db.put('materials', { ...existing, ...item, updated_at: new Date().toISOString() });
                    results.updated++;
                } else if (conflictMode === 'merge') {
                    // Mesclar: manter quantidade existente, atualizar outros campos
                    const merged = {
                        ...existing,
                        category: item.category || existing.category,
                        unit: item.unit || existing.unit,
                        min_stock: item.min_stock || existing.min_stock,
                        location: item.location || existing.location,
                        notes: item.notes || existing.notes,
                        updated_at: new Date().toISOString()
                    };
                    await db.put('materials', merged);
                    results.updated++;
                }
            } else {
                await db.add('materials', item);
                results.success++;
            }
        } catch (err) {
            results.errors.push(`${item.code}: ${err.message}`);
        }
    }

    return results;
}

/**
 * Abrir modal de importação com preview e opções
 */
export function openImportModal(onSuccess) {
    const container = el('div', { style: { display: 'flex', flexDirection: 'column', gap: '16px' } });

    // Zona de drag-and-drop
    const dropZone = el('div', {
        class: 'drop-zone',
        style: {
            border: '2px dashed var(--accent)',
            borderRadius: '8px',
            padding: '32px',
            textAlign: 'center',
            cursor: 'pointer',
            transition: 'background-color 0.2s',
            backgroundColor: 'var(--surface)'
        }
    }, [
        el('i', { 'data-lucide': 'upload-cloud', style: { fontSize: '32px', marginBottom: '12px', display: 'block', color: 'var(--accent)' } }),
        el('p', { style: { fontWeight: '500', marginBottom: '4px' } }, 'Arraste um arquivo Excel aqui'),
        el('p', { style: { fontSize: '13px', color: 'var(--ink-2)' } }, 'ou clique para selecionar (.xlsx, .xls, .csv)')
    ]);

    const fileInput = el('input', {
        type: 'file',
        accept: '.xlsx,.xls,.csv',
        style: { display: 'none' },
        onchange: (e) => handleFileSelect(e.target.files[0])
    });

    dropZone.addEventListener('click', () => fileInput.click());
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.style.backgroundColor = 'var(--accent-soft)';
    });
    dropZone.addEventListener('dragleave', () => {
        dropZone.style.backgroundColor = 'var(--surface)';
    });
    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.style.backgroundColor = 'var(--surface)';
        handleFileSelect(e.dataTransfer.files[0]);
    });

    container.appendChild(dropZone);
    container.appendChild(fileInput);

    // Opções de conflito
    const optionsDiv = el('div', { style: { display: 'flex', flexDirection: 'column', gap: '8px' } }, [
        el('label', { style: { fontWeight: '500', fontSize: '13px', color: 'var(--ink-2)' } }, 'Se o código já existe:'),
        el('label', { style: { display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer' } }, [
            el('input', { type: 'radio', name: 'conflict', value: 'skip', checked: true }),
            el('span', {}, 'Pular (não importar)')
        ]),
        el('label', { style: { display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer' } }, [
            el('input', { type: 'radio', name: 'conflict', value: 'update' }),
            el('span', {}, 'Substituir (sobrescrever tudo)')
        ]),
        el('label', { style: { display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer' } }, [
            el('input', { type: 'radio', name: 'conflict', value: 'merge' }),
            el('span', {}, 'Mesclar (atualizar apenas campos vazios)')
        ])
    ]);

    container.appendChild(optionsDiv);

    let selectedFile = null;
    let previewData = null;

    async function handleFileSelect(file) {
        if (!file) return;

        try {
            selectedFile = file;
            const imported = await importFromExcel(file);
            const { mappedData, errors } = validateAndMapData(imported);

            previewData = mappedData;

            // Mostrar preview
            const previewDiv = el('div', { style: { maxHeight: '300px', overflowY: 'auto', border: '1px solid var(--border)', borderRadius: '6px', padding: '12px' } });

            if (errors.length > 0) {
                const errorDiv = el('div', { style: { backgroundColor: 'var(--danger-soft)', color: 'var(--danger)', padding: '8px', borderRadius: '4px', marginBottom: '8px', fontSize: '13px' } });
                errorDiv.innerHTML = `<strong>Erros encontrados:</strong><br>${errors.join('<br>')}`;
                previewDiv.appendChild(errorDiv);
            }

            if (mappedData.length > 0) {
                const successDiv = el('div', { style: { backgroundColor: 'var(--accent-soft)', color: 'var(--accent)', padding: '8px', borderRadius: '4px', marginBottom: '8px', fontSize: '13px' } });
                successDiv.innerHTML = `<strong>Pronto para importar:</strong> ${mappedData.length} material(is)`;
                previewDiv.appendChild(successDiv);

                const table = el('table', { style: { width: '100%', fontSize: '12px', borderCollapse: 'collapse' } });
                table.innerHTML = `
                    <thead style="border-bottom: 1px solid var(--border);">
                        <tr>
                            <th style="text-align: left; padding: 4px;">Código</th>
                            <th style="text-align: left; padding: 4px;">Nome</th>
                            <th style="text-align: right; padding: 4px;">Estoque</th>
                        </tr>
                    </thead>
                    <tbody></tbody>
                `;
                const tbody = table.querySelector('tbody');
                mappedData.slice(0, 5).forEach(item => {
                    const tr = el('tr', { style: { borderBottom: '1px solid var(--border)' } });
                    tr.innerHTML = `
                        <td style="padding: 4px; font-family: monospace; font-size: 11px;">${escapeHtml(item.code)}</td>
                        <td style="padding: 4px;">${escapeHtml(item.name)}</td>
                        <td style="text-align: right; padding: 4px;">${item.quantity}</td>
                    `;
                    tbody.appendChild(tr);
                });

                if (mappedData.length > 5) {
                    const tr = el('tr');
                    tr.innerHTML = `<td colspan="3" style="padding: 4px; textAlign: center; color: var(--ink-2); fontSize: 12px;">... e mais ${mappedData.length - 5}</td>`;
                    tbody.appendChild(tr);
                }

                previewDiv.appendChild(table);
            }

            // Remover preview anterior se existir
            const oldPreview = container.querySelector('[data-preview]');
            if (oldPreview) oldPreview.remove();

            previewDiv.setAttribute('data-preview', 'true');
            container.appendChild(previewDiv);
        } catch (err) {
            toast({ type: 'error', title: 'Erro ao processar arquivo', message: err.message });
        }
    }

    const cancelBtn = el('button', { type: 'button', class: 'btn btn-ghost' }, 'Cancelar');
    const importBtn = el('button', { type: 'button', class: 'btn btn-primary', onclick: async () => {
        if (!previewData || previewData.length === 0) {
            return toast({ type: 'warn', title: 'Nenhum arquivo selecionado' });
        }

        const conflictMode = document.querySelector('input[name="conflict"]:checked')?.value || 'skip';
        const results = await processImport(previewData, conflictMode);

        close();

        // Mostrar resultados
        const msg = `Importação concluída!\n✓ Adicionados: ${results.success}\n⟳ Atualizados: ${results.updated}\n⊘ Pulados: ${results.skipped}${results.errors.length ? `\n✗ Erros: ${results.errors.length}` : ''}`;
        toast({ type: 'success', title: 'Importação realizada', message: msg });

        onSuccess && onSuccess();
    } }, 'Importar');

    const { close } = openModal({
        title: 'Importar estoque via Excel',
        body: container,
        footer: [cancelBtn, importBtn]
    });

    cancelBtn.addEventListener('click', close);
}

function escapeHtml(s) {
    return String(s ?? '').replace(/[&<>"']/g, c => ({
        '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    }[c]));
}
