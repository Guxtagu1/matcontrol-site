import { db, registerMovement } from '../db.js';
import { getSession } from '../auth.js';
import { el, refreshIcons, toast, openModal, confirm, formatNumber, exportCSV } from '../utils.js';
import { openImportModal } from '../import.js';

export async function render(root) {
    const session = getSession();
    let materials = await db.getAll('materials');
    let filter = '';

    root.innerHTML = '';
    root.appendChild(el('div', { class: 'page-head' }, [
        el('div', {}, [
            el('h1', { class: 'page-title' }, 'Materiais'),
            el('p', { class: 'page-sub' }, 'Cadastro de SKUs, estoque atual e geração de QR Code.'),
        ]),
        el('div', { class: 'page-actions' }, [
            el('button', { class: 'btn btn-outline', 'data-testid': 'btn-export-materials', onclick: () => doExport(materials) }, [el('i', { 'data-lucide': 'download' }), el('span', {}, 'Exportar CSV')]),
            el('button', { class: 'btn btn-outline', 'data-testid': 'btn-import-materials', onclick: () => openImportModal(refresh) }, [el('i', { 'data-lucide': 'upload' }), el('span', {}, 'Importar Excel')]),
            el('button', { class: 'btn btn-primary', 'data-testid': 'btn-new-material', onclick: () => openMaterialForm({}, refresh) }, [el('i', { 'data-lucide': 'plus' }), el('span', {}, 'Novo material')]),
        ]),
    ]));

    const card = el('div', { class: 'card' });
    const filters = el('div', { class: 'filters' }, [
        el('div', { class: 'search-input' }, [
            el('i', { 'data-lucide': 'search' }),
            el('input', { type: 'search', placeholder: 'Buscar por código, nome ou categoria...', 'data-testid': 'materials-search', oninput: (e) => { filter = e.target.value.toLowerCase(); renderTable(); } }),
        ]),
    ]);
    const tableWrap = el('div', { class: 'table-wrap' });
    card.append(filters, tableWrap);
    root.appendChild(card);

    function renderTable() {
        const filtered = !filter ? materials : materials.filter(m =>
            (m.code || '').toLowerCase().includes(filter) ||
            (m.name || '').toLowerCase().includes(filter) ||
            (m.category || '').toLowerCase().includes(filter)
        );
        tableWrap.innerHTML = '';
        if (!filtered.length) {
            tableWrap.appendChild(el('div', { class: 'empty' }, [
                el('i', { 'data-lucide': 'package-search' }),
                el('h4', {}, materials.length ? 'Nenhum resultado' : 'Nenhum material cadastrado'),
                el('p', {}, materials.length ? 'Ajuste sua busca.' : 'Clique em "Novo material" para começar.'),
            ]));
            refreshIcons();
            return;
        }

        const table = el('table', { class: 'table' });
        table.innerHTML = `
            <thead><tr>
                <th>Código</th><th>Nome</th><th>Categoria</th><th>Local</th>
                <th class="num">Estoque</th><th class="num">Mín.</th><th></th>
            </tr></thead>
            <tbody></tbody>
        `;
        const tbody = table.querySelector('tbody');
        filtered.forEach(m => {
            const low = (m.quantity || 0) <= (m.min_stock || 0);
            const tr = el('tr', { 'data-testid': `material-row-${m.id}` }, []);
            tr.innerHTML = `
                <td><code class="mono" style="font-size:12px">${escapeHtml(m.code)}</code></td>
                <td><strong style="font-weight:500">${escapeHtml(m.name)}</strong></td>
                <td><span style="color:var(--ink-2);font-size:13px">${escapeHtml(m.category || '—')}</span></td>
                <td><span style="color:var(--ink-2);font-size:13px">${escapeHtml(m.location || '—')}</span></td>
                <td class="num"><strong>${formatNumber(m.quantity || 0)}</strong> ${m.unit ? `<span style="color:var(--ink-3);font-size:11px">${escapeHtml(m.unit)}</span>` : ''} ${low ? '<span class="badge-pill warn" style="margin-left:6px">baixo</span>' : ''}</td>
                <td class="num">${formatNumber(m.min_stock || 0)}</td>
                <td class="actions-cell"></td>
            `;
            const actCell = tr.querySelector('.actions-cell');
            const qrBtn = el('button', { class: 'icon-btn', 'aria-label': 'Ver QR', 'data-testid': `qr-${m.id}`, onclick: () => showQR(m) }, el('i', { 'data-lucide': 'qr-code' }));
            const editBtn = el('button', { class: 'icon-btn', 'aria-label': 'Editar', 'data-testid': `edit-${m.id}`, onclick: () => openMaterialForm(m, refresh) }, el('i', { 'data-lucide': 'pencil' }));
            const delBtn = el('button', { class: 'icon-btn', 'aria-label': 'Excluir', 'data-testid': `del-${m.id}`, onclick: () => doDelete(m) }, el('i', { 'data-lucide': 'trash-2' }));
            actCell.append(qrBtn, editBtn, delBtn);
            tbody.appendChild(tr);
        });
        tableWrap.appendChild(table);
        refreshIcons();
    }

    async function refresh() { materials = await db.getAll('materials'); renderTable(); }

    async function doDelete(m) {
        const ok = await confirm({ title: 'Excluir material?', message: `Esta ação não pode ser desfeita. "${m.name}" e suas movimentações relacionadas serão removidas.`, danger: true, confirmText: 'Excluir' });
        if (!ok) return;
        await db.delete('materials', m.id);
        toast({ type: 'success', title: 'Material excluído' });
        refresh();
    }

    function doExport(rows) {
        if (!rows.length) return toast({ type: 'warn', title: 'Nada para exportar' });
        exportCSV('materiais.csv', rows.map(m => ({
            codigo: m.code, nome: m.name, categoria: m.category || '', unidade: m.unit || '',
            estoque: m.quantity || 0, minimo: m.min_stock || 0, local: m.location || '', notas: m.notes || '',
        })));
    }

    renderTable();
}

function escapeHtml(s) { return String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

function openMaterialForm(initial, onSaved) {
    const isEdit = !!initial.id;
    const form = el('form', { class: 'modal-body', style: { padding: '0' }, onsubmit: async (e) => {
        e.preventDefault();
        const data = Object.fromEntries(new FormData(form).entries());
        data.quantity = Number(data.quantity || 0);
        data.min_stock = Number(data.min_stock || 0);
        if (!data.code || !data.name) return toast({ type: 'error', title: 'Preencha código e nome' });
        try {
            const dup = await db.getByIndex('materials', 'code', data.code);
            if (dup && (!isEdit || dup.id !== initial.id)) {
                return toast({ type: 'error', title: 'Código já existe', message: 'Use um código único.' });
            }
            if (isEdit) {
                await db.put('materials', { ...initial, ...data });
                toast({ type: 'success', title: 'Material atualizado' });
            } else {
                await db.add('materials', { ...data, created_at: new Date().toISOString() });
                toast({ type: 'success', title: 'Material cadastrado' });
            }
            close();
            onSaved && onSaved();
        } catch (err) {
            toast({ type: 'error', title: 'Erro', message: err.message });
        }
    } }, [
        el('label', { class: 'field' }, [el('span', {}, 'Código *'), el('input', { name: 'code', required: true, value: initial.code || '', 'data-testid': 'mat-code' })]),
        el('label', { class: 'field' }, [el('span', {}, 'Nome *'), el('input', { name: 'name', required: true, value: initial.name || '', 'data-testid': 'mat-name' })]),
        el('div', { style: { display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' } }, [
            el('label', { class: 'field' }, [el('span', {}, 'Categoria'), el('input', { name: 'category', value: initial.category || '' })]),
            el('label', { class: 'field' }, [el('span', {}, 'Unidade (un, kg, L)'), el('input', { name: 'unit', value: initial.unit || '' })]),
        ]),
        el('div', { style: { display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' } }, [
            el('label', { class: 'field' }, [el('span', {}, 'Estoque inicial'), el('input', { type: 'number', name: 'quantity', min: '0', value: initial.quantity || 0 })]),
            el('label', { class: 'field' }, [el('span', {}, 'Estoque mínimo'), el('input', { type: 'number', name: 'min_stock', min: '0', value: initial.min_stock || 0 })]),
        ]),
        el('label', { class: 'field' }, [el('span', {}, 'Localização'), el('input', { name: 'location', value: initial.location || '' })]),
        el('label', { class: 'field' }, [el('span', {}, 'Notas'), el('textarea', { name: 'notes' }, initial.notes || '')]),
    ]);

    const cancelBtn = el('button', { type: 'button', class: 'btn btn-ghost' }, 'Cancelar');
    const saveBtn = el('button', { type: 'submit', class: 'btn btn-primary', 'data-testid': 'mat-save' }, isEdit ? 'Salvar' : 'Cadastrar');
    saveBtn.setAttribute('form', 'mat-form');
    form.id = 'mat-form';

    const { close } = openModal({
        title: isEdit ? 'Editar material' : 'Novo material',
        body: form,
        footer: [cancelBtn, saveBtn],
    });
    cancelBtn.addEventListener('click', close);
}

function showQR(material) {
    const wrap = el('div', { class: 'qr-display' });
    const canvas = el('canvas');
    wrap.appendChild(canvas);
    wrap.appendChild(el('div', { class: 'qr-info' }, [
        el('strong', {}, material.name),
        el('code', {}, material.code),
    ]));

    const downloadBtn = el('button', { class: 'btn btn-primary', 'data-testid': 'qr-download', onclick: () => {
        const a = el('a', { href: canvas.toDataURL('image/png'), download: `qr-${material.code}.png` });
        document.body.appendChild(a); a.click(); a.remove();
    } }, [el('i', { 'data-lucide': 'download' }), el('span', {}, 'Baixar PNG')]);
    const closeBtn = el('button', { class: 'btn btn-ghost' }, 'Fechar');

    const { close } = openModal({ title: `QR Code · ${material.code}`, body: wrap, footer: [closeBtn, downloadBtn] });
    closeBtn.addEventListener('click', close);

    if (window.QRCode && window.QRCode.toCanvas) {
        const styles = getComputedStyle(document.documentElement);
        window.QRCode.toCanvas(canvas, material.code, {
            width: 240, margin: 1,
            color: { dark: '#0a0a0a', light: '#ffffff' },
        });
    }
    refreshIcons();
}
