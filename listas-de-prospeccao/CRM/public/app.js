// State Management
let leads = [];
let currentLead = null;
let currentNiche = 'advocacia';
let currentView = 'table';

function renderWorkspace() {
    if (currentView === 'table') {
        document.getElementById('crm-table-view').style.display = 'block';
        document.getElementById('crm-kanban-view').style.display = 'none';
        renderTable();
    } else {
        document.getElementById('crm-table-view').style.display = 'none';
        document.getElementById('crm-kanban-view').style.display = 'block';
        renderKanban();
    }
}

const nicheMeta = {
    advocacia: {
        title: "CRM Prospecção Advogados",
        subtitle: "Gestor de Leads de Advocacia",
        thName: "Empresa / Escritório",
        icon: "shield-check"
    },
    psicologas: {
        title: "CRM Prospecção Psicólogas",
        subtitle: "Gestor de Leads de Psicologia",
        thName: "Empresa / Profissional",
        icon: "brain"
    },
    desentupidoras: {
        title: "CRM Prospecção Desentupidoras",
        subtitle: "Gestor de Leads de Desentupidoras",
        thName: "Empresa / Estabelecimento",
        icon: "droplet"
    },
    nutricionistas: {
        title: "CRM Prospecção Nutricionistas",
        subtitle: "Gestor de Leads de Nutrição",
        thName: "Empresa / Nutricionista",
        icon: "apple"
    },
    esquadrias: {
        title: "CRM Prospecção Esquadrias",
        subtitle: "Gestor de Leads de Esquadrias",
        thName: "Empresa / Esquadrias",
        icon: "hammer"
    },
    petshop: {
        title: "CRM Prospecção Petshops",
        subtitle: "Gestor de Leads de Petshops",
        thName: "Empresa / Petshop",
        icon: "dog"
    }
};

// DOM Elements
const tableBody = document.getElementById('crm-table-body');
const searchInput = document.getElementById('search-input');
const filterStatus = document.getElementById('filter-status');
const filterPriority = document.getElementById('filter-priority');
const filterPresence = document.getElementById('filter-presence');
const btnSaveAll = document.getElementById('btn-save-all');
const btnImportList = document.getElementById('btn-import-list');
const fileUploader = document.getElementById('file-uploader');
const toast = document.getElementById('toast');

const appTitle = document.getElementById('app-title');
const appSubtitle = document.getElementById('app-subtitle');
const thCompany = document.getElementById('th-company');
const logoIconContainer = document.getElementById('logo-icon-container');

// Stats Elements
const statTotal = document.getElementById('stat-total');
const statProspected = document.getElementById('stat-prospected');
const statPending = document.getElementById('stat-pending');
const statHigh = document.getElementById('stat-high');

// Modal Elements
const detailsModal = document.getElementById('details-modal');
const modalTitle = document.getElementById('modal-title');
const modalCloseBtn = document.getElementById('modal-close-btn');
const modalCancelBtn = document.getElementById('modal-cancel-btn');
const modalSaveBtn = document.getElementById('modal-save-btn');
const btnCopyPitch = document.getElementById('btn-copy-pitch');

// Modal Form Fields
const infoName = document.getElementById('info-name');
const infoAddress = document.getElementById('info-address');
const infoSegment = document.getElementById('info-segment');
const infoGoogle = document.getElementById('info-google');
const infoSite = document.getElementById('info-site');
const infoPitch = document.getElementById('info-pitch');
const prospectStatus = document.getElementById('prospect-status');
const prospectNotes = document.getElementById('prospect-notes');
const prospectObjections = document.getElementById('prospect-objections');
const prospectFollowup = document.getElementById('prospect-followup');
const prospectFollowupDone = document.getElementById('prospect-followup-done');
const modalTagsList = document.getElementById('modal-tags-list');
const newTagInput = document.getElementById('new-tag-input');
const btnAddTag = document.getElementById('btn-add-tag');

let activeTags = [];

// Load Data
async function loadLeads() {
    try {
        const res = await fetch(`/api/prospects?niche=${currentNiche}`);
        if (!res.ok) throw new Error('Falha ao carregar dados do servidor');
        leads = await res.json();
        updateStats();
        renderWorkspace();
    } catch (err) {
        console.error(err);
        showToast('Erro ao carregar os leads!', '🔴');
    }
}

// Save Data back to Excel
async function saveAllToExcel() {
    try {
        const res = await fetch(`/api/prospects?niche=${currentNiche}`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(leads)
        });
        
        let errorMessage = 'Falha ao salvar dados no Excel';
        if (!res.ok) {
            try {
                const errJson = await res.json();
                if (errJson.error) {
                    errorMessage = errJson.error;
                }
            } catch (e) {}
            throw new Error(errorMessage);
        }
        showToast('Dados salvos com sucesso na planilha Excel!', '✅');
    } catch (err) {
        console.error(err);
        showToast(err.message || 'Erro ao salvar dados!', '🔴');
    }
}

// Update Dashboard Statistics
function updateStats() {
    statTotal.textContent = leads.length;
    
    const prospectedCount = leads.filter(l => l.Prospectado === 'Sim' || l.Prospectado === true).length;
    statProspected.textContent = prospectedCount;
    statPending.textContent = leads.length - prospectedCount;
    
    statHigh.textContent = leads.filter(l => (l['Prioridade de Contato'] || '').toLowerCase().includes('alta')).length;

    // Calculate pending/overdue follow-ups (leads with f-up date <= today and not prospected yet)
    const today = new Date();
    today.setHours(0,0,0,0);
    
    const pendingFollowups = leads.filter(l => {
        if (!l['Data de Follow-up']) return false;
        if (l['Follow-up Realizado'] === 'Sim' || l['Follow-up Realizado'] === true) return false;
        
        const [year, month, day] = l['Data de Follow-up'].split('-').map(Number);
        const fDate = new Date(year, month - 1, day);
        fDate.setHours(0,0,0,0);
        
        return fDate <= today;
    }).length;
    
    const statFollowup = document.getElementById('stat-followup');
    if (statFollowup) {
        statFollowup.textContent = pendingFollowups;
    }

    const statFollowupCard = document.querySelector('.stat-card.followup-pending');
    if (statFollowupCard) {
        if (pendingFollowups > 0) {
            statFollowupCard.classList.add('alert-active');
        } else {
            statFollowupCard.classList.remove('alert-active');
        }
    }
}

// Helper to format WhatsApp url
function getWhatsAppLink(phoneStr) {
    if (!phoneStr) return '#';
    const cleanPhone = phoneStr.replace(/\D/g, '');
    // Standard Brazilian code prefix if not present
    const finalPhone = cleanPhone.length === 11 || cleanPhone.length === 10 ? '55' + cleanPhone : cleanPhone;
    return `https://wa.me/${finalPhone}`;
}

// Helper to format Instagram/Facebook social media urls
function getSocialLink(socialStr) {
    if (!socialStr || socialStr === '—') return '#';
    socialStr = socialStr.trim();
    if (socialStr.startsWith('http://') || socialStr.startsWith('https://')) {
        return socialStr;
    }
    if (socialStr.startsWith('@')) {
        return `https://instagram.com/${socialStr.substring(1)}`;
    }
    if (socialStr.startsWith('Facebook:')) {
        const fbUser = socialStr.replace('Facebook:', '').trim();
        return `https://facebook.com/${fbUser}`;
    }
    return `https://instagram.com/${socialStr}`;
}

// Helper to shorten the display text of social links (e.g. instagram handle or facebook profile name)
function getDisplaySocialText(socialStr) {
    if (!socialStr || socialStr === '—') return '';
    socialStr = socialStr.trim();
    
    // If it's a full Instagram URL
    if (socialStr.toLowerCase().includes('instagram.com/')) {
        try {
            let parts = socialStr.split('instagram.com/')[1];
            if (parts) {
                let username = parts.split('?')[0].split('/')[0];
                if (username) return '@' + username;
            }
        } catch (e) {}
    }
    
    // If it's a full Facebook URL
    if (socialStr.toLowerCase().includes('facebook.com/')) {
        try {
            let parts = socialStr.split('facebook.com/')[1];
            if (parts) {
                let fbUser = parts.split('?')[0].split('/')[0];
                if (fbUser) return 'fb: ' + fbUser;
            }
        } catch (e) {}
    }

    // General link shortening
    let display = socialStr;
    if (display.startsWith('http://')) display = display.substring(7);
    if (display.startsWith('https://')) display = display.substring(8);
    if (display.startsWith('www.')) display = display.substring(4);
    
    display = display.split('?')[0];
    if (display.endsWith('/')) display = display.slice(0, -1);
    
    if (display.length > 22) {
        display = display.substring(0, 20) + '...';
    }
    
    if (socialStr.toLowerCase().includes('instagram') && !display.startsWith('@')) {
        // If it's a clean username or we shortened it from url
        return '@' + display;
    }
    
    return display;
}


// Helper to format Follow-up Date and build color-coded Badge
function getFollowUpBadge(dateStr, realizadoStr) {
    if (!dateStr) return '';
    
    // Parse dateStr (YYYY-MM-DD)
    const [year, month, day] = dateStr.split('-').map(Number);
    const dateVal = new Date(year, month - 1, day);
    
    const today = new Date();
    today.setHours(0,0,0,0);
    dateVal.setHours(0,0,0,0);
    
    const diffTime = dateVal.getTime() - today.getTime();
    
    // Format to PT-BR DD/MM/AAAA
    const formattedDate = `${String(day).padStart(2, '0')}/${String(month).padStart(2, '0')}/${year}`;
    
    if (realizadoStr === 'Sim' || realizadoStr === true) {
        return `<span class="followup-badge completed" title="Follow-up Concluído"><i data-lucide="check-square"></i> F-up: Feito (${formattedDate})</span>`;
    }
    
    if (diffTime < 0) {
        // Past / Overdue
        return `<span class="followup-badge overdue" title="Follow-up Atrasado"><i data-lucide="calendar-clock"></i> F-up: ${formattedDate}</span>`;
    } else if (diffTime === 0) {
        // Today
        return `<span class="followup-badge today" title="Follow-up Hoje!"><i data-lucide="calendar"></i> F-up: HOJE</span>`;
    } else {
        // Future
        return `<span class="followup-badge future" title="Follow-up Agendado"><i data-lucide="calendar"></i> F-up: ${formattedDate}</span>`;
    }
}

// Helper to format Stage/Status Badge
function getStageBadge(status) {
    status = String(status || '').trim();
    if (status === 'Sim' || status === 'true') {
        return `<span class="badge-stage stage-prospected"><i data-lucide="check-circle" style="width:12px; height:12px;"></i> Prospectado</span>`;
    } else if (status === 'Conexão') {
        return `<span class="badge-stage stage-connection"><i data-lucide="link-2" style="width:12px; height:12px;"></i> Conexão</span>`;
    } else if (status === 'Follow-up') {
        return `<span class="badge-stage stage-followup"><i data-lucide="calendar" style="width:12px; height:12px;"></i> Follow-up</span>`;
    } else if (status === 'Perdido') {
        return `<span class="badge-stage stage-lost"><i data-lucide="x-circle" style="width:12px; height:12px;"></i> Perdido</span>`;
    } else {
        return `<span class="badge-stage stage-pending"><i data-lucide="clock" style="width:12px; height:12px;"></i> Pendente</span>`;
    }
}

// Render CRM Table Rows
function renderTable() {
    const query = searchInput.value.toLowerCase().trim();
    const statusVal = filterStatus.value;
    const priorityVal = filterPriority.value;
    const presenceVal = filterPresence.value;

    const filtered = leads.filter(lead => {
        // Search Filter
        const nameMatch = String(lead['Nome da Empresa'] || '').toLowerCase().includes(query);
        const cityMatch = String(lead['Cidade'] || 'Criciúma').toLowerCase().includes(query);
        const segmentMatch = String(lead['Tipo de Negócio'] || '').toLowerCase().includes(query);
        const siteMatch = String(lead['Site'] || '').toLowerCase().includes(query);
        
        // Match numbers-only if query has digits, or fallback to exact string matching
        const cleanQueryDigits = query.replace(/\D/g, '');
        const cleanPhoneDigits = String(lead['Telefone/WhatsApp'] || '').replace(/\D/g, '');
        const phoneMatch = (cleanQueryDigits !== '' && cleanPhoneDigits.includes(cleanQueryDigits)) || 
                           String(lead['Telefone/WhatsApp'] || '').toLowerCase().includes(query);
                           
        const textSearchMatch = nameMatch || cityMatch || segmentMatch || siteMatch || phoneMatch;
        
        // Status Filter
        const isProspected = lead.Prospectado === 'Sim' || lead.Prospectado === true;
        let statusMatch = true;
        if (statusVal === 'pending') statusMatch = !isProspected;
        if (statusVal === 'prospected') statusMatch = isProspected;

        // Priority Filter
        let priorityMatch = true;
        if (priorityVal !== 'all') {
            const cleanLeadPriority = (lead['Prioridade de Contato'] || '').toLowerCase();
            const cleanFilterPriority = priorityVal.toLowerCase();
            
            if (cleanFilterPriority.includes('alta')) {
                priorityMatch = cleanLeadPriority.includes('alta');
            } else if (cleanFilterPriority.includes('méd') || cleanFilterPriority.includes('med')) {
                priorityMatch = cleanLeadPriority.includes('méd') || cleanLeadPriority.includes('med');
            } else if (cleanFilterPriority.includes('baixa')) {
                priorityMatch = cleanLeadPriority.includes('baixa');
            }
        }

        // Digital Presence Filter
        let presenceMatch = true;
        if (presenceVal !== 'all') {
            const siteText = lead['Site'] || '';
            const siteTextClean = siteText.trim();
            const hasSite = siteTextClean && 
                            !siteTextClean.includes('Sem site') && 
                            siteTextClean !== '—' && 
                            !siteTextClean.includes('Linktree') && 
                            siteTextClean.includes('.') && 
                            !siteTextClean.includes(' ');
            
            if (presenceVal === 'Sem site') {
                presenceMatch = !hasSite;
            } else if (presenceVal === 'Site próprio') {
                presenceMatch = hasSite;
            }
        }

        return textSearchMatch && statusMatch && priorityMatch && presenceMatch;
    });

    tableBody.innerHTML = '';

    if (filtered.length === 0) {
        tableBody.innerHTML = `<tr><td colspan="7" style="text-align: center; color: var(--text-muted); padding: 3rem;">Nenhum lead encontrado com os filtros atuais.</td></tr>`;
        return;
    }

    filtered.forEach(lead => {
        const tr = document.createElement('tr');
        
        const isChecked = lead.Prospectado === 'Sim' || lead.Prospectado === true;
        
        // Prioridade Badge
        let priorityBadge = '';
        const priorityText = (lead['Prioridade de Contato'] || '').toLowerCase();
        if (priorityText.includes('alta')) {
            priorityBadge = `<span class="badge badge-priority-high">Alta</span>`;
        } else if (priorityText.includes('méd') || priorityText.includes('med')) {
            priorityBadge = `<span class="badge badge-priority-medium">Média</span>`;
        } else {
            priorityBadge = `<span class="badge badge-priority-low">Baixa</span>`;
        }

        // Sites & Presence formatting
        const siteText = lead['Site'] || '';
        const siteTextClean = siteText.trim();
        const hasSite = siteTextClean && 
                        !siteTextClean.includes('Sem site') && 
                        siteTextClean !== '—' && 
                        !siteTextClean.includes('Linktree') && 
                        siteTextClean.includes('.') && 
                        !siteTextClean.includes(' ');
        const siteLink = hasSite ? `<a href="${siteTextClean.startsWith('http') ? siteTextClean : 'http://' + siteTextClean}" target="_blank" class="phone-link" style="font-size: 0.8rem; margin-top: 0.25rem;"><i data-lucide="external-link" style="width:12px; height:12px"></i> Ver Site</a>` : `<span style="color:var(--text-muted); font-size: 0.8rem;">❌ Sem Site</span>`;

        tr.innerHTML = `
            <td>
                <div class="checkbox-toggle ${isChecked ? 'checked' : ''}" onclick="toggleProspectStatus('${lead['Nome da Empresa'].replace(/'/g, "\\'")}')">
                    <i data-lucide="check"></i>
                </div>
            </td>
            <td>
                <div class="company-cell">
                    <span class="company-name">
                        ${hasSite 
                            ? `<i data-lucide="globe" class="site-status-icon has-site" title="Possui Website"></i><a href="${siteTextClean.startsWith('http') ? siteTextClean : 'http://' + siteTextClean}" target="_blank" class="company-site-link">${lead['Nome da Empresa']} <i data-lucide="external-link" style="width:12px; height:12px; display:inline-block; vertical-align:middle; margin-left: 4px;"></i></a>` 
                            : `<i data-lucide="globe" class="site-status-icon no-site" title="Sem Website"></i>${lead['Nome da Empresa']}`}
                    </span>
                    <div style="display: flex; align-items: center; gap: 0.5rem; flex-wrap: wrap; margin-top: 0.15rem;">
                        <span class="company-type">${lead['Tipo de Negócio']}</span>
                        ${getStageBadge(lead.Prospectado)}
                    </div>
                    ${lead.Tags ? `<div class="lead-tags-container">${lead.Tags.split(',').filter(t => t.trim()).map(t => `<span class="tag-pill">${t.trim()}</span>`).join('')}</div>` : ''}
                </div>
            </td>
            <td>
                <div class="contact-cell">
                    <div style="display:flex; align-items:center; gap: 0.4rem;">
                        <a href="${getWhatsAppLink(lead['Telefone/WhatsApp'])}" target="_blank" class="phone-link">
                            <i data-lucide="phone"></i> ${lead['Telefone/WhatsApp']}
                        </a>
                        <button class="btn-copy-phone" title="Copiar Telefone" data-phone="${String(lead['Telefone/WhatsApp'] || '').replace(/"/g, '&quot;')}" onclick="copyPhone(this.getAttribute('data-phone'))">
                            <i data-lucide="copy" style="width: 12px; height: 12px"></i>
                        </button>
                    </div>
                    ${lead['Instagram'] !== '—' ? `
                        <a href="${getSocialLink(lead['Instagram'])}" target="_blank" class="instagram-link">
                            <i data-lucide="${lead['Instagram'].toLowerCase().includes('facebook') ? 'facebook' : 'instagram'}"></i> ${getDisplaySocialText(lead['Instagram'])}
                        </a>` : ''}
                    ${lead['Data de Follow-up'] ? getFollowUpBadge(lead['Data de Follow-up'], lead['Follow-up Realizado']) : ''}
                </div>
            </td>
            <td>${lead['Cidade'] || 'Criciúma'}</td>
            <td>
                <div style="display: flex; flex-direction: column; gap: 0.25rem;">
                    <div class="rating-badge">
                        <i data-lucide="star"></i> ${lead['Nota Google']} (${Math.round(lead['Nº Avaliações'])})
                    </div>
                    <a href="https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(lead['Nome da Empresa'] + ' ' + (lead['Endereço'] || '') + ' ' + (lead['Cidade'] || ''))}" target="_blank" class="phone-link" style="font-size: 0.8rem; display: inline-flex; align-items: center; gap: 4px;">
                        <i data-lucide="map" style="width: 12px; height: 12px;"></i> Ver no Maps
                    </a>
                </div>
            </td>
            <td>${priorityBadge}</td>
            <td>
                <div class="table-notes-container">
                    ${lead['Observações'] ? `<div class="lead-notes-preview-col" title="${lead['Observações'].replace(/"/g, '&quot;')}"><i data-lucide="file-text" style="width: 11px; height: 11px; margin-right: 4px; display: inline-block; vertical-align: middle;"></i><strong>Obs:</strong> ${lead['Observações']}</div>` : ''}
                    ${lead['Objeções'] ? `<div class="lead-objections-preview-col" title="${lead['Objeções'].replace(/"/g, '&quot;')}"><i data-lucide="alert-triangle" style="width: 11px; height: 11px; margin-right: 4px; display: inline-block; vertical-align: middle;"></i><strong>Obj:</strong> ${lead['Objeções']}</div>` : ''}
                    ${!lead['Observações'] && !lead['Objeções'] ? `<span style="color:var(--text-muted); font-size: 0.8rem; font-style: italic;">Nenhuma nota</span>` : ''}
                </div>
            </td>
            <td>
                <div style="display:flex; gap: 0.5rem;">
                    <button class="btn btn-secondary" style="padding: 0.4rem 0.75rem; font-size: 0.8rem;" onclick="openDetailsModal('${lead['Nome da Empresa'].replace(/'/g, "\\'")}')">
                        <i data-lucide="edit-3" style="width: 14px; height: 14px"></i> CRM
                    </button>
                </div>
            </td>
        `;
        
        tableBody.appendChild(tr);
    });

    // Re-render Lucide icons
    lucide.createIcons();
}

// Toggle Prospect Status Directly from Table
function toggleProspectStatus(companyName) {
    const leadIndex = leads.findIndex(l => l['Nome da Empresa'] === companyName);
    if (leadIndex !== -1) {
        const currentVal = leads[leadIndex].Prospectado;
        leads[leadIndex].Prospectado = (currentVal === 'Sim' || currentVal === true) ? 'Não' : 'Sim';
        updateStats();
        renderWorkspace();
        // Auto-save changes back to Excel
        saveAllToExcel();
    }
}

// Toast System
function showToast(message, emoji = '✅') {
    toast.innerHTML = `${emoji} ${message}`;
    toast.classList.add('active');
    setTimeout(() => {
        toast.classList.remove('active');
    }, 4000);
}

// Modal Functions
function openDetailsModal(companyName) {
    const lead = leads.find(l => l['Nome da Empresa'] === companyName);
    if (!lead) return;
    
    currentLead = lead;

    // Fill Modal Information
    modalTitle.textContent = lead['Nome da Empresa'];
    infoName.textContent = lead['Nome da Empresa'];
    const city = lead['Cidade'] || 'Criciúma';
    infoAddress.textContent = `${city} - ${lead['Endereço'] || 'Sem endereço cadastrado'}`;
    infoSegment.textContent = lead['Tipo de Negócio'];
    infoGoogle.innerHTML = `Nota: ${lead['Nota Google']} estrelas (Baseado em ${lead['Nº Avaliações']} avaliações)<br>
    <a href="https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(lead['Nome da Empresa'] + ' ' + (lead['Endereço'] || '') + ' ' + (lead['Cidade'] || ''))}" target="_blank" class="phone-link" style="margin-top: 0.25rem; display: inline-flex; align-items: center; gap: 4px;">
        <i data-lucide="map" style="width: 12px; height: 12px;"></i> Abrir no Google Maps
    </a>`;
    const modalSiteText = lead['Site'] || '';
    const modalSiteTextClean = modalSiteText.trim();
    const modalHasSite = modalSiteTextClean && 
                         !modalSiteTextClean.includes('Sem site') && 
                         modalSiteTextClean !== '—' && 
                         !modalSiteTextClean.includes('Linktree') && 
                         modalSiteTextClean.includes('.') && 
                         !modalSiteTextClean.includes(' ');
    
    const displaySiteLink = modalHasSite 
        ? `<a href="${modalSiteTextClean.startsWith('http') ? modalSiteTextClean : 'http://' + modalSiteTextClean}" target="_blank" class="phone-link">${modalSiteTextClean} <i data-lucide="external-link" style="width:12px; height:12px; display:inline-block; vertical-align:middle;"></i></a>`
        : modalSiteText;

    infoSite.innerHTML = `${displaySiteLink} (Presença: ${lead['Presença Digital']} | Qualidade: ${lead['Qualidade do Site']})`;
    infoPitch.textContent = lead['Sugestão de Mensagem'];
    
    let statVal = lead.Prospectado;
    if (statVal === true) statVal = 'Sim';
    if (!statVal || statVal === false) statVal = 'Não';
    prospectStatus.value = statVal;
    prospectNotes.value = lead.Observações || '';
    prospectObjections.value = lead.Objeções || '';
    prospectFollowup.value = lead['Data de Follow-up'] || '';
    prospectFollowupDone.checked = (lead['Follow-up Realizado'] === 'Sim' || lead['Follow-up Realizado'] === true);
    
    // Parse and render tags
    activeTags = (lead.Tags || '').split(',').map(t => t.trim()).filter(Boolean);
    renderModalTags();

    detailsModal.classList.add('active');
    lucide.createIcons();
}

function renderModalTags() {
    modalTagsList.innerHTML = '';
    if (activeTags.length === 0) {
        modalTagsList.innerHTML = `<span style="font-size: 0.8rem; color: var(--text-muted); font-style: italic;">Nenhuma tag vinculada</span>`;
        return;
    }
    activeTags.forEach((tag, idx) => {
        const tagSpan = document.createElement('span');
        tagSpan.className = 'tag-pill';
        tagSpan.style.display = 'inline-flex';
        tagSpan.style.alignItems = 'center';
        tagSpan.style.gap = '0.35rem';
        tagSpan.style.padding = '0.2rem 0.5rem';
        tagSpan.innerHTML = `${tag} <span onclick="removeTag(${idx})" style="cursor:pointer; font-weight:bold; color:#f87171; margin-left: 2px; font-size:1.1rem; line-height:0.8;">&times;</span>`;
        modalTagsList.appendChild(tagSpan);
    });
}

window.removeTag = function(idx) {
    activeTags.splice(idx, 1);
    renderModalTags();
};

function closeDetailsModal() {
    detailsModal.classList.remove('active');
    currentLead = null;
}

// Save Modal Alterations
function saveModalAlterations() {
    if (!currentLead) return;
    
    const leadIndex = leads.findIndex(l => l['Nome da Empresa'] === currentLead['Nome da Empresa']);
    if (leadIndex !== -1) {
        leads[leadIndex].Prospectado = prospectStatus.value;
        leads[leadIndex].Observações = prospectNotes.value.trim();
        leads[leadIndex].Objeções = prospectObjections.value.trim();
        leads[leadIndex]['Data de Follow-up'] = prospectFollowup.value;
        leads[leadIndex]['Follow-up Realizado'] = prospectFollowupDone.checked ? 'Sim' : 'Não';
        leads[leadIndex].Tags = activeTags.join(', ');
        
        updateStats();
        renderWorkspace();
        closeDetailsModal();
        saveAllToExcel();
    }
}

// Copy Pitch Hook
function copyPitchHook() {
    const text = infoPitch.textContent;
    copyTextToClipboard(text, 'Mensagem de prospecção copiada para a área de transferência!');
}

// Copy Phone Number
function copyPhone(phoneStr) {
    if (!phoneStr) return;
    copyTextToClipboard(phoneStr, `Telefone ${phoneStr} copiado!`);
}

// Helper to copy text to clipboard with fallback
function copyTextToClipboard(text, successMessage) {
    if (!text) return;
    if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(() => {
            showToast(successMessage, '📋');
        }).catch(err => {
            console.error('Falha ao copiar via navigator.clipboard: ', err);
            fallbackCopyTextToClipboard(text, successMessage);
        });
    } else {
        fallbackCopyTextToClipboard(text, successMessage);
    }
}

function fallbackCopyTextToClipboard(text, successMessage) {
    const textArea = document.createElement("textarea");
    textArea.value = text;
    textArea.style.top = "0";
    textArea.style.left = "0";
    textArea.style.position = "fixed";
    document.body.appendChild(textArea);
    textArea.focus();
    textArea.select();
    try {
        const successful = document.execCommand('copy');
        if (successful) {
            showToast(successMessage, '📋');
        } else {
            showToast('Não foi possível copiar o texto.', '🔴');
        }
    } catch (err) {
        console.error('Fallback: Não foi possível copiar', err);
        showToast('Erro ao copiar o texto.', '🔴');
    }
    document.body.removeChild(textArea);
}

// Upload List Logic
function triggerFileUpload() {
    fileUploader.click();
}

async function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async function (evt) {
        const base64Data = evt.target.result.split(',')[1];
        showToast('Enviando e mesclando a nova lista...', '⏳');

        try {
            const res = await fetch(`/api/upload?niche=${currentNiche}`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    filename: file.name,
                    fileData: base64Data
                })
            });

            const result = await res.json();
            if (!res.ok) throw new Error(result.error || 'Erro desconhecido');

            showToast(`${result.added} leads novos foram importados com sucesso!`, '✅');
            // Reload list
            loadLeads();
        } catch (err) {
            console.error(err);
            showToast('Erro ao importar lista: ' + err.message, '🔴');
        } finally {
            fileUploader.value = ''; // Reset uploader input
        }
    };

    reader.readAsDataURL(file);
}

// Niche Switcher Function
function switchNiche(nicheName) {
    currentNiche = nicheName;
    
    // Update active class on dropdown options
    document.querySelectorAll('.niche-option').forEach(opt => {
        if (opt.getAttribute('data-niche') === nicheName) {
            opt.classList.add('active');
        } else {
            opt.classList.remove('active');
        }
    });

    const meta = nicheMeta[nicheName] || nicheMeta.advocacia;

    // Update active triggers/dropdown labels
    document.getElementById('active-niche-name').textContent = meta.title.replace("CRM Prospecção ", "");
    document.getElementById('active-niche-icon').innerHTML = `<i data-lucide="${meta.icon}"></i>`;

    // Update dynamic texts
    appTitle.textContent = meta.title;
    appSubtitle.textContent = meta.subtitle;
    thCompany.textContent = meta.thName;
    
    // Update logo icon
    logoIconContainer.innerHTML = `<i data-lucide="${meta.icon}"></i>`;
    lucide.createIcons();

    // Close dropdown menu
    document.getElementById('niche-dropdown').classList.remove('open');

    // Reload Leads
    loadLeads();
}

// Event Listeners
searchInput.addEventListener('input', renderWorkspace);
filterStatus.addEventListener('change', renderWorkspace);
filterPriority.addEventListener('change', renderWorkspace);
filterPresence.addEventListener('change', renderWorkspace);
btnSaveAll.addEventListener('click', saveAllToExcel);
btnImportList.addEventListener('click', triggerFileUpload);
fileUploader.addEventListener('change', handleFileUpload);

modalCloseBtn.addEventListener('click', closeDetailsModal);
modalCancelBtn.addEventListener('click', closeDetailsModal);
modalSaveBtn.addEventListener('click', saveModalAlterations);
btnCopyPitch.addEventListener('click', copyPitchHook);

// Dropdown Toggle Listener
const nicheDropdown = document.getElementById('niche-dropdown');
const nicheDropdownTrigger = document.getElementById('niche-dropdown-trigger');

nicheDropdownTrigger.addEventListener('click', (e) => {
    e.stopPropagation();
    nicheDropdown.classList.toggle('open');
});

// Niche Option Listeners
document.querySelectorAll('.niche-option').forEach(opt => {
    opt.addEventListener('click', () => {
        const niche = opt.getAttribute('data-niche');
        switchNiche(niche);
    });
});

// Close modal or dropdown if clicking outside
window.addEventListener('click', (e) => {
    if (e.target === detailsModal) {
        closeDetailsModal();
    }
    if (!nicheDropdown.contains(e.target)) {
        nicheDropdown.classList.remove('open');
    }
});

// View Toggle Listeners
const btnViewTable = document.getElementById('btn-view-table');
const btnViewKanban = document.getElementById('btn-view-kanban');

btnViewTable.addEventListener('click', () => {
    currentView = 'table';
    btnViewTable.classList.add('active');
    btnViewKanban.classList.remove('active');
    renderWorkspace();
});

btnViewKanban.addEventListener('click', () => {
    currentView = 'kanban';
    btnViewKanban.classList.add('active');
    btnViewTable.classList.remove('active');
    renderWorkspace();
});

// Kanban Rendering Logic
function renderKanban() {
    const query = searchInput.value.toLowerCase().trim();
    const statusVal = filterStatus.value;
    const priorityVal = filterPriority.value;
    const presenceVal = filterPresence.value;

    const cardsPending = document.getElementById('cards-pending');
    const cardsConnection = document.getElementById('cards-connection');
    const cardsFollowup = document.getElementById('cards-followup');
    const cardsProspected = document.getElementById('cards-prospected');
    const cardsLost = document.getElementById('cards-lost');

    const countPending = document.getElementById('count-pending');
    const countConnection = document.getElementById('count-connection');
    const countFollowup = document.getElementById('count-followup');
    const countProspected = document.getElementById('count-prospected');
    const countLost = document.getElementById('count-lost');

    if (!cardsPending || !cardsProspected) return;

    cardsPending.innerHTML = '';
    if (cardsConnection) cardsConnection.innerHTML = '';
    if (cardsFollowup) cardsFollowup.innerHTML = '';
    cardsProspected.innerHTML = '';
    if (cardsLost) cardsLost.innerHTML = '';

    const filtered = leads.filter(lead => {
        // Search Filter
        const nameMatch = String(lead['Nome da Empresa'] || '').toLowerCase().includes(query);
        const cityMatch = String(lead['Cidade'] || 'Criciúma').toLowerCase().includes(query);
        const segmentMatch = String(lead['Tipo de Negócio'] || '').toLowerCase().includes(query);
        const siteMatch = String(lead['Site'] || '').toLowerCase().includes(query);
        
        // Match numbers-only if query has digits, or fallback to exact string matching
        const cleanQueryDigits = query.replace(/\D/g, '');
        const cleanPhoneDigits = String(lead['Telefone/WhatsApp'] || '').replace(/\D/g, '');
        const phoneMatch = (cleanQueryDigits !== '' && cleanPhoneDigits.includes(cleanQueryDigits)) || 
                           String(lead['Telefone/WhatsApp'] || '').toLowerCase().includes(query);
                           
        const textSearchMatch = nameMatch || cityMatch || segmentMatch || siteMatch || phoneMatch;
        
        // Status Filter
        const isProspected = lead.Prospectado === 'Sim' || lead.Prospectado === true;
        let statusMatch = true;
        if (statusVal === 'pending') statusMatch = !isProspected;
        if (statusVal === 'prospected') statusMatch = isProspected;

        // Priority Filter
        let priorityMatch = true;
        if (priorityVal !== 'all') {
            const cleanLeadPriority = (lead['Prioridade de Contato'] || '').toLowerCase();
            const cleanFilterPriority = priorityVal.toLowerCase();
            
            if (cleanFilterPriority.includes('alta')) {
                priorityMatch = cleanLeadPriority.includes('alta');
            } else if (cleanFilterPriority.includes('méd') || cleanFilterPriority.includes('med')) {
                priorityMatch = cleanLeadPriority.includes('méd') || cleanLeadPriority.includes('med');
            } else if (cleanFilterPriority.includes('baixa')) {
                priorityMatch = cleanLeadPriority.includes('baixa');
            }
        }

        // Digital Presence Filter
        let presenceMatch = true;
        if (presenceVal !== 'all') {
            const siteText = lead['Site'] || '';
            const siteTextClean = siteText.trim();
            const hasSite = siteTextClean && 
                            !siteTextClean.includes('Sem site') && 
                            siteTextClean !== '—' && 
                            !siteTextClean.includes('Linktree') && 
                            siteTextClean.includes('.') && 
                            !siteTextClean.includes(' ');
            
            if (presenceVal === 'Sem site') {
                presenceMatch = !hasSite;
            } else if (presenceVal === 'Site próprio') {
                presenceMatch = hasSite;
            }
        }

        return textSearchMatch && statusMatch && priorityMatch && presenceMatch;
    });

    let pendingCount = 0;
    let connectionCount = 0;
    let followupCount = 0;
    let prospectedCount = 0;
    let lostCount = 0;

    filtered.forEach(lead => {
        const status = lead.Prospectado;
        
        // Prioridade Badge
        let priorityBadgeClass = '';
        let priorityLabel = '';
        const priorityText = (lead['Prioridade de Contato'] || '').toLowerCase();
        if (priorityText.includes('alta')) {
            priorityBadgeClass = 'badge-priority-high';
            priorityLabel = 'Alta';
        } else if (priorityText.includes('méd') || priorityText.includes('med')) {
            priorityBadgeClass = 'badge-priority-medium';
            priorityLabel = 'Média';
        } else {
            priorityBadgeClass = 'badge-priority-low';
            priorityLabel = 'Baixa';
        }

        const card = document.createElement('div');
        card.className = `kanban-card`;
        if (status === 'Sim' || status === true) {
            card.classList.add('prospected-card');
        } else if (status === 'Perdido') {
            card.classList.add('lost-card');
        } else if (status === 'Conexão') {
            card.classList.add('connection-card');
        } else if (status === 'Follow-up') {
            card.classList.add('followup-card');
        }
        
        card.setAttribute('draggable', 'true');
        card.setAttribute('ondragstart', `dragLead(event, "${lead['Nome da Empresa'].replace(/"/g, '&quot;').replace(/'/g, "\\'")}")`);

        card.innerHTML = `
            <div class="kanban-card-header">
                <span class="badge ${priorityBadgeClass}">${priorityLabel}</span>
                <button class="btn-card-edit" onclick="openDetailsModal('${lead['Nome da Empresa'].replace(/'/g, "\\'")}')" title="Editar no CRM">
                    <i data-lucide="edit-3" style="width:12px; height:12px"></i>
                </button>
            </div>
            <h4 class="kanban-card-title">${lead['Nome da Empresa']}</h4>
            <span class="kanban-card-type">${lead['Tipo de Negócio']}</span>
            ${lead.Tags ? `<div class="lead-tags-container" style="margin-bottom: 0.4rem;">${lead.Tags.split(',').filter(t => t.trim()).map(t => `<span class="tag-pill">${t.trim()}</span>`).join('')}</div>` : ''}
            
            <div class="kanban-card-info-list">
                <div class="kanban-card-info-item">
                    <i data-lucide="map-pin" style="width:12px; height:12px"></i>
                    <span>${lead['Cidade'] || 'Criciúma'}</span>
                </div>
                <a href="https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(lead['Nome da Empresa'] + ' ' + (lead['Endereço'] || '') + ' ' + (lead['Cidade'] || ''))}" target="_blank" class="kanban-card-info-item" style="color: inherit; text-decoration: none; display: inline-flex; align-items: center; gap: 4px;">
                    <i data-lucide="map" style="width:12px; height:12px"></i>
                    <span>${lead['Nota Google']} (${Math.round(lead['Nº Avaliações'])})</span>
                </a>
                ${lead['Data de Follow-up'] ? `<div class="kanban-card-info-item">${getFollowUpBadge(lead['Data de Follow-up'], lead['Follow-up Realizado'])}</div>` : ''}
            </div>

            ${lead['Observações'] ? `<div class="kanban-card-notes"><strong>Obs:</strong> ${lead['Observações']}</div>` : ''}
            ${lead['Objeções'] ? `<div class="kanban-card-objections"><strong>Obj:</strong> ${lead['Objeções']}</div>` : ''}

            <div class="kanban-card-footer">
                <a href="${getWhatsAppLink(lead['Telefone/WhatsApp'])}" target="_blank" class="phone-link">
                    <i data-lucide="phone" style="width:12px; height:12px"></i> WhatsApp
                </a>
            </div>
        `;

        if (status === 'Sim' || status === true) {
            cardsProspected.appendChild(card);
            prospectedCount++;
        } else if (status === 'Conexão') {
            if (cardsConnection) cardsConnection.appendChild(card);
            connectionCount++;
        } else if (status === 'Follow-up') {
            if (cardsFollowup) cardsFollowup.appendChild(card);
            followupCount++;
        } else if (status === 'Perdido') {
            if (cardsLost) cardsLost.appendChild(card);
            lostCount++;
        } else {
            cardsPending.appendChild(card);
            pendingCount++;
        }
    });

    if (countPending) countPending.textContent = pendingCount;
    if (countConnection) countConnection.textContent = connectionCount;
    if (countFollowup) countFollowup.textContent = followupCount;
    if (countProspected) countProspected.textContent = prospectedCount;
    if (countLost) countLost.textContent = lostCount;

    // Render Lucide icons in cards
    lucide.createIcons();
}

// Global Drag and Drop API Exposure
window.dragLead = function(ev, companyName) {
    ev.dataTransfer.setData("text/plain", companyName);
};

window.allowDrop = function(ev) {
    ev.preventDefault();
};

window.dropLead = function(ev, newStatus) {
    ev.preventDefault();
    const companyName = ev.dataTransfer.getData("text/plain");
    const leadIndex = leads.findIndex(l => l['Nome da Empresa'] === companyName);
    if (leadIndex !== -1) {
        leads[leadIndex].Prospectado = newStatus;
        updateStats();
        renderWorkspace();
        saveAllToExcel();
    }
};

// Add Tag Logic
if (btnAddTag && newTagInput) {
    btnAddTag.addEventListener('click', (e) => {
        e.preventDefault();
        const value = newTagInput.value.trim();
        if (value && !activeTags.includes(value)) {
            activeTags.push(value);
            renderModalTags();
            newTagInput.value = '';
        }
    });

    newTagInput.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
            e.preventDefault();
            btnAddTag.click();
        }
    });
}

// App Entry Point
document.addEventListener('DOMContentLoaded', () => {
    switchNiche('advocacia');
});
