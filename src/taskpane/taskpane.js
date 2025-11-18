/**
 * Taskpane Logic
 * Handles UI interactions and displays Zendesk tickets
 */

let currentTickets = [];
let currentSenderEmail = null;

Office.onReady((info) => {
    if (info.host === Office.HostType.Outlook) {
        console.log('Office Add-in initialized');
        initializeUI();
        checkConfiguration();
        loadCurrentEmailSender();
        loadMyTickets();
    }
});

/**
 * Initialize UI event listeners
 */
function initializeUI() {
    document.getElementById('refresh-btn').addEventListener('click', refreshData);
    document.getElementById('settings-btn').addEventListener('click', toggleConfigSection);
    document.getElementById('save-config-btn').addEventListener('click', saveConfiguration);
    document.getElementById('status-filter').addEventListener('change', applyFilters);
    document.getElementById('priority-filter').addEventListener('change', applyFilters);
}

/**
 * Check if Zendesk is configured
 */
function checkConfiguration() {
    if (!zendeskAPI.isConfigured()) {
        showConfigSection();
        showError('Configuration requise. Veuillez configurer votre connexion Zendesk.');
    }
}

/**
 * Toggle configuration section visibility
 */
function toggleConfigSection() {
    const configSection = document.getElementById('config-section');
    const isVisible = configSection.style.display !== 'none';

    if (!isVisible) {
        // Load current values
        document.getElementById('zendesk-subdomain').value = zendeskAPI.subdomain || '';
        document.getElementById('zendesk-email').value = zendeskAPI.email || '';
        document.getElementById('zendesk-token').value = '';
    }

    configSection.style.display = isVisible ? 'none' : 'block';
}

/**
 * Show configuration section
 */
function showConfigSection() {
    document.getElementById('config-section').style.display = 'block';
}

/**
 * Save Zendesk configuration
 */
function saveConfiguration() {
    const subdomain = document.getElementById('zendesk-subdomain').value.trim();
    const email = document.getElementById('zendesk-email').value.trim();
    const token = document.getElementById('zendesk-token').value.trim();

    if (!subdomain || !email || !token) {
        showError('Tous les champs de configuration sont requis.');
        return;
    }

    zendeskAPI.saveConfig(subdomain, email, token);
    document.getElementById('config-section').style.display = 'none';
    hideError();
    refreshData();
}

/**
 * Load current email sender information
 */
function loadCurrentEmailSender() {
    const item = Office.context.mailbox.item;

    if (item && item.from) {
        item.from.getAsync((result) => {
            if (result.status === Office.AsyncResultStatus.Succeeded) {
                const senderEmail = result.value.emailAddress;
                currentSenderEmail = senderEmail;
                displaySenderInfo(senderEmail);
                checkSenderTickets(senderEmail);
            }
        });
    }
}

/**
 * Display sender information
 */
function displaySenderInfo(email) {
    const senderDetails = document.getElementById('sender-details');
    senderDetails.querySelector('.sender-email').textContent = email;
}

/**
 * Check if sender has open tickets
 */
async function checkSenderTickets(email) {
    const statusBadge = document.getElementById('sender-tickets-status');

    if (!zendeskAPI.isConfigured()) {
        statusBadge.textContent = 'Non configuré';
        statusBadge.className = 'status-badge loading';
        return;
    }

    try {
        statusBadge.textContent = 'Vérification...';
        statusBadge.className = 'status-badge loading';

        const tickets = await zendeskAPI.getTicketsByEmail(email);

        if (tickets.length > 0) {
            statusBadge.textContent = `${tickets.length} ticket(s) ouvert(s)`;
            statusBadge.className = 'status-badge has-tickets';
            statusBadge.style.cursor = 'pointer';
            statusBadge.onclick = () => showSenderTickets(tickets);
        } else {
            statusBadge.textContent = 'Aucun ticket ouvert';
            statusBadge.className = 'status-badge no-tickets';
        }
    } catch (error) {
        console.error('Error checking sender tickets:', error);
        statusBadge.textContent = 'Erreur';
        statusBadge.className = 'status-badge';
    }
}

/**
 * Show sender tickets in a modal or list
 */
function showSenderTickets(tickets) {
    // For now, we'll display them in the main list
    currentTickets = tickets;
    displayTickets(tickets);

    // Scroll to tickets list
    document.querySelector('.tickets-section').scrollIntoView({ behavior: 'smooth' });
}

/**
 * Load user's assigned tickets
 */
async function loadMyTickets() {
    if (!zendeskAPI.isConfigured()) {
        return;
    }

    showLoading();
    hideError();

    try {
        const tickets = await zendeskAPI.getMyTickets();
        currentTickets = tickets;

        // Fetch requester info for each ticket
        const ticketsWithRequesters = await Promise.all(
            tickets.map(async (ticket) => {
                const requester = await zendeskAPI.getUserById(ticket.requester_id);
                return {
                    ...ticket,
                    requester_name: requester ? requester.name : 'Inconnu',
                    requester_email: requester ? requester.email : ''
                };
            })
        );

        currentTickets = ticketsWithRequesters;
        displayTickets(ticketsWithRequesters);
    } catch (error) {
        console.error('Error loading tickets:', error);
        showError('Erreur lors du chargement des tickets. Vérifiez votre configuration.');
    } finally {
        hideLoading();
    }
}

/**
 * Display tickets in the UI
 */
function displayTickets(tickets) {
    const ticketsList = document.getElementById('tickets-list');
    const noTickets = document.getElementById('no-tickets');

    ticketsList.innerHTML = '';

    if (tickets.length === 0) {
        noTickets.style.display = 'block';
        return;
    }

    noTickets.style.display = 'none';

    tickets.forEach(ticket => {
        const card = createTicketCard(ticket);
        ticketsList.appendChild(card);
    });
}

/**
 * Create ticket card element
 */
function createTicketCard(ticket) {
    const card = document.createElement('div');
    card.className = `ticket-card priority-${ticket.priority}`;
    card.onclick = () => openTicket(ticket.id);

    const statusText = {
        'new': 'Nouveau',
        'open': 'Ouvert',
        'pending': 'En attente',
        'hold': 'En attente',
        'solved': 'Résolu',
        'closed': 'Fermé'
    };

    const priorityText = {
        'urgent': 'Urgent',
        'high': 'Haute',
        'normal': 'Normale',
        'low': 'Basse'
    };

    const createdDate = new Date(ticket.created_at).toLocaleDateString('fr-FR');
    const updatedDate = new Date(ticket.updated_at).toLocaleDateString('fr-FR');

    card.innerHTML = `
        <div class="ticket-header">
            <span class="ticket-id">#${ticket.id}</span>
            <span class="ticket-status ${ticket.status}">${statusText[ticket.status] || ticket.status}</span>
        </div>
        <div class="ticket-subject">${escapeHtml(ticket.subject || 'Sans sujet')}</div>
        <div class="ticket-requester">👤 ${escapeHtml(ticket.requester_name || 'Inconnu')}</div>
        <div class="ticket-meta">
            <span class="ticket-priority">🎯 ${priorityText[ticket.priority] || 'Normale'}</span>
            <span class="ticket-date">📅 ${createdDate}</span>
        </div>
    `;

    return card;
}

/**
 * Open ticket in Zendesk
 */
function openTicket(ticketId) {
    const url = zendeskAPI.getTicketUrl(ticketId);
    window.open(url, '_blank');
}

/**
 * Apply filters to ticket list
 */
function applyFilters() {
    const statusFilter = document.getElementById('status-filter').value;
    const priorityFilter = document.getElementById('priority-filter').value;

    let filteredTickets = [...currentTickets];

    if (statusFilter !== 'all') {
        filteredTickets = filteredTickets.filter(t => t.status === statusFilter);
    }

    if (priorityFilter !== 'all') {
        filteredTickets = filteredTickets.filter(t => t.priority === priorityFilter);
    }

    displayTickets(filteredTickets);
}

/**
 * Refresh all data
 */
function refreshData() {
    loadCurrentEmailSender();
    loadMyTickets();
}

/**
 * Show loading indicator
 */
function showLoading() {
    document.getElementById('loading').style.display = 'block';
    document.getElementById('tickets-list').style.display = 'none';
    document.getElementById('no-tickets').style.display = 'none';
}

/**
 * Hide loading indicator
 */
function hideLoading() {
    document.getElementById('loading').style.display = 'none';
    document.getElementById('tickets-list').style.display = 'block';
}

/**
 * Show error message
 */
function showError(message) {
    const errorDiv = document.getElementById('error-message');
    errorDiv.textContent = message;
    errorDiv.style.display = 'block';
}

/**
 * Hide error message
 */
function hideError() {
    document.getElementById('error-message').style.display = 'none';
}

/**
 * Escape HTML to prevent XSS
 */
function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
}
