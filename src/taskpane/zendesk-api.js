/**
 * Zendesk API Integration
 * Handles all communication with Zendesk API
 */

class ZendeskAPI {
    constructor() {
        this.subdomain = null;
        this.email = null;
        this.token = null;
        this.baseUrl = null;
        this.loadConfig();
    }

    /**
     * Load configuration from Office settings
     */
    loadConfig() {
        try {
            if (typeof Office !== 'undefined' && Office.context && Office.context.roamingSettings) {
                const settings = Office.context.roamingSettings;
                this.subdomain = settings.get('zendesk_subdomain');
                this.email = settings.get('zendesk_email');
                this.token = settings.get('zendesk_token');

                if (this.subdomain) {
                    this.baseUrl = `https://${this.subdomain}.zendesk.com/api/v2`;
                }
            }
        } catch (error) {
            console.error('Error loading config:', error);
        }
    }

    /**
     * Save configuration to Office settings
     */
    saveConfig(subdomain, email, token) {
        try {
            if (typeof Office !== 'undefined' && Office.context && Office.context.roamingSettings) {
                const settings = Office.context.roamingSettings;
                settings.set('zendesk_subdomain', subdomain);
                settings.set('zendesk_email', email);
                settings.set('zendesk_token', token);
                settings.saveAsync((result) => {
                    if (result.status === Office.AsyncResultStatus.Succeeded) {
                        this.subdomain = subdomain;
                        this.email = email;
                        this.token = token;
                        this.baseUrl = `https://${subdomain}.zendesk.com/api/v2`;
                    }
                });
            } else {
                // Fallback for development
                this.subdomain = subdomain;
                this.email = email;
                this.token = token;
                this.baseUrl = `https://${subdomain}.zendesk.com/api/v2`;
            }
        } catch (error) {
            console.error('Error saving config:', error);
        }
    }

    /**
     * Check if API is configured
     */
    isConfigured() {
        return this.subdomain && this.email && this.token;
    }

    /**
     * Get authorization header
     */
    getAuthHeader() {
        const credentials = btoa(`${this.email}/token:${this.token}`);
        return `Basic ${credentials}`;
    }

    /**
     * Make API request
     */
    async makeRequest(endpoint, options = {}) {
        if (!this.isConfigured()) {
            throw new Error('Zendesk API not configured. Please set your credentials.');
        }

        const url = `${this.baseUrl}${endpoint}`;
        const headers = {
            'Authorization': this.getAuthHeader(),
            'Content-Type': 'application/json',
            ...options.headers
        };

        try {
            const response = await fetch(url, {
                ...options,
                headers
            });

            if (!response.ok) {
                throw new Error(`API Error: ${response.status} ${response.statusText}`);
            }

            return await response.json();
        } catch (error) {
            console.error('API Request failed:', error);
            throw error;
        }
    }

    /**
     * Get current user info
     */
    async getCurrentUser() {
        const data = await this.makeRequest('/users/me.json');
        return data.user;
    }

    /**
     * Get tickets assigned to current agent
     * @param {string} status - Filter by status: 'new', 'open', 'pending', 'all'
     */
    async getMyTickets(status = 'all') {
        try {
            const user = await this.getCurrentUser();
            const userId = user.id;

            // Build query based on status
            let query = `assignee:${userId} status<solved`;

            if (status !== 'all') {
                query = `assignee:${userId} status:${status}`;
            }

            const data = await this.makeRequest(`/search.json?query=${encodeURIComponent(query)}&sort_by=priority&sort_order=desc`);
            return data.results || [];
        } catch (error) {
            console.error('Error fetching tickets:', error);
            throw error;
        }
    }

    /**
     * Search tickets by requester email
     * @param {string} email - Email address to search
     */
    async getTicketsByEmail(email) {
        try {
            const query = `requester:${email} status<solved`;
            const data = await this.makeRequest(`/search.json?query=${encodeURIComponent(query)}`);
            return data.results || [];
        } catch (error) {
            console.error('Error searching tickets by email:', error);
            throw error;
        }
    }

    /**
     * Get ticket details
     * @param {number} ticketId - Ticket ID
     */
    async getTicket(ticketId) {
        const data = await this.makeRequest(`/tickets/${ticketId}.json`);
        return data.ticket;
    }

    /**
     * Get ticket URL
     * @param {number} ticketId - Ticket ID
     */
    getTicketUrl(ticketId) {
        return `https://${this.subdomain}.zendesk.com/agent/tickets/${ticketId}`;
    }

    /**
     * Format ticket for display
     */
    formatTicket(ticket) {
        return {
            id: ticket.id,
            subject: ticket.subject || 'Sans sujet',
            status: ticket.status,
            priority: ticket.priority || 'normal',
            requester_id: ticket.requester_id,
            created_at: ticket.created_at,
            updated_at: ticket.updated_at,
            url: this.getTicketUrl(ticket.id)
        };
    }

    /**
     * Get user details by ID
     */
    async getUserById(userId) {
        try {
            const data = await this.makeRequest(`/users/${userId}.json`);
            return data.user;
        } catch (error) {
            console.error('Error fetching user:', error);
            return null;
        }
    }
}

// Create global instance
const zendeskAPI = new ZendeskAPI();
