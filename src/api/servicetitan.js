const { getSecrets } = require('../utils/secrets');
const { DateTime } = require('luxon');
const { extractIntegrationExternalId } = require('../utils/externalData');

let accessTokenCache = {
    token: null,
    expiry: null,
};

function isStrictExternalDataEnforced() {
    return String(process.env.ST_STRICT_EXTERNALDATA || 'false').trim().toLowerCase() === 'true';
}

/**
 * Retrieves a valid ServiceTitan access token, refreshing it if necessary.
 * Uses client credentials flow.
 * @returns {Promise<string>} The access token.
 */
async function getAccessToken() {
    // Check if token is still valid (give a 60-second buffer for network latency)
    if (accessTokenCache.token && accessTokenCache.expiry && DateTime.now().plus({ seconds: 60 }) < accessTokenCache.expiry) {
        return accessTokenCache.token;
    }

    console.log('ServiceTitan access token expired or not present. Refreshing...');
    
    const secrets = await getSecrets([
        'SERVICETITAN_CLIENT_ID',
        'SERVICETITAN_CLIENT_SECRET',
    ]);

    const clientId = secrets.SERVICETITAN_CLIENT_ID;
    const clientSecret = secrets.SERVICETITAN_CLIENT_SECRET;

    const tokenUrl = 'https://auth.servicetitan.io/connect/token';
    const params = new URLSearchParams();
    params.append('grant_type', 'client_credentials');
    params.append('client_id', clientId);
    params.append('client_secret', clientSecret);

    try {
        const response = await fetch(tokenUrl, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/x-www-form-urlencoded',
            },
            body: params.toString(),
        });

        if (!response.ok) {
            const errorText = await response.text();
            throw new Error(`ServiceTitan token refresh failed: ${response.status} - ${errorText}`);
        }

        const data = await response.json();
        accessTokenCache.token = data.access_token;
        // Calculate expiry based on expires_in (seconds)
        accessTokenCache.expiry = DateTime.now().plus({ seconds: data.expires_in });
        console.log('ServiceTitan access token refreshed successfully.');
        return accessTokenCache.token;

    } catch (error) {
        console.error('Error refreshing ServiceTitan token:', error);
        throw error;
    }
}

/**
 * Makes an authenticated request to the ServiceTitan API.
 * @param {string} endpoint - The API endpoint relative to the base URL.
 * @param {object} options - Fetch options.
 * @param {string} api - The ServiceTitan API the endpoint belongs to.
 * @returns {Promise<object>} JSON response from the API.
 */
async function stApiRequest(endpoint, options = {}, api = 'dispatch') {
    const token = await getAccessToken();
    const secrets = await getSecrets(['SERVICETITAN_TENANT_ID']);
    const tenantId = secrets.SERVICETITAN_TENANT_ID;
    const appKey = (process.env.SERVICETITAN_APP_KEY || '').trim();

    const baseUrl = `https://api.servicetitan.io/${api}/v2/tenant/${tenantId}`;

    const defaultHeaders = {
        'Authorization': `Bearer ${token}`,
        'Content-Type': 'application/json',
        'ST-Tenant': tenantId,
        'Accept': 'application/json'
    };
    if (appKey) {
        defaultHeaders['ST-App-Key'] = appKey;
    }

    const config = {
        ...options,
        headers: {
            ...defaultHeaders,
            ...options.headers,
        },
    };

    let lastError;
    const maxAttempts = 4;

    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
        try {
            const response = await fetch(`${baseUrl}${endpoint}`, config);

            if (response.status === 429 || response.status >= 500) {
                const retryBody = await response.text();
                lastError = new Error(`ServiceTitan API retryable error ${response.status}: ${retryBody}`);
                if (attempt < maxAttempts) {
                    await wait(getBackoffMs(attempt));
                    continue;
                }
                throw lastError;
            }

            if (!response.ok) {
                const errorBody = await response.text();
                const error = new Error(`ServiceTitan API Error: ${response.status} ${response.statusText} - ${errorBody}`);
                error.statusCode = response.status;
                throw error;
            }

            if (response.status === 204) {
                return null;
            }

            return response.json();
        } catch (error) {
            lastError = error;
            const isNetworkError = !Object.prototype.hasOwnProperty.call(error, 'statusCode');
            if (isNetworkError && attempt < maxAttempts) {
                await wait(getBackoffMs(attempt));
                continue;
            }
            throw error;
        }
    }

    console.error(`Error calling ServiceTitan API endpoint ${endpoint}:`, lastError);
    throw lastError;
}

function getBackoffMs(attempt) {
    const jitter = Math.floor(Math.random() * 100);
    return Math.min(5000, 250 * (2 ** (attempt - 1)) + jitter);
}

function wait(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * GETs a block right after a write. Never throws: a failed read-back must not fail the sync or cause another write.
 * @returns {Promise<{capacity: 'kept'|'dropped'|'unread', keyMismatch: boolean}>}
 */
async function readBackNonJob(appointmentId, integrationGuid, integrationExternalId) {
    try {
        const detail = await getNonJob(appointmentId);
        if (!detail || typeof detail !== 'object') throw new Error('empty read-back');
        const keyMismatch = Boolean(integrationGuid && integrationExternalId)
            && extractIntegrationExternalId(detail, integrationGuid) !== integrationExternalId;
        if (keyMismatch) {
            console.warn('servicetitan.externalData.not_persisted', { appointmentId: String(appointmentId) });
        }
        return {
            capacity: detail.removeTechnicianFromCapacityPlanning === true ? 'kept' : 'dropped',
            keyMismatch,
        };
    } catch (error) {
        console.warn('servicetitan.read_back_failed', {
            appointmentId: String(appointmentId),
            statusCode: (error && error.statusCode) || null,
        });
        return { capacity: 'unread', keyMismatch: false };
    }
}

/**
 * Creates a ServiceTitan Non-Job Appointment. Never sends a timesheet code (PL-715).
 * @param {object} appointmentData - Data for the new appointment.
 * @returns {Promise<{id: string|number, capacity: string}>} The new id and the capacity read-back.
 */
async function createNonJob(appointmentData) {
    // Avoid logging appointment names (could contain customer/private data). Keep logs minimal.
    console.log('Creating Non-Job Appointment', {
        technicianId: appointmentData.technicianId,
        start: appointmentData.start,
        duration: appointmentData.duration,
        allDay: Boolean(appointmentData.allDay),
        showOnTechnicianSchedule: Boolean(appointmentData.showOnTechnicianSchedule),
    });
    const basePayload = buildBasePayload(appointmentData);
    const integrationGuid = String(appointmentData.integrationApplicationGuid || '').trim();
    const integrationExternalId = String(appointmentData.integrationExternalId || '').trim();

    const candidates = buildIntegrationPayloadCandidates(basePayload, integrationGuid, integrationExternalId);
    let lastError = null;
    for (const payload of candidates) {
        let response;
        try {
            response = await stApiRequest('/non-job-appointments', {
                method: 'POST',
                body: JSON.stringify(payload),
            });
        } catch (e) {
            lastError = e;
            continue;
        }
        console.log('Non-Job Appointment created:', response.id);

        const { capacity, keyMismatch } = await readBackNonJob(response.id, integrationGuid, integrationExternalId);
        if (!keyMismatch || !isStrictExternalDataEnforced()) {
            return { id: response.id, capacity };
        }
        // Strict mode: roll back, then try the next shape. A failed rollback throws, so no second block is made.
        await deleteNonJob(response.id);
        lastError = new Error('ServiceTitan did not persist integration externalData stable key');
    }

    throw lastError || new Error('Failed to create non-job appointment');
}

/**
 * Updates a ServiceTitan Non-Job Appointment: GET, merge, PUT (a PUT replaces the record). Throws when the block
 * cannot be read or ServiceTitan refuses the write, so nothing is overwritten blind.
 * @param {string} appointmentId - The ID of the appointment to update.
 * @param {object} updateData - Data to update the appointment with.
 * @returns {Promise<{status: 'updated'|'missing'|'inactive', capacity?: string}>} `missing`: ServiceTitan has no such
 *   block. `inactive`: saving a block in the ServiceTitan screen deactivates it and makes a copy with a new id, so an
 *   inactive block is not written (that could bring it back beside the copy).
 */
async function updateNonJob(appointmentId, updateData) {
    let current;
    try {
        current = await getNonJob(appointmentId);
    } catch (error) {
        if (error && error.statusCode === 404) return { status: 'missing' };
        throw error;
    }
    if (!current || typeof current !== 'object' || String(current.id) !== String(appointmentId)) {
        throw new Error(`Could not read non-job appointment ${appointmentId} before update`);
    }
    if (current.active === false) return { status: 'inactive' };

    console.log(`Updating Non-Job Appointment ${appointmentId}`, {
        technicianId: updateData.technicianId,
        start: updateData.start,
        duration: updateData.duration,
        allDay: Boolean(updateData.allDay),
        showOnTechnicianSchedule: Boolean(updateData.showOnTechnicianSchedule),
    });
    const basePayload = buildBasePayload(updateData);
    // Fields the office can edit and Outlook does not decide keep their ServiceTitan value.
    for (const field of ['showOnTechnicianSchedule', 'clearTechnicianView']) {
        if (typeof current[field] === 'boolean') basePayload[field] = current[field];
    }
    // '' and null differ: the Lex capacity bot treats a null summary as a block made by this sync.
    if (typeof current.summary === 'string') basePayload.summary = current.summary;

    const integrationGuid = String(updateData.integrationApplicationGuid || '').trim();
    const integrationExternalId = String(updateData.integrationExternalId || '').trim();

    const candidates = buildIntegrationPayloadCandidates(basePayload, integrationGuid, integrationExternalId);
    let lastError = null;
    for (const payload of candidates) {
        try {
            await stApiRequest(`/non-job-appointments/${appointmentId}`, {
                method: 'PUT',
                body: JSON.stringify(payload),
            });
        } catch (e) {
            lastError = e;
            continue;
        }
        console.log(`Non-Job Appointment ${appointmentId} updated.`);

        const { capacity, keyMismatch } = await readBackNonJob(appointmentId, integrationGuid, integrationExternalId);
        if (!keyMismatch || !isStrictExternalDataEnforced()) return { status: 'updated', capacity };
        lastError = new Error('ServiceTitan did not persist integration externalData stable key on update');
    }

    throw lastError || new Error(`Failed to update non-job appointment ${appointmentId}`);
}

function buildBasePayload(data) {
    return {
        technicianId: parseInt(data.technicianId),
        start: data.start, // ISO 8601 string
        duration: data.duration, // HH:mm:ss
        name: data.name,
        allDay: Boolean(data.allDay),
        showOnTechnicianSchedule: Boolean(data.showOnTechnicianSchedule),
        clearDispatchBoard: Boolean(data.clearDispatchBoard),
        clearTechnicianView: Boolean(data.clearTechnicianView),
        removeTechnicianFromCapacityPlanning: true,
        active: data.active !== false,
    };
}

/**
 * Deletes a ServiceTitan Non-Job Appointment.
 * @param {string} appointmentId - The ID of the appointment to delete.
 * @returns {Promise<void>}
 */
async function deleteNonJob(appointmentId) {
    console.log(`Deleting Non-Job Appointment ${appointmentId}`);
    try {
        await stApiRequest(`/non-job-appointments/${appointmentId}`, {
            method: 'DELETE',
        });
        console.log(`Non-Job Appointment ${appointmentId} deleted.`);
    } catch (error) {
        if (error && error.statusCode === 404) {
            console.warn(`Non-Job Appointment ${appointmentId} already missing (404).`);
            return;
        }
        throw error;
    }
}

function normalizeListResponse(data) {
    if (!data) return [];
    if (Array.isArray(data)) return data;
    if (Array.isArray(data.data)) return data.data;
    if (Array.isArray(data.items)) return data.items;
    if (Array.isArray(data.value)) return data.value;
    return [];
}

function buildQuery(params) {
    const usp = new URLSearchParams();
    for (const [k, v] of Object.entries(params || {})) {
        if (v === undefined || v === null || v === '') continue;
        usp.set(k, String(v));
    }
    const s = usp.toString();
    return s ? `?${s}` : '';
}

async function getNonJob(appointmentId) {
    const id = String(appointmentId || '').trim();
    if (!id) throw new Error('Missing appointmentId');
    return stApiRequest(`/non-job-appointments/${encodeURIComponent(id)}`, { method: 'GET' });
}

async function listNonJobs(options = {}) {
    const {
        technicianId = null,
        startsOnOrAfter = null,
        startsOnOrBefore = null,
        page = 1,
        pageSize = 200,
    } = options;

    // ServiceTitan's list query parameters vary by tenant/API version. Try a few known shapes.
    const candidateQueries = [
        { technicianId, startsOnOrAfter, startsOnOrBefore, page, pageSize },
        { technicianId, startOnOrAfter: startsOnOrAfter, startOnOrBefore: startsOnOrBefore, page, pageSize },
        { technicianId, start: startsOnOrAfter, end: startsOnOrBefore, page, pageSize },
        { technicianId, from: startsOnOrAfter, to: startsOnOrBefore, page, pageSize },
    ];

    let lastError = null;
    for (const q of candidateQueries) {
        try {
            const data = await stApiRequest(`/non-job-appointments${buildQuery(q)}`, { method: 'GET' });
            return normalizeListResponse(data);
        } catch (e) {
            lastError = e;
        }
    }

    throw lastError || new Error('Failed to list non-job appointments');
}

/**
 * What already starts at this minute for the technician: a job appointment (not canceled), an active non-job block.
 * Throws when either list cannot be read.
 * @returns {Promise<{job: boolean, block: boolean}>}
 */
async function findStartingAt(technicianId, startUtcIso) {
    const start = DateTime.fromISO(startUtcIso, { zone: 'utc' }).startOf('minute');
    const end = start.plus({ minutes: 1 }).toISO();
    const list = async (endpoint, api, until) => {
        const query = buildQuery({ technicianId, startsOnOrAfter: start.toISO(), ...until, pageSize: 200 });
        const data = await stApiRequest(`${endpoint}${query}`, { method: 'GET' }, api);
        if (!data || !Array.isArray(data.data) || data.hasMore) throw new Error('Unreadable appointment list');
        return data.data.filter((a) => {
            const startsAt = DateTime.fromISO(String(a.start), { zone: 'utc' });
            if (!startsAt.isValid) throw new Error('Unreadable appointment start');
            return +startsAt.startOf('minute') === +start;
        });
    };
    const jobs = await list('/appointments', 'jpm', { startsBefore: end });
    // This list ignores startsBefore (read live 2027-01-01).
    const blocks = await list('/non-job-appointments', 'dispatch', { startsOnOrBefore: end });
    return {
        job: jobs.some((a) => a.status !== 'Canceled'),
        block: blocks.some((a) => a.active !== false && String(a.technicianId) === String(technicianId)),
    };
}

async function listTechnicians(options = {}) {
    const {
        page = 1,
        pageSize = 500,
        active = null,
    } = options;

    const candidateQueries = [
        { page, pageSize, active },
        { page, pageSize },
    ];

    let lastError = null;
    for (const q of candidateQueries) {
        try {
            const data = await stApiRequest(`/technicians${buildQuery(q)}`, { method: 'GET' });
            return normalizeListResponse(data);
        } catch (e) {
            lastError = e;
        }
    }

    throw lastError || new Error('Failed to list technicians');
}

function buildIntegrationPayloadCandidates(basePayload, applicationGuid, externalId) {
    const guid = String(applicationGuid || '').trim();
    const ext = String(externalId || '').trim();
    if (!guid || !ext) return [basePayload];

    // ServiceTitan external data support varies; try common shapes.
    return [
        { ...basePayload, externalData: { applicationGuid: guid, externalId: ext } },
        { ...basePayload, externalData: [{ applicationGuid: guid, externalId: ext }] },
        { ...basePayload, externalData: { applicationGuid: guid, externalKey: ext } },
        { ...basePayload, externalData: [{ applicationGuid: guid, externalKey: ext }] },
    ];
}

module.exports = {
    createNonJob,
    updateNonJob,
    deleteNonJob,
    getNonJob,
    listNonJobs,
    findStartingAt,
    listTechnicians,
};
