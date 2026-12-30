import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import { TravelSPService, ITravelRequest } from '../../../../services/TravelSPService';
import {
    ITravelAttachment,
    ITravelAuditEntry,
    ITravelConversationItem,
    ITravelTransactionItem,
    TravelWorkflowStatus,
    parseAuditTrail
} from '../types/travelTypes';

export interface IFinanceTravelDetailBundle {
    travel: ITravelRequest | null;
    attachments: ITravelAttachment[];
    transactions: ITravelTransactionItem[];
    conversations: ITravelConversationItem[];
    statusChoices: string[];
}

export interface IFinanceApproveParams {
    travel: ITravelRequest;
    remarks?: string;
    actorName: string;
}

export interface IFinanceRejectParams {
    travel: ITravelRequest;
    reason: string;
    actorName: string;
}

interface IOptionalColumnInfo {
    auditTrailCol?: string;
    rejectedByRoleCol?: string;
}

export class TravelFinanceService {
    private context: WebPartContext;
    private spService: TravelSPService;
    private cachedOptionalCols: IOptionalColumnInfo | null = null;

    constructor(context: WebPartContext) {
        this.context = context;
        this.spService = new TravelSPService(context);
    }

    public async loadAllTravelRequests(userEmail?: string): Promise<ITravelRequest[]> {
        return this.spService.getTravelRequests(userEmail, true);
    }

    public async loadTravelDetail(
        travelId: string,
        travelNumber?: string
    ): Promise<IFinanceTravelDetailBundle> {
        const numId = Number(travelId) || 0;

        const [travel, attachments, transactions, conversations, statusChoices] = await Promise.all([
            this.spService.getTravelRequestById(travelId, travelNumber),
            numId > 0 ? this.spService.getTravelRequestAttachments(numId) : Promise.resolve([]),
            this.spService.getTravelTransactions(travelId),
            numId > 0 ? this.spService.getTravelConversations(numId) : Promise.resolve([]),
            this.spService.getTravelStatusChoices()
        ]);

        return {
            travel,
            attachments: attachments || [],
            transactions: (transactions || []) as ITravelTransactionItem[],
            conversations: (conversations || []) as ITravelConversationItem[],
            statusChoices: statusChoices || []
        };
    }

    public async addComment(
        travelId: string,
        comment: string
    ): Promise<ITravelConversationItem[]> {
        const numId = Number(travelId) || 0;
        await this.spService.addTravelConversationComment(numId, comment);
        const updated = await this.spService.getTravelConversations(numId);
        return (updated || []) as ITravelConversationItem[];
    }

    private async detectOptionalColumns(): Promise<IOptionalColumnInfo> {
        if (this.cachedOptionalCols) {
            return this.cachedOptionalCols;
        }

        const info: IOptionalColumnInfo = {};

        try {
            const siteUrl = await this.spService.getTravelRequestSiteUrl();
            const listTitle = await this.spService.getTravelRequestListTitle();
            const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/fields?$select=InternalName,Title,TypeAsString,ReadOnlyField,Hidden`;

            const res = await this.context.spHttpClient.get(
                url,
                SPHttpClient.configurations.v1
            );

            if (res.ok) {
                const data = await res.json();
                const fields: any[] = data.value || (data.d && data.d.results) || [];

                for (let i = 0; i < fields.length; i++) {
                    const field = fields[i];
                    if (!field || field.ReadOnlyField || field.Hidden) continue;

                    const internalName = String(field.InternalName || '').toLowerCase().replace(/_x0020_/gi, '').replace(/[\s_]/g, '');
                    const title = String(field.Title || '').toLowerCase().replace(/_x0020_/gi, '').replace(/[\s_]/g, '');

                    if (internalName === 'audittrail' || title === 'audittrail') {
                        info.auditTrailCol = field.InternalName;
                    }
                    if (internalName === 'rejectedbyrole' || title === 'rejectedbyrole') {
                        info.rejectedByRoleCol = field.InternalName;
                    }
                }
            }
        } catch (err) {
            console.warn('[TravelFinanceService] Could not inspect optional columns:', err);
        }

        this.cachedOptionalCols = info;
        return info;
    }

    private async mergeTravelRequestItem(
        itemId: number,
        payload: { [key: string]: any }
    ): Promise<void> {
        const siteUrl = await this.spService.getTravelRequestSiteUrl();
        const listTitle = await this.spService.getTravelRequestListTitle();
        const digest = await this.spService.getRequestDigest(siteUrl);

        const url = `${siteUrl}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})`;

        const headers: { [key: string]: string } = {
            Accept: 'application/json;odata=nometadata',
            'Content-type': 'application/json;odata=nometadata',
            'IF-MATCH': '*',
            'X-HTTP-Method': 'MERGE'
        };

        if (digest) {
            headers['X-RequestDigest'] = digest;
        }

        const opts: ISPHttpClientOptions = {
            headers,
            body: JSON.stringify(payload)
        };

        const res = await this.context.spHttpClient.post(
            url,
            SPHttpClient.configurations.v1,
            opts
        );

        if (!res.ok) {
            const errText = await res.text();
            throw new Error(`SharePoint update failed (${res.status}): ${errText || res.statusText}`);
        }
    }

    private buildAuditEntry(actorName: string, text: string): ITravelAuditEntry {
        return {
            time: new Date().toLocaleString('en-GB', {
                day: '2-digit',
                month: 'short',
                year: 'numeric',
                hour: '2-digit',
                minute: '2-digit'
            }),
            actor: actorName,
            role: 'Finance Manager',
            text
        };
    }

    private syncLocalTravelCache(
        travelId: string,
        updates: Partial<ITravelRequest>
    ): void {
        try {
            const raw = localStorage.getItem('nest_local_travel_requests');
            if (!raw) return;

            const list: ITravelRequest[] = JSON.parse(raw);
            let changed = false;

            for (let i = 0; i < list.length; i++) {
                if (String(list[i].id) === String(travelId)) {
                    list[i] = { ...list[i], ...updates };
                    changed = true;
                    break;
                }
            }

            if (changed) {
                localStorage.setItem('nest_local_travel_requests', JSON.stringify(list));
            }
        } catch {
            // Ignore local cache sync errors.
        }
    }

    private async resolveStatusColumnName(): Promise<string> {
        const fieldMap = await this.spService.getTravelRequestFieldMap();
        return fieldMap.status || 'field_23';
    }

    public async approveAndForwardToPurchaseAdmin(
        params: IFinanceApproveParams
    ): Promise<ITravelRequest> {
        const { travel, remarks, actorName } = params;
        const itemId = Number(travel.id);

        if (!itemId || isNaN(itemId)) {
            throw new Error('Invalid Travel Request ID.');
        }

        if (travel.status !== TravelWorkflowStatus.PendingFinanceReview) {
            throw new Error(
                `Cannot approve this request. Current status is '${travel.status}'. Expected '${TravelWorkflowStatus.PendingFinanceReview}'.`
            );
        }

        const statusCol = await this.resolveStatusColumnName();
        const optCols = await this.detectOptionalColumns();

        const remarksSuffix = remarks && remarks.trim()
            ? ` | Remarks: ${remarks.trim()}`
            : '';

        const auditText =
            `Finance Manager (${actorName}) verified travel costs, advance and supporting documents, ` +
            `and forwarded the request to Purchase Admin (${TravelWorkflowStatus.PendingPurchaseAdmin})${remarksSuffix}`;

        const existingAudit = parseAuditTrail(travel.auditTrail);
        const updatedAudit = [
            ...existingAudit,
            this.buildAuditEntry(actorName, auditText)
        ];

        const payload: { [key: string]: any } = {
            [statusCol]: TravelWorkflowStatus.PendingPurchaseAdmin
        };

        if (optCols.auditTrailCol) {
            payload[optCols.auditTrailCol] = JSON.stringify(updatedAudit);
        }

        await this.mergeTravelRequestItem(itemId, payload);

        await this.spService.addTravelTransaction(
            itemId,
            TravelWorkflowStatus.PendingPurchaseAdmin,
            auditText
        );

        const updatedTravel: ITravelRequest = {
            ...travel,
            status: TravelWorkflowStatus.PendingPurchaseAdmin,
            auditTrail: JSON.stringify(updatedAudit),
            updated: new Date().toLocaleDateString('en-GB', {
                day: '2-digit',
                month: 'short',
                year: 'numeric'
            })
        };

        this.syncLocalTravelCache(travel.id, updatedTravel);
        return updatedTravel;
    }

    public async rejectTravelRequest(
        params: IFinanceRejectParams
    ): Promise<ITravelRequest> {
        const { travel, reason, actorName } = params;
        const itemId = Number(travel.id);

        if (!itemId || isNaN(itemId)) {
            throw new Error('Invalid Travel Request ID.');
        }

        if (travel.status !== TravelWorkflowStatus.PendingFinanceReview) {
            throw new Error(
                `Cannot reject this request. Current status is '${travel.status}'. Expected '${TravelWorkflowStatus.PendingFinanceReview}'.`
            );
        }

        const cleanReason = (reason || '').trim();

        if (!cleanReason) {
            throw new Error('Please enter a rejection reason before rejecting this travel request.');
        }

        const statusCol = await this.resolveStatusColumnName();
        const optCols = await this.detectOptionalColumns();

        const auditText =
            `Finance Manager (${actorName}) rejected travel request. Reason: ${cleanReason}`;

        const existingAudit = parseAuditTrail(travel.auditTrail);
        const updatedAudit = [
            ...existingAudit,
            this.buildAuditEntry(actorName, auditText)
        ];

        const payload: { [key: string]: any } = {
            [statusCol]: TravelWorkflowStatus.Rejected
        };

        if (optCols.auditTrailCol) {
            payload[optCols.auditTrailCol] = JSON.stringify(updatedAudit);
        }
        if (optCols.rejectedByRoleCol) {
            payload[optCols.rejectedByRoleCol] = 'Finance Manager';
        }

        await this.mergeTravelRequestItem(itemId, payload);

        await this.spService.addTravelTransaction(
            itemId,
            TravelWorkflowStatus.Rejected,
            auditText
        );

        const updatedTravel: ITravelRequest = {
            ...travel,
            status: TravelWorkflowStatus.Rejected,
            auditTrail: JSON.stringify(updatedAudit),
            updated: new Date().toLocaleDateString('en-GB', {
                day: '2-digit',
                month: 'short',
                year: 'numeric'
            })
        };

        this.syncLocalTravelCache(travel.id, updatedTravel);
        return updatedTravel;
    }
}
