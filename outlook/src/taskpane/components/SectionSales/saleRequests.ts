import api from '../../api';
import { ApiOutcome, parseRpcResponse } from '../../../utils/apiResponse';
import { ContentType, HttpVerb, sendHttpRequest } from '../../../utils/httpRequest';

/**
 * Calls of the sales section to the sale_mail_plugin routes. Each call resolves
 * with an ApiOutcome (success or error, JSON-RPC level or in the result) and
 * rejects only for a network / HTTP failure.
 */

export const SALE_ORDER_MODEL = 'sale.order';

type Request<T> = { promise: Promise<ApiOutcome<T>>; cancel: () => void };

function post<T>(endpoint: string, token: string, data: Object): Request<T> {
    const request = sendHttpRequest(HttpVerb.POST, api.baseURL + endpoint, ContentType.Json, token, data, true);
    return { promise: request.promise.then(parseRpcResponse), cancel: request.cancel };
}

export type EmailPayload = {
    // [filename, base64 content]
    attachments: [string, string][];
};

export function createSaleOrder(
    token: string,
    params: { partner_id: number; email_body: string; email_subject: string } & EmailPayload,
): Request<{ order_id: number; name: string }> {
    return post(api.createSaleOrder, token, params);
}

export function searchSaleOrders(
    token: string,
    params: { partner_id: number; search_term?: string; limit: number; offset: number },
): Request<{ orders: Object[]; total: number }> {
    return post(api.searchSaleOrder, token, params);
}

export function logEmailOnSaleOrder(
    token: string,
    params: { res_id: number; message: string } & EmailPayload,
): Request<boolean> {
    return post(api.logSingleMail, token, { model: SALE_ORDER_MODEL, ...params });
}

/**
 * URL opening the record in the Odoo web client. Odoo 19 opens a form view from
 * /odoo/<model>/<id>, no window action is needed.
 */
export function getOrderUrl(orderId: number): string {
    return `${api.baseURL}/odoo/${SALE_ORDER_MODEL}/${orderId}`;
}
