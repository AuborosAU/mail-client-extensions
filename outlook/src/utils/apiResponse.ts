/**
 * Parsing of the answers of the Odoo JSON-RPC routes.
 *
 * Odoo reports a failure in two different ways:
 * - at the JSON-RPC level: `{"error": {...}}`, when a route raises (access
 *   denied, session expired, server error...);
 * - inside the result: `{"result": {"error": "message"}}`, which is how the
 *   mail_plugin routes (and sale_mail_plugin) report an error to the add-in,
 *   for example the credit block message.
 * Callers must treat both as a failure, otherwise they read `result.<id>` of an
 * error answer and end up with an `undefined` record id.
 */

// Flat shape on purpose: the project does not use strictNullChecks, TypeScript
// cannot narrow a union discriminated by `ok` there.
export type ApiOutcome<T = any> = {
    ok: boolean;
    // answer of the route, when ok
    result?: T;
    // when not ok: 'rpc' is a JSON-RPC level error, 'result' is `{'error': message}` returned by the route
    source?: 'rpc' | 'result';
    // when not ok: message sent by Odoo, null when there is none
    message?: string | null;
};

export function parseRpcResponse(raw: string): ApiOutcome {
    let parsed: any;
    try {
        parsed = JSON.parse(raw);
    } catch (e) {
        return { ok: false, source: 'rpc', message: null };
    }
    if (!parsed || parsed.error) {
        const rpcError = (parsed && parsed.error) || {};
        const message = (rpcError.data && rpcError.data.message) || rpcError.message;
        return { ok: false, source: 'rpc', message: typeof message === 'string' && message ? message : null };
    }
    const result = parsed.result;
    if (result && typeof result === 'object' && result.error) {
        const message = typeof result.error === 'string' ? result.error : JSON.stringify(result.error);
        return { ok: false, source: 'result', message };
    }
    return { ok: true, result };
}
