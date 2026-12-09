/**
 * Quotation / sales order, as returned by /mail_plugin/sale_order/search
 */
class SaleOrder {
    id: number;
    name: string;
    state: string;
    stateLabel: string;
    dateOrder: string; // UTC "YYYY-MM-DD HH:MM:SS" (Odoo format), empty if unknown
    amountFormatted: string; // formatted with the currency by Odoo
    partnerName: string;

    static fromJSON(o: Object): SaleOrder {
        const order = new SaleOrder();
        order.id = o['order_id'];
        order.name = o['name'];
        order.state = o['state'];
        order.stateLabel = o['state_label'];
        order.dateOrder = o['date_order'] || '';
        order.amountFormatted = o['amount_formatted'];
        order.partnerName = o['partner'] ? o['partner']['name'] : '';
        return order;
    }
}

export default SaleOrder;
