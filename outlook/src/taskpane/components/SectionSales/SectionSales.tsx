import * as React from 'react';
import {
    Link,
    MessageBar,
    MessageBarType,
    PrimaryButton,
    SearchBox,
    Spinner,
    SpinnerSize,
} from 'office-ui-fabric-react';
import Partner from '../../../classes/Partner';
import SaleOrder from '../../../classes/SaleOrder';
import { OdooTheme } from '../../../utils/Themes';
import { _t } from '../../../utils/Translator';
import AppContext from '../AppContext';
import CollapseSection from '../CollapseSection/CollapseSection';
import { isItemChangedError } from '../../../utils/emailItem';
import { isStillSelected } from '../../../utils/emailContent';
import { prepareSalesEmail } from './saleEmail';
import { Notice } from './saleNotice';
import { SALE_ORDERS_PAGE_SIZE, SALE_SEARCH_DEBOUNCE_MS } from './saleConfig';
import { createSaleOrder, getOrderUrl, searchSaleOrders } from './saleRequests';
import { SALE_TEXTS } from './saleTexts';
import SaleLogButton from './SaleLogButton';
import './SectionSales.css';
import '../ListItem/ListItem.css';

type SectionSalesProps = {
    partner: Partner;
    canCreatePartner: boolean;
};

type SectionSalesState = {
    orders: SaleOrder[];
    // number of open orders matching the search, null while unknown
    total: number | null;
    searchTerm: string;
    isLoadingOrders: boolean;
    isCreating: boolean;
    notice: Notice | null;
};

const MESSAGE_BAR_TYPES = {
    success: MessageBarType.success,
    warning: MessageBarType.warning,
    error: MessageBarType.error,
};

/**
 * Quotations and orders of the customer of the selected email: create a quotation
 * from the email, search the open orders and log the email on one of them.
 * Shown only when the Odoo user can create quotations (the contact data then
 * contains `sale_orders`, see ContactPage).
 */
class SectionSales extends React.Component<SectionSalesProps, SectionSalesState> {
    private searchTimer: number | undefined;
    // identifies the last order request, an older answer arriving late is ignored
    private requestId = 0;
    private isUnmounted = false;

    constructor(props, context) {
        super(props, context);
        this.state = {
            orders: props.partner.saleOrders || [],
            total: null,
            searchTerm: '',
            isLoadingOrders: false,
            isCreating: false,
            notice: null,
        };
    }

    componentDidMount() {
        // The contact data only carries the first orders; the search gives the total
        if (this.props.partner.isAddedToDatabase()) {
            this.loadOrders(false);
        }
    }

    componentWillUnmount() {
        this.isUnmounted = true;
        window.clearTimeout(this.searchTimer);
    }

    private setNotice = (notice: Notice | null) => {
        if (!this.isUnmounted) this.setState({ notice });
    };

    private loadOrders = async (append: boolean) => {
        const requestId = ++this.requestId;
        const searchTerm = this.state.searchTerm.trim();
        this.setState({ isLoadingOrders: true });
        try {
            const outcome = await searchSaleOrders(this.context.getConnectionToken(), {
                partner_id: this.props.partner.id,
                search_term: searchTerm || undefined,
                limit: SALE_ORDERS_PAGE_SIZE,
                offset: append ? this.state.orders.length : 0,
            }).promise;
            if (this.isUnmounted || requestId !== this.requestId) return;
            if (!outcome.ok) {
                this.setState({
                    isLoadingOrders: false,
                    notice: { type: 'error', text: outcome.message || _t(SALE_TEXTS.genericError) },
                });
                return;
            }
            const fetched = outcome.result.orders.map((order) => SaleOrder.fromJSON(order));
            this.setState((previous) => ({
                orders: append ? previous.orders.concat(fetched) : fetched,
                total: outcome.result.total,
                isLoadingOrders: false,
            }));
        } catch (error) {
            if (this.isUnmounted || requestId !== this.requestId) return;
            this.setState({ isLoadingOrders: false });
            this.context.showHttpErrorMessage(error);
        }
    };

    private onSearchChange = (newValue?: string) => {
        this.setState({ searchTerm: newValue || '' });
        window.clearTimeout(this.searchTimer);
        this.searchTimer = window.setTimeout(() => this.loadOrders(false), SALE_SEARCH_DEBOUNCE_MS);
    };

    private onSearchNow = (newValue?: string) => {
        window.clearTimeout(this.searchTimer);
        this.setState({ searchTerm: newValue || '' }, () => this.loadOrders(false));
    };

    private createQuotation = async () => {
        if (this.state.isCreating) return;
        this.setState({ isCreating: true, notice: null });
        try {
            let email;
            try {
                email = await prepareSalesEmail();
            } catch (error) {
                if (this.isUnmounted) return;
                this.setNotice({
                    type: 'error',
                    text: isItemChangedError(error)
                        ? _t(SALE_TEXTS.emailChanged)
                        : _t(SALE_TEXTS.cannotReadEmail, { error: error && error.message }),
                });
                return;
            }

            // Before the POST, not after: the selection may have moved, or the pane
            // closed, while the email was read. A quotation must never be created
            // from the data of another email.
            if (this.isUnmounted) return;
            if (!isStillSelected(email.reference)) {
                this.setNotice({ type: 'error', text: _t(SALE_TEXTS.emailChanged) });
                return;
            }

            const outcome = await createSaleOrder(this.context.getConnectionToken(), {
                partner_id: this.props.partner.id,
                email_body: email.message,
                email_subject: email.subject,
                attachments: email.attachments,
            }).promise;
            if (this.isUnmounted) return;
            if (!outcome.ok) {
                // e.g. the credit block message of the customer
                this.setNotice({ type: 'error', text: outcome.message || _t(SALE_TEXTS.genericError) });
                return;
            }
            this.setNotice({
                type: email.warnings.length ? 'warning' : 'success',
                text: _t(SALE_TEXTS.created, { name: outcome.result.name }),
                link: { url: getOrderUrl(outcome.result.order_id), label: _t(SALE_TEXTS.open) },
                warnings: email.warnings,
            });
            // the new quotation is the first of the list: reload it without filter
            this.setState({ searchTerm: '' }, () => this.loadOrders(false));
        } catch (error) {
            if (!this.isUnmounted) this.context.showHttpErrorMessage(error);
        } finally {
            if (!this.isUnmounted) this.setState({ isCreating: false });
        }
    };

    private openOrder = (order: SaleOrder) => {
        window.open(getOrderUrl(order.id), '_blank');
    };

    private formatDate = (odooDate: string): string => {
        if (!odooDate) return '';
        // Odoo sends UTC datetimes
        const date = new Date(odooDate.replace(' ', 'T') + 'Z');
        return isNaN(date.getTime()) ? odooDate : date.toLocaleDateString();
    };

    private getOrderDescription = (order: SaleOrder): string => {
        return [order.stateLabel, this.formatDate(order.dateOrder), order.amountFormatted]
            .filter((part) => part)
            .join(' · ');
    };

    private renderNotice() {
        const notice = this.state.notice;
        if (!notice) return null;
        return (
            <MessageBar
                className="sales-notice"
                messageBarType={MESSAGE_BAR_TYPES[notice.type]}
                isMultiline={true}
                onDismiss={() => this.setNotice(null)}>
                {notice.text}
                {notice.link && (
                    <>
                        {' '}
                        <Link href={notice.link.url} target="_blank">
                            {notice.link.label}
                        </Link>
                    </>
                )}
                {notice.warnings && notice.warnings.length > 0 && (
                    <ul className="sales-notice-warnings">
                        {notice.warnings.map((warning, index) => (
                            <li key={index}>{warning}</li>
                        ))}
                    </ul>
                )}
            </MessageBar>
        );
    }

    private renderOrders() {
        const { orders, total, isLoadingOrders, searchTerm } = this.state;
        const hasMore = total !== null && orders.length < total;
        return (
            <>
                <SearchBox
                    className="sales-search"
                    placeholder={_t(SALE_TEXTS.searchPlaceholder)}
                    value={searchTerm}
                    onChange={(_event, newValue) => this.onSearchChange(newValue)}
                    onSearch={this.onSearchNow}
                />
                {orders.length === 0 && !isLoadingOrders && (
                    <div className="list-text">
                        {_t(searchTerm.trim() ? SALE_TEXTS.msgNoResult : SALE_TEXTS.msgNoRecord)}
                    </div>
                )}
                {orders.map((order) => (
                    <div className="list-item-root-container" key={order.id} onClick={() => this.openOrder(order)}>
                        <div className="list-item-container">
                            <div className="list-item-info-container">
                                <div className="list-item-title-text">{order.name}</div>
                                <div className="list-item-description">{this.getOrderDescription(order)}</div>
                            </div>
                            <SaleLogButton orderId={order.id} orderName={order.name} onNotice={this.setNotice} />
                        </div>
                    </div>
                ))}
                {isLoadingOrders && <Spinner size={SpinnerSize.medium} theme={OdooTheme} />}
                {hasMore && !isLoadingOrders && (
                    <div className="sales-load-more">
                        <div className="link-like-button" onClick={() => this.loadOrders(true)}>
                            {_t(SALE_TEXTS.loadMore)}
                        </div>
                    </div>
                )}
            </>
        );
    }

    private renderContent() {
        if (!this.props.partner.isAddedToDatabase()) {
            return (
                <div className="list-text">
                    {_t(this.props.canCreatePartner ? SALE_TEXTS.msgNoPartner : SALE_TEXTS.msgNoPartnerNoAccess)}
                </div>
            );
        }
        return (
            <div className="section-content">
                <PrimaryButton
                    className="sales-new-button odoo-filled-button"
                    text={_t(this.state.isCreating ? SALE_TEXTS.creating : SALE_TEXTS.newQuotation)}
                    disabled={this.state.isCreating}
                    onClick={this.createQuotation}
                />
                {this.renderNotice()}
                {this.renderOrders()}
            </div>
        );
    }

    render() {
        const total = this.state.total;
        const title = total === null ? _t(SALE_TEXTS.title) : _t(SALE_TEXTS.titleCount, { count: total.toString() });
        return (
            <CollapseSection className="collapse-sales-section" isCollapsed={false} title={title}>
                {this.renderContent()}
            </CollapseSection>
        );
    }
}

SectionSales.contextType = AppContext;

export default SectionSales;
