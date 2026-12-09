import * as React from 'react';
import { Spinner, SpinnerSize, TooltipHost } from 'office-ui-fabric-react';
import { FontAwesomeIcon } from '@fortawesome/react-fontawesome';
import { faCheck, faEnvelope } from '@fortawesome/free-solid-svg-icons';
import AppContext from '../AppContext';
import '../Log/Logger.css';
import { OdooTheme } from '../../../utils/Themes';
import { _t } from '../../../utils/Translator';
import { isItemChangedError } from '../../../utils/emailItem';
import { isStillSelected } from '../../../utils/emailContent';
import { prepareSalesEmail } from './saleEmail';
import { logEmailOnSaleOrder } from './saleRequests';
import { SALE_TEXTS } from './saleTexts';
import { Notice } from './saleNotice';

type SaleLogButtonProps = {
    orderId: number;
    orderName: string;
    onNotice: (notice: Notice) => void;
};

enum LogState {
    Idle,
    Logging,
    Logged,
}

type SaleLogButtonState = {
    logState: LogState;
};

/**
 * "Log email here" button of an order. Same look as the Logger of the other
 * sections, but it sends the complete body and the attachments of the email.
 */
class SaleLogButton extends React.Component<SaleLogButtonProps, SaleLogButtonState> {
    state = { logState: LogState.Idle };
    private isUnmounted = false;

    componentWillUnmount() {
        this.isUnmounted = true;
    }

    private logEmail = async (event: React.MouseEvent) => {
        event.stopPropagation();
        this.setState({ logState: LogState.Logging });

        let email;
        try {
            email = await prepareSalesEmail();
        } catch (error) {
            if (this.isUnmounted) return;
            this.setState({ logState: LogState.Idle });
            this.props.onNotice({
                type: 'error',
                text: isItemChangedError(error)
                    ? _t(SALE_TEXTS.emailChanged)
                    : _t(SALE_TEXTS.cannotReadEmail, { error: error && error.message }),
            });
            return;
        }

        // the selection may have moved, or the pane closed, since the email was read
        if (this.isUnmounted) return;
        if (!isStillSelected(email.reference)) {
            this.setState({ logState: LogState.Idle });
            this.props.onNotice({ type: 'error', text: _t(SALE_TEXTS.emailChanged) });
            return;
        }

        try {
            const outcome = await logEmailOnSaleOrder(this.context.getConnectionToken(), {
                res_id: this.props.orderId,
                message: email.message,
                attachments: email.attachments,
            }).promise;
            if (this.isUnmounted) return;
            if (!outcome.ok) {
                this.setState({ logState: LogState.Idle });
                this.props.onNotice({ type: 'error', text: outcome.message || _t(SALE_TEXTS.genericError) });
                return;
            }
            this.setState({ logState: LogState.Logged });
            this.props.onNotice({
                type: email.warnings.length ? 'warning' : 'success',
                text: _t(SALE_TEXTS.emailLogged, { name: this.props.orderName }),
                warnings: email.warnings,
            });
        } catch (error) {
            if (this.isUnmounted) return;
            this.setState({ logState: LogState.Idle });
            this.context.showHttpErrorMessage(error);
        }
    };

    render() {
        switch (this.state.logState) {
            case LogState.Logging:
                return (
                    <div className="log-container">
                        <Spinner theme={OdooTheme} size={SpinnerSize.medium} />
                    </div>
                );
            case LogState.Logged:
                return (
                    <div className="log-container">
                        <div className="logged-text">
                            <FontAwesomeIcon icon={faCheck} color={'green'} /> {_t(SALE_TEXTS.logged)}
                        </div>
                    </div>
                );
            default:
                return (
                    <div className="log-container">
                        <TooltipHost content={_t(SALE_TEXTS.logEmail)}>
                            <div className="odoo-secondary-button log-button" onClick={this.logEmail}>
                                <FontAwesomeIcon icon={faEnvelope} />
                            </div>
                        </TooltipHost>
                    </div>
                );
        }
    }
}

SaleLogButton.contextType = AppContext;

export default SaleLogButton;
