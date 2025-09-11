import { DefaultButton } from "@fluentui/react/lib/Button";
import { FontIcon, mergeStyles } from "office-ui-fabric-react";
import * as React from "react";
import { Col, Modal, Row } from "react-bootstrap";
const iconClass = mergeStyles({
    fontSize: 80,
    height: 80,
    width: 80,
    color: "rgb(73, 130, 5)",
    margin: "0 25px",
});
const iconClassError = mergeStyles({
    fontSize: 80,
    height: 80,
    width: 80,
    color: "rgb(226 11 11)",
    margin: "0 25px",
});
const AlertModal = (props) => {
    React.useEffect(() => {
        (async () => { })();
    }, []);
    return (React.createElement(Modal, { show: props.showModal, onHide: () => {
            props.handleCloseModal(props.section);
        }, size: "lg" },
        React.createElement(Modal.Header, null,
            React.createElement(Modal.Title, null, props.heading)),
        React.createElement(Modal.Body, { className: "updatemodal", style: { padding: "10px", textAlign: "center" } },
            React.createElement(Row, { className: "rowpadding" },
                React.createElement(Col, { md: 12 },
                    React.createElement(FontIcon, { "aria-label": "Compass", iconName: props.icon, className: props.icon === "SkypeCheck" || props.icon === "SkypeCircleCheck"
                            ? iconClass
                            : iconClassError })),
                React.createElement(Col, { md: 12, style: { marginTop: "10px", marginBottom: "10px" } },
                    React.createElement("div", { className: props.style }, props.message))),
            React.createElement(Row, { className: "buttonsbox rowpadding" },
                React.createElement(DefaultButton, { text: props.isAr ? "اغلاق" : "Close", onClick: () => {
                        props.handleCloseModal(props.section);
                    }, style: { marginTop: "10px" } })))));
};
export default AlertModal;
//# sourceMappingURL=AlertModal.js.map