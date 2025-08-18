import * as React from 'react';
import * as ReactDom from 'react-dom';
import { PropertyPaneToggle, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as strings from 'HardwareRequestWebPartStrings';
import HardwareRequest from './components/HardwareRequest';
export default class HardwareRequestWebPart extends BaseClientSideWebPart {
    render() {
        const element = React.createElement(HardwareRequest, {
            context: this.context,
            Apilink: this.properties.Apilink,
            subscriptionId: this.properties.subscriptionId,
            OcpApimKey: this.properties.OcpApimKey,
            Subject: this.properties.Subject,
            isredirect: this.properties.isredirect,
            attachmentApilink: this.properties.attachmentApilink,
            UserRecIdApilink: this.properties.UserRecIdApilink,
            Category: this.properties.Category,
        });
        ReactDom.render(element, this.domElement);
    }
    getPropertyPaneConfiguration() {
        return {
            pages: [
                {
                    header: {
                        description: strings.PropertyPaneDescription
                    },
                    groups: [
                        {
                            groupName: strings.BasicGroupName,
                            groupFields: [
                                PropertyPaneTextField('Apilink', {
                                    label: "API Link",
                                    value: this.properties.Apilink,
                                }),
                                PropertyPaneTextField('attachmentApilink', {
                                    label: "Attachment API Link",
                                    value: this.properties.attachmentApilink,
                                }),
                                PropertyPaneTextField('UserRecIdApilink', {
                                    label: "User RecId API Link",
                                    value: this.properties.UserRecIdApilink,
                                }),
                                PropertyPaneTextField('Category', {
                                    label: "Category",
                                    value: this.properties.Category,
                                }),
                                PropertyPaneTextField('subscriptionId', {
                                    label: "subscription Id",
                                    value: this.properties.subscriptionId,
                                }),
                                PropertyPaneTextField('OcpApimKey', {
                                    label: "Ocp-Apim-Subscription-Key",
                                    value: this.properties.OcpApimKey,
                                }),
                                PropertyPaneTextField('Subject', {
                                    label: "Service Subject",
                                    value: this.properties.OcpApimKey,
                                }),
                                PropertyPaneToggle('isredirect', {
                                    label: "Is Redirect",
                                    offText: "No",
                                    onText: "Yes",
                                    checked: this.properties.isredirect
                                })
                            ]
                        }
                    ]
                }
            ]
        };
    }
}
//# sourceMappingURL=HardwareRequestWebPart.js.map