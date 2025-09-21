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
            Authorization: this.properties.Authorization,
            OcpApimKey: this.properties.OcpApimKey,
            Subject: this.properties.Subject,
            isredirect: this.properties.isredirect,
            attachmentApilink: this.properties.attachmentApilink,
            UserRecIdApilink: this.properties.UserRecIdApilink,
            Category: this.properties.Category,
            requestedBy: this.properties.requestedBy,
            requestedFor: this.properties.requestedFor,
            requestedFor_key: this.properties.requestedFor_key,
            hardwareType: this.properties.hardwareType,
            hardwareType_key: this.properties.hardwareType_key,
            requiredFeatures: this.properties.requiredFeatures,
            requiredFeatures_key: this.properties.requiredFeatures_key,
            officeLocation: this.properties.officeLocation,
            contactNumber: this.properties.contactNumber,
            description: this.properties.description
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
                                PropertyPaneTextField('Authorization', {
                                    label: "Authorization Id",
                                    value: this.properties.Authorization,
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
                },
                {
                    header: {
                        description: "Form Parameters"
                    },
                    groups: [
                        {
                            groupName: "Form Parameters",
                            groupFields: [
                                PropertyPaneTextField('requestedBy', {
                                    label: "Requested By",
                                    value: this.properties.requestedBy,
                                }),
                                PropertyPaneTextField('requestedFor', {
                                    label: "Requested For",
                                    value: this.properties.requestedFor,
                                }),
                                PropertyPaneTextField('requestedFor_key', {
                                    label: "Requested For RecId",
                                    value: this.properties.requestedFor_key,
                                }),
                                PropertyPaneTextField('hardwareType', {
                                    label: "Hardware Type",
                                    value: this.properties.hardwareType,
                                }),
                                PropertyPaneTextField('hardwareType_key', {
                                    label: "Hardware Type RecId",
                                    value: this.properties.hardwareType_key,
                                }),
                                PropertyPaneTextField('requiredFeatures', {
                                    label: "Required Features",
                                    value: this.properties.requiredFeatures,
                                }),
                                PropertyPaneTextField('requiredFeatures_key', {
                                    label: "Required Features RecId",
                                    value: this.properties.requiredFeatures_key,
                                }),
                                PropertyPaneTextField('officeLocation', {
                                    label: "Office Location",
                                    value: this.properties.officeLocation,
                                }),
                                PropertyPaneTextField('contactNumber', {
                                    label: "Contact Number",
                                    value: this.properties.contactNumber,
                                }),
                                PropertyPaneTextField('description', {
                                    label: "Description",
                                    value: this.properties.description,
                                }),
                            ]
                        }
                    ]
                }
            ]
        };
    }
}
//# sourceMappingURL=HardwareRequestWebPart.js.map