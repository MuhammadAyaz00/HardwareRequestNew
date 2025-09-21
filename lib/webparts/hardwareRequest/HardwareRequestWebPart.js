import * as React from 'react';
import * as ReactDom from 'react-dom';
import { PropertyPaneToggle, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as strings from 'HardwareRequestWebPartStrings';
import HardwareRequest from './components/HardwareRequest';
import { applyDefaults } from "../../utils/defaultHelper";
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
            // Form fields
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
    async onInit() {
        applyDefaults(this.properties, {
            Apilink: "https://mcitprodapim.mcit.gov.qa/IvantiServiceRequest/new",
            attachmentApilink: "https://mcitprodapim.mcit.gov.qa/IvantiAttachment/newattachment",
            UserRecIdApilink: "https://mcitprodapim.mcit.gov.qa/ITSM/employeeByEmail",
            Category: "Hardware",
            subscriptionId: "C411CAC19FBD438088C1EBD80FA3CE4A",
            Authorization: "api-key 21149AFFFF0046C0BCFEDAC94D46D452",
            OcpApimKey: "ba47658772b3473cbd9eb045e856e9fc",
            Subject: "HardWare Service Testing",
            isredirect: false,
            // Form fields
            requestedBy: "par-7F46ED42E3134572AD551D50350C8392",
            requestedFor: "par-EF455B0B8CFD4659B7A26B30E4BA88E5",
            requestedFor_key: "par-EF455B0B8CFD4659B7A26B30E4BA88E5-recId",
            hardwareType: "par-C7FC01BD40764944A7FBB9E327DD04FE",
            hardwareType_key: "par-C7FC01BD40764944A7FBB9E327DD04FE-recId",
            requiredFeatures: "par-932FC88B0818428EBD01A830F6A58216",
            requiredFeatures_key: "par-932FC88B0818428EBD01A830F6A58216-recId",
            officeLocation: "par-6E7163AF64344069AEE10202301D7AAE",
            contactNumber: "par-103F256CB81E43D1978232ABB50FE622",
            description: "par-CCBC0EEFE24F4EF28388DDE3E96F3A25"
        });
        return super.onInit();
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