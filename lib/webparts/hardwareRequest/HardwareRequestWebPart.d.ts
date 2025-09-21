import { type IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
export interface IHardwareRequestWebPartProps {
    Apilink: string;
    Authorization: string;
    subscriptionId: string;
    OcpApimKey: string;
    Subject: string;
    isredirect: boolean;
    attachmentApilink: string;
    UserRecIdApilink: string;
    Category: string;
    Test: string;
    requestedBy: string;
    requestedFor: string;
    requestedFor_key: string;
    hardwareType: string;
    hardwareType_key: string;
    requiredFeatures: string;
    requiredFeatures_key: string;
    officeLocation: string;
    contactNumber: string;
    description: string;
}
export default class HardwareRequestWebPart extends BaseClientSideWebPart<IHardwareRequestWebPartProps> {
    render(): void;
    protected onInit(): Promise<void>;
    protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration;
}
//# sourceMappingURL=HardwareRequestWebPart.d.ts.map