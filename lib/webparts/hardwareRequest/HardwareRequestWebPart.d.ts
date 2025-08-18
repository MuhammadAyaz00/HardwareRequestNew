import { type IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
export interface IHardwareRequestWebPartProps {
    Apilink: string;
    subscriptionId: string;
    OcpApimKey: string;
    Subject: string;
    isredirect: boolean;
    attachmentApilink: string;
    UserRecIdApilink: string;
    Category: string;
}
export default class HardwareRequestWebPart extends BaseClientSideWebPart<IHardwareRequestWebPartProps> {
    render(): void;
    protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration;
}
//# sourceMappingURL=HardwareRequestWebPart.d.ts.map