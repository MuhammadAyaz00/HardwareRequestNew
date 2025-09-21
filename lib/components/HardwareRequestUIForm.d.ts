import * as React from "react";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import "../css/style.css";
import { IUserProfile, IHardwareRequestFormData } from "../webparts/hardwareRequest/components/IHardwareRequestProps";
import "@pnp/sp/webs";
import "@pnp/sp/site-users/web";
import "@pnp/sp/lists";
import "@pnp/sp/items";
export interface IHardwareRequestUIFormProps {
    context: WebPartContext;
    userprofileAD: IUserProfile;
    OcpApimKey: string;
    Authorization: string;
    UserRecIdApilink: string;
    EmpId: string;
    onErrorRequiredFields: () => void;
    onSave: (formData: IHardwareRequestFormData, files: FileList | null) => Promise<void>;
}
declare const HardwareRequestUIForm: React.FC<IHardwareRequestUIFormProps>;
export default HardwareRequestUIForm;
//# sourceMappingURL=HardwareRequestUIForm.d.ts.map