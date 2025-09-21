export interface IHardwareRequestProps {
    Apilink: string;
    subscriptionId: string;
    OcpApimKey: string;
    Subject: string;
    isredirect: boolean;
    context: any;
    attachmentApilink: string;
    UserRecIdApilink: string;
    Category: string;
    Authorization: string;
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
export interface IUserProfile {
    displayName: string;
    jobTitle: string;
    department: string;
    employeeId: string;
    mail: string;
}
export interface IHardwareRequestFormData {
    subject: string;
    requestedBy?: string;
    requestedFor: string;
    requestedFor_key: string;
    requestedFor_Email: string;
    serviceName: string;
    hardwareType: string;
    hardwareType_key: string;
    requiredFeatures: string;
    requiredFeatures_key: string;
    requiredAccess: string;
    requiredAccess_key: string;
    officeLocation: string;
    contactNumber: string;
    description: string;
    files: any;
}
//# sourceMappingURL=IHardwareRequestProps.d.ts.map