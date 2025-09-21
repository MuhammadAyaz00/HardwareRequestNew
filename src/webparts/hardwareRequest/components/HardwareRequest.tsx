import * as React from "react";
import { useEffect, useState } from "react";
import {
  IHardwareRequestProps,
  IHardwareRequestFormData,
} from "./IHardwareRequestProps";
import { MSGraphClient } from "@microsoft/sp-http";
import { sp } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/site-users/web";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import DynamicUIForm from "../../../components/HardwareRequestUIForm";
import AlertModal from "../../../components/alertModal/AlertModal";
import { Web } from "@pnp/sp/webs";
const isAr =
  window.location.pathname.includes("/ar/") ||
  window.location.search.includes("lang=ar");
interface IUserProfile {
  displayName: string;
  jobTitle: string;
  department: string;
  employeeId: string;
  mail: string;
}

const rootSiteURL =
  window.location.protocol +
  "//" +
  window.location.hostname +
  "/sites/MCIT-Internal-Services";

const getUserInitials = (displayName: string): string => {
  const names = displayName.trim().split(" ");
  const initials = names.map((name) => name.charAt(0).toUpperCase()).join("");
  return initials;
};

const generateGUID = (): string => {
  return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, (c) => {
    const r = (Math.random() * 16) | 0;
    const v = c === "x" ? r : (r & 0x3) | 0x8;
    return v.toString(16);
  });
};

const generateHardwareTitle = async (
  userProfileAD: IUserProfile | null
): Promise<string> => {
  if (!userProfileAD || !userProfileAD.displayName) {
    throw new Error("User profile information is missing.");
  }

  const userInitials = getUserInitials(userProfileAD.displayName);
  const guid = generateGUID().substring(0, 8);
  const title = `MR-${userInitials}-${guid}`;
  console.log("Generated Hardware Title:", title);
  return title;
};

const HardwareRequest: React.FC<IHardwareRequestProps> = (props) => {
  const [userProfileAD, setUserProfileAD] = useState<IUserProfile | null>(null);
  const [isLoadingUser, setIsLoadingUser] = useState<boolean>(true);
  const [showModal, setShowModal] = useState(false);
  const [modalHeading, setModalHeading] = useState("");
  const [modalMessage, setModalMessage] = useState("");
  const [alertsection, setAlertsection] = useState("");
  const [iconLoad, setIconLoad] = useState("");
  const handleShowModal = () => setShowModal(true);
  const handleCloseModal = (section: string) => {
    setShowModal(false);
    window.location.reload();
  };
  console.log("props", props);
  useEffect(() => {
    (async () => {
      try {
        sp.setup({ spfxContext: props.context });

        const client: MSGraphClient =
          await props.context.msGraphClientFactory.getClient("3");
        const userAD: any = await client
          .api("/me")
          .select(
            "displayName,jobTitle,department,employeeId,mail,onPremisesExtensionAttributes"
          )
          .get();

        const userProfile: IUserProfile = {
          displayName: userAD.displayName || "",
          jobTitle: userAD.jobTitle || "",
          department: userAD.department || "",
          mail: userAD.mail || "",
          employeeId:
            userAD?.onPremisesExtensionAttributes?.extensionAttribute15 || "",
        };

        setUserProfileAD(userProfile);
        setIsLoadingUser(false);
      } catch (error) {
        console.error("Error fetching user info:", error);
        setIsLoadingUser(false);
      }
    })();
  }, [props.context]);

  const showErrorModal = () => {
    setModalHeading("Warning");
    setModalMessage("Please fill Required fields");
    setAlertsection("rejected");
    setIconLoad("WarningSolid");
    handleShowModal();
  };

  // const saveHardwareRequest = async (formData: any) => {
  //   try {

  //     const title = await generateHardwareTitle(userProfileAD);

  //     const transferredEmployeesIds = await Promise.all(
  //       formData.transferredEmployees.map(async (employee: any) => {
  //         const targetWeb = Web(rootSiteURL);
  //         const user = await targetWeb.ensureUser(employee.id);
  //         return user.data.Id;
  //       })
  //     );

  //     const itemObj = {
  //       Title: title,
  //       Department: formData.department,
  //       RequestorName: userProfileAD?.displayName,
  //       Description: formData.description,
  //       EmployeeName: formData.employeeName,
  //       Position: formData.position,
  //       FloorNo: formData.floor,
  //       RoomNumber: formData.roomNumber,
  //       ServiceName: formData.serviceName,
  //       RequestType: formData.requestType,
  //       TransferredEmployeesId: { results: transferredEmployeesIds },
  //     };

  //     const targetWeb = Web(rootSiteURL);

  //     await targetWeb.lists.getByTitle("HardwareRequest").items.add(itemObj);

  //     setModalHeading("Success");
  //     setModalMessage("Your Hardware Request has been submitted successfully.");
  //     setAlertsection("Accepted");
  //     setIconLoad("SkypeCircleCheck");
  //     handleShowModal();

  //     setTimeout(() => {
  //       window.location.reload();
  //     }, 2000);
  //   } catch (error: any) {
  //     console.error("Error saving Hardware Request:", error);
  //     setModalHeading("Error");
  //     setModalMessage(error.message);
  //     setAlertsection("rejected");
  //     setIconLoad("ErrorBadge");
  //     handleShowModal();
  //   }
  // };

  const saveHardwareRequest = async (formData: IHardwareRequestFormData) => {
    try {
      console.log("Hardware formData", formData);
      console.log("Hardware props", props);

      const payload = {
        attachmentsToDelete: [],
        attachmentsToUpload: [],
        parameters: {
          // "par-7F46ED42E3134572AD551D50350C8392": formData.requestedBy,
          // "par-EF455B0B8CFD4659B7A26B30E4BA88E5": formData.requestedFor,
          // "par-EF455B0B8CFD4659B7A26B30E4BA88E5-recId":
          //   formData.requestedFor_key,
          // "par-C7FC01BD40764944A7FBB9E327DD04FE": formData.hardwareType,
          // "par-C7FC01BD40764944A7FBB9E327DD04FE-recId":
          //   formData.hardwareType_key,
          // "par-932FC88B0818428EBD01A830F6A58216": formData.requiredFeatures,
          // "par-932FC88B0818428EBD01A830F6A58216-recId":
          //   formData.requiredFeatures_key,
          // "par-6E7163AF64344069AEE10202301D7AAE": formData.officeLocation,
          // "par-103F256CB81E43D1978232ABB50FE622": formData.contactNumber,
          // "par-CCBC0EEFE24F4EF28388DDE3E96F3A25": formData.description,

          [props.requestedBy]: formData.requestedBy,
          [props.requestedFor]: formData.requestedFor,
          [props.requestedFor_key]: formData.requestedFor_key,
          [props.hardwareType]: formData.hardwareType,
          [props.hardwareType_key]: formData.hardwareType_key,
          [props.requiredFeatures]: formData.requiredFeatures,
          [props.requiredFeatures_key]: formData.requiredFeatures_key,
          [props.officeLocation]: formData.officeLocation,
          [props.contactNumber]: formData.contactNumber,
          [props.description]: formData.description,
        },
        delayedFulfill: false,
        formName: "ServiceReq.ResponsiveAnalyst.DefaultLayout",
        saveReqState: false,
        serviceReqData: {
          Subject: props.Subject, // "HardWare Service Testing",
          Symptom: formData.description, // "It allows employees to make Mobile and International calls with standards features like Voicemail and Call Forwarding",
          Category: props.Category,
          CreatedBy: formData.requestedBy, //"Ashish",
        },
        subscriptionId: props.subscriptionId, // "C411CAC19FBD438088C1EBD80FA3CE4A",
      };

      const response = await fetch(
        "https://mcitprodapim.mcit.gov.qa/IvantiServiceRequest/new",
        {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
            "Email": formData.requestedFor_Email,
            "Authorization": "api-key 21149AFFFF0046C0BCFEDAC94D46D452",
            "accept": "application/json;odata=verbose",
            "Ocp-Apim-Subscription-Key": "c8ea04397803497bbfb5d0e553d4f881"
          },
          body: JSON.stringify(payload),
        }
      );
      if (response.ok) {
        const rawResponse = await response.text();
        const jsonStart = rawResponse.indexOf("{");
        if (jsonStart === -1) {
          throw new Error("JSON not found in response");
        }

        // Step 2: Extract only the JSON string
        const jsonString = rawResponse.slice(jsonStart);

        // Step 3: Parse the JSON
        let parsedData;
        try {
          parsedData = JSON.parse(jsonString);
        } catch (e) {
          throw new Error("Failed to parse JSON: " + e.message);
        }

        const requestRecId = parsedData?.ServiceRequests?.[0]?.strRequestRecId;
        const strRequestNum = parsedData?.ServiceRequests?.[0]?.strRequestNum;

        console.log("requestRecId submitted Hardware Request:", requestRecId);
        console.log("strRequestNum submitted Hardware Request:", strRequestNum);

        let flag = true;
        if (formData.files.length > 0) {
          flag = false;
          await saveRequestAttachment(requestRecId, strRequestNum, formData);
        }

        if (flag) {
          setModalHeading(isAr ? "تمت العمليه بنجاح" : "Success");
          setModalMessage(
            isAr
              ? `تم تقديم طلبك بنجاح. رقم التعريف:${strRequestNum}`
              : `Your Request has been submitted successfully. ID:${strRequestNum}`
          );
          setAlertsection("Accepted");
          setIconLoad("SkypeCircleCheck");
          handleShowModal();

          // if (props.isredirect) {
          //   setTimeout(() => {
          //     window.location.reload();
          //   }, 2000);
          // }
        }
      }
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Request failed: ${response.status} - ${errorText}`);
      }

      // setModalHeading("Success");
      // setModalMessage("Your Hardware Request has been submitted successfully.");
      // setAlertsection("Accepted");
      // setIconLoad("SkypeCircleCheck");
      // handleShowModal();
      // if (props.isredirect) {
      //   setTimeout(() => {
      //     window.location.reload();
      //   }, 2000);
      // }
    } catch (error: any) {
      console.error("Error submitting Hardware Request:", error);
      setModalHeading("Error");
      setModalMessage(error.message);
      setAlertsection("rejected");
      setIconLoad("ErrorBadge");
      handleShowModal();
    }
  };
  const saveRequestAttachment = async (
    recid: string,
    requestnum: string,
    formData: any
  ) => {
    try {
      console.log("Attachment function is called");
      const ApiformData = new FormData();
      ApiformData.append("ObjectID", recid);
      ApiformData.append("ObjectType", "ServiceReq#");
      ApiformData.append("File", formData.files[0].content);
      const response = await fetch("https://mcitprodapim.mcit.gov.qa/IvantiAttachment/newattachment", {
        method: "POST",
        headers: {
          "Email": formData.requestedFor_Email,
          "Authorization": "api-key 21149AFFFF0046C0BCFEDAC94D46D452",
          "accept": "application/json;odata=verbose",
          "Ocp-Apim-Subscription-Key": "c8ea04397803497bbfb5d0e553d4f881"
        },
        body: ApiformData,
      });
      if (response.ok) {
        setModalHeading(isAr ? "تمت العمليه بنجاح" : "Success");
        setModalMessage(
          isAr
            ? `تم تقديم طلبك بنجاح. رقم التعريف:${requestnum}`
            : `Your Request has been submitted successfully. ID:${requestnum}`
        );
        setAlertsection("Accepted");
        setIconLoad("SkypeCircleCheck");
        handleShowModal();
        // if (props.isredirect) {
        //   setTimeout(() => {
        //     window.location.reload();
        //   }, 2000);
        // }
      }
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Request failed: ${response.status} - ${errorText}`);
      }
    } catch (error: any) {
      console.error("Error submitting Attachment:", error);
      setModalHeading("Error");
      setModalMessage(error.message);
      setAlertsection("rejected");
      setIconLoad("ErrorBadge");
      handleShowModal();
    }
  };
  if (isLoadingUser) {
    return <div>Loading user information...</div>;
  }
  return (
    <>
      <DynamicUIForm
        OcpApimKey={props.OcpApimKey}
        UserRecIdApilink={props.UserRecIdApilink}
        context={props.context}
        userprofileAD={userProfileAD}
        EmpId={userProfileAD?.employeeId || ""}
        onErrorRequiredFields={() => showErrorModal()}
        onSave={async (formData) => {
          await saveHardwareRequest(formData);
        }}
      />

      <AlertModal
        showModal={showModal}
        handleShowModal={handleShowModal}
        handleCloseModal={handleCloseModal}
        heading={modalHeading}
        message={modalMessage}
        style={""}
        section={alertsection}
        icon={iconLoad}
        isAr={isAr}
      />
    </>
  );
};

export default HardwareRequest;
