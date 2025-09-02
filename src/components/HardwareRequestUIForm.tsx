import * as React from "react";
import { useState, useRef, useEffect } from "react";
import {
  TextField,
  PrimaryButton,
  DefaultButton,
  Dropdown,
} from "@fluentui/react";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import "../css/style.css";
import {
  IUserProfile,
  IHardwareRequestFormData,
  IHardwareRequestProps,
} from "../webparts/hardwareRequest/components/IHardwareRequestProps";
import {
  IPeoplePickerContext,
  PeoplePicker,
  PrincipalType,
} from "@pnp/spfx-controls-react/lib/PeoplePicker";
import "@pnp/sp/webs";
import "@pnp/sp/site-users/web";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { Col } from "react-bootstrap";
import {
  HardWareTypeOptions,
  requiredFeaturesOptions,
} from "../Constants/DropdownOptions";
export interface IHardwareRequestUIFormProps {
  context: WebPartContext;
  userprofileAD: IUserProfile;
  OcpApimKey: string;
  UserRecIdApilink: string;
  EmpId: string;
  onErrorRequiredFields: () => void;
  onSave: (
    formData: IHardwareRequestFormData,
    files: FileList | null
  ) => Promise<void>;
}
const isAr =
  window.location.pathname.includes("/ar/") ||
  window.location.search.includes("lang=ar");

const HardwareRequestUIForm: React.FC<IHardwareRequestUIFormProps> = (
  props
) => {
  const [formData, setFormData] = useState<IHardwareRequestFormData>({
    subject: "",
    requestedBy: props.userprofileAD?.displayName,
    requestedFor: "",
    requestedFor_key: "",
    requestedFor_Email: "",
    serviceName: isAr ? "خدمات الأجهزة" : "Hardware Services",
    hardwareType: "",
    hardwareType_key: "",
    requiredFeatures: "",
    requiredFeatures_key: "",
    requiredAccess: "",
    requiredAccess_key: "",
    officeLocation: null,
    contactNumber: "",
    description: "",
    files: null,
  });
  const [, setForceUpdater] = useState(0);
  const [progress, setProgress] = useState(0);
  const [uploadedFiles, setUploadedFiles] = useState<Array<{ name: string }>>(
    []
  );
  const [showErrorUpload, setShowErrorUpload] = useState("");
  const [errors, setErrors] = useState<{ [field: string]: string }>({});
  const inputRef = useRef<HTMLInputElement>(null);
  let fileInfo: HTMLInputElement;
  let files = [];
  const [selectedPeoplePickerProfiles, setselectedPeoplePickerProfiles] =
    useState<IUserProfile[]>([]);

  let requesterFileList: FileList | null = null;

  const removeAttachment = (fileName: string) => {
    // Filter out the file to remove
    const updatedFile = uploadedFiles.filter((file) => file.name !== fileName);

    // Update the state with the new list of files
    setUploadedFiles(updatedFile);
    handleInputChange("files", updatedFile);
    // Update the formData to reflect the removal
  };

  const readFile = (e: React.ChangeEvent<HTMLInputElement>, field) => {
    requesterFileList = e.target.files;
    if (requesterFileList) {
      console.log("file details", fileInfo.files[0]);
      const fileExtension = fileInfo.files[0].name.substring(
        fileInfo.files[0].name.lastIndexOf(".") + 1,
        fileInfo.files[0].name.length
      );
      const fileName =
        fileInfo.files[0].name
          .substring(0, fileInfo.files[0].name.lastIndexOf(".") + 1)
          .replace(/[&\/\\#~%":*. [\]!¤+`´^?<>|{}]/g, "") +
        "." +
        fileExtension;

      const newFile = {
        name: fileName,
        content: fileInfo.files[0],
      };

      // Add the new file to the existing state of uploaded files
      setUploadedFiles((prevFiles) => {
        const updatedFiles = [...prevFiles, newFile];
        console.log("uploadedFiles file details", updatedFiles);

        // Update formData using the latest updatedFiles
        setFormData((prev) => ({ ...prev, [field]: updatedFiles }));

        return updatedFiles;
      });
      // Update progress for the newly added file
      let currentProgress = 0;
      const interval = setInterval(() => {
        if (currentProgress >= 100) {
          clearInterval(interval);
        } else {
          currentProgress += 10;
          setUploadedFiles((prevFiles) =>
            prevFiles.map((file) =>
              file.name === newFile.name
                ? { ...file, progress: currentProgress }
                : file
            )
          );
        }
      }, 300);
    }
  };

  function handleInputChange(field: string, value: any) {
    setFormData((prev) => ({ ...prev, [field]: value }));
  }

  function handleFileChange(files: FileList | null) {
    setFormData((prev) => ({ ...prev, files }));
  }

  function validateForm() {
    const newErrors: { [field: string]: string } = {};
    //if (!formData.subject.trim()) newErrors.subject = isAr ? "" : "";
    //if (!formData.requestedBy.trim()) newErrors.requestedBy = isAr ? "" : "";
    if (!formData.requestedFor.trim())
      newErrors.requestedFor = isAr
        ? "مطلوب مطلوب"
        : "Requested for is required";
    if (!formData.serviceName.trim())
      newErrors.serviceName = isAr
        ? "اسم الخدمة مطلوب"
        : "service Name is required";
    if (!formData.hardwareType.trim())
      newErrors.hardwareType = isAr
        ? "نوع الأجهزة مطلوب"
        : "Hardware Type is required";
    if (formData.hardwareType === "IP Phone") {
      if (!formData.requiredAccess.trim())
        newErrors.requiredAccess = isAr
          ? "مطلوب الوصول مطلوب"
          : "Required Access is required";
      if (!formData.requiredFeatures.trim())
        newErrors.requiredFeatures = isAr
          ? "الميزات المطلوبة النوع مطلوب"
          : "Required Features Type is required";
    }

    if (!formData.officeLocation)
      newErrors.officeLocation = isAr
        ? "مطلوب موقع المكتب"
        : "Office Location is required";
    if (!formData.contactNumber)
      newErrors.contactNumber = isAr
        ? "رقم الاتصال مطلوب"
        : "Contact Number is required";
    if (!formData.description)
      newErrors.description = isAr ? "الوصف مطلوب" : "Description is required";
    // if (formData.files && formData.files.length > 10)
    //   newErrors.files = isAr ? "" : "";
    setErrors(newErrors);

    if (Object.keys(newErrors).length > 0) {
      // props.onErrorRequiredFields();
      return false;
    }
    return true;
  }

  async function handleSubmit() {
    // e.preventDefault();
    setErrors({});
    if (!validateForm()) return;
    await props.onSave(formData, formData.files).then((res) => {});
  }
  const displayName = props.userprofileAD?.displayName;

  let initials = "";
  if (displayName && displayName.trim()) {
    const parts = displayName.split(" ");
    initials = parts[0][0] + parts[parts.length - 1][0];
  } else {
    initials = "";
  }
  const peoplePickerContext: IPeoplePickerContext = {
    absoluteUrl: props.context.pageContext.web.absoluteUrl,
    msGraphClientFactory: props.context.msGraphClientFactory as any,
    spHttpClient: props.context.spHttpClient as any,
  };
  const _getPeoplePickerItems = async (selectedUserProfiles: any[]) => {
    if (selectedUserProfiles.length > 0) {
      const emails = selectedUserProfiles[0].id.split("|")[2];
      const text = selectedUserProfiles[0].text;
      const updatedErrors = { ...errors };
      if (text.trim()) {
        delete updatedErrors.requestedFor;
      }
      handleInputChange("requestedFor", text);
      handleInputChange("requestedFor_Email", emails);
      _getUserRecId(emails, "requestedFor_key");
      console.log("Selected Items:", selectedUserProfiles);
      setErrors(updatedErrors);
    } else {
      handleInputChange("requestedFor", "");
      handleInputChange("requestedFor_key", "");
      handleInputChange("requestedFor_Email", "");
    }
  };
  const _getUserRecId = async (email, columnkey) => {
    try {
      console.log("_getUserRecId function is called");
      const response = await fetch(props.UserRecIdApilink, {
        method: "GET",
        headers: {
          "Ocp-Apim-Subscription-Key": props.OcpApimKey,
          Email: email,
        },
      });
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
          console.log("requestRecId Hardware Request:", parsedData);
        } catch (e) {
          throw new Error("Failed to parse JSON: " + e.message);
        }
        let UserEmail = parsedData.value[0].PrimaryEmail;
        let RecId = parsedData.value[0].RecId;
        handleInputChange(columnkey, RecId);
      }
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Request failed: ${response.status} - ${errorText}`);
      }
    } catch (error: any) {
      console.error("Error getting UserRecId:", error);
    }
  };
  const updateFormData = (
    event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue: string | undefined,
    column: any
  ) => {
    // newValue is the updated text from the Fluent UI TextField
    const value = newValue ?? "";

    // Update formData
    setFormData((prev) => ({
      ...prev,
      [column]: value,
    }));

    // Remove the field's error if the user typed something valid
    setErrors((prevErrors) => {
      const newErrors = { ...prevErrors };
      if (newErrors[column] && value.trim() !== "") {
        delete newErrors[column];
      }
      return newErrors;
    });

    forceUpdate();
  };
  const updateFormDropData = (option: any, column: any, columnKey: any) => {
    setFormData((prev) => ({ ...prev, [columnKey]: option?.key as string }));
    setFormData((prev) => ({ ...prev, [column]: option?.text as string }));

    setErrors((prevErrors) => {
      const newErrors = { ...prevErrors };
      if (newErrors[column] && option) {
        delete newErrors[column];
      }
      return newErrors;
    });

    forceUpdate();
  };
  const forceUpdate = () => setForceUpdater((prev) => prev + 1);

  useEffect(() => {
    try {
      setTimeout(() => {
        const titleDiv = document.querySelector(".ms-Suggestions-title");
        if (titleDiv && isAr) {
          titleDiv.textContent = "اسماء مقترحه"; // Arabic for "Suggested People"
        }else{
           titleDiv.textContent = "اسماء مقترحه"; // "Suggested People"; 
        }
      }, 1000);
    } catch (error) {}
  }, [props]);
  return (
    <div className={!isAr ? "canvas" : "canvasar"}>
      <div className="maincontainer">
        <div className="data-forms wrapper">
          <div className="maincontainerwidthwarper">
            {/* Header: user info */}
            <div className="header-top">
              <div className="person-image">{initials}</div>
              <div>
                <div className="person-name">
                  {props.userprofileAD?.displayName}
                </div>
                <div className="person-description">
                  {props.userprofileAD?.jobTitle} | ID:{" "}
                  {props.EmpId ? props.EmpId : "N/A"}
                </div>
              </div>
            </div>

            <div className="textContainer">
              <h2 className="form-heading">
                {isAr
                  ? "يرجى ملء النموذج أدناه"
                  : "Please fill up the form below"}
              </h2>

              <div className="fieldContainer">
                {/* Requested By */}
                <TextField
                  type="text"
                  label={isAr ? "تم الطلب بواسطة" : "Requested By"}
                  className="form-text"
                  readOnly
                  value={props.userprofileAD?.displayName}
                />
                {/* Requested for */}
                <div
                  className={`people-picker-wrapper ${
                    errors.requestedFor ? "error-border" : ""
                  }`}
                >
                  <PeoplePicker
                    context={peoplePickerContext}
                    titleText={isAr ? "مطلوب ل *" : "Requested for *"}
                    personSelectionLimit={1}
                    defaultSelectedUsers={[formData.requestedFor_Email]}
                    groupName=""
                    showtooltip={true}
                    disabled={false}
                    searchTextLimit={3}
                    onChange={_getPeoplePickerItems}
                    principalTypes={[PrincipalType.User]}
                    resolveDelay={1000}
                    
                  />
                </div>
                <TextField
                  className={`form-text ${
                    errors.serviceName ? "error-border" : ""
                  }`}
                  // style={{ display: "none" }}
                  label={isAr ? "اسم الخدمة *" : "Service Name *"}
                  value={formData.serviceName}
                  readOnly
                  //onChange={(e) => handleInputChange("serviceName", e.currentTarget.value)}
                />

                <Dropdown
                  label={!isAr ? "Hardware Type *" : "نوع الأجهزة *"}
                  selectedKey={formData.hardwareType_key}
                  onChange={(_, option) =>
                    updateFormDropData(
                      option,
                      "hardwareType",
                      "hardwareType_key"
                    )
                  }
                  className={`dropdownfield ${
                    !formData.hardwareType ? "placeholder-gray" : ""
                  }  ${errors.hardwareType ? "error-field" : ""}`}
                  styles={{
                    dropdown: {
                      borderColor: errors.hardwareType ? "red" : undefined,
                    },
                  }}
                  options={HardWareTypeOptions}
                />
                {/* {errors.hardwareType && <div style={{ color: "red" }}>{errors.hardwareType}</div>}*/}

                {formData.hardwareType_key ===
                  "CDF1CF482DA14CC4910C91E6F04E390B" && (
                  <>
                    <div style={{ marginBottom: "55px" }}>
                      <Dropdown
                        label={
                          !isAr ? "Required Features *" : "الميزات المطلوبة *"
                        }
                        selectedKey={formData.requiredFeatures_key}
                        onChange={(_, option) =>
                          updateFormDropData(
                            option,
                            "requiredFeatures",
                            "requiredFeatures_key"
                          )
                        }
                        className={`dropdownfield ${
                          !formData.requiredFeatures ? "placeholder-gray" : ""
                        }  ${errors.requiredFeatures ? "error-field" : ""}`}
                        styles={{
                          dropdown: {
                            borderColor: errors.requiredFeatures
                              ? "red"
                              : undefined,
                          },
                        }}
                        options={requiredFeaturesOptions}
                      />
                    </div>
                    {/* <div style={{ marginBottom: "55px" }}>
                      <Dropdown
                        label={!isAr ? "Required Access *" : "الوصول المطلوب *"}
                        selectedKey={formData.requiredAccess}
                        onChange={(_, option) =>
                          updateFormDropData(
                            option,
                            "requiredAccess",
                            "requiredAccess_key"
                          )
                        }
                        className={`dropdownfield ${
                          !formData.requiredAccess ? "placeholder-gray" : ""
                        }  ${errors.requiredAccess ? "error-field" : ""}`}
                        styles={{
                          dropdown: {
                            borderColor: errors.requiredAccess
                              ? "red"
                              : undefined,
                          },
                        }}
                        options={[
                          { key: "", text: "Select Access...", disabled: true },
                          { key: "Mobile Calling", text: "Mobile Calling" },
                          {
                            key: "International Calling",
                            text: "International Calling",
                          },
                        ]}
                      />
                    </div> */}
                  </>
                )}
                <TextField
                  label={!isAr ? "Office Location *" : "موقع المكتب *"}
                  value={formData.officeLocation}
                  onChange={(ev, newValue) =>
                    updateFormData(ev, newValue, "officeLocation")
                  }
                  className={`form-text ${
                    errors.officeLocation ? "error-field" : ""
                  }`}
                />

                <TextField
                  label={!isAr ? "Contact Number *" : "رقم الاتصال *"}
                  value={formData.contactNumber}
                  onChange={(ev, newValue) => {
                    const value = newValue;
                    // Allow empty string or digits only
                    if (value === "" || /^\d+$/.test(value)) {
                      updateFormData(ev, newValue, "contactNumber");
                    }
                  }}
                  className={`form-text ${
                    errors.contactNumber ? "error-field" : ""
                  }`}
                  inputMode="numeric"
                />
              </div>
              <div className="description_div">
                <TextField
                  label={isAr ? "وصف *" : "Description *"}
                  multiline
                  rows={4}
                  type="text-area"
                  errorMessage={errors.Details}
                  className={`text-area ${
                    errors.description ? "error-field" : ""
                  }`}
                  value={formData.description}
                  onChange={(ev, newValue) =>
                    updateFormData(ev, newValue, "description")
                  }
                  styles={{
                    root: { color: "#555" },
                    fieldGroup: { border: "1px solid #ccc" },
                    field: { color: "#555" },
                  }}
                />
              </div>
              <Col className="mt-4">
                <div style={{ display: "flex", alignItems: "end" }}>
                  <label
                    style={{
                      marginRight: "4px",
                      marginTop: "24px",
                      fontSize: "12px",
                      fontFamily: "Segoe UI",
                      color: "#555555",
                      fontWeight: "500",
                      marginBottom: "11.5px",
                    }}
                  >
                    {isAr
                      ?  "مستندات او صور موضحه اختياري"
                      : "Any documents or pictures (optional)"}
                  </label>
                </div>

                <div className="attachment-container">
                  <div className="attachment-placeholder">
                    <img
                      className="attachment-icon"
                      src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACgAAAAoCAYAAACM/rhtAAAACXBIWXMAAAsTAAALEwEAmpwYAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAKoSURBVHgB7ZnbjdpAFIaPDYLX7WDdQUBcJJ4CFWRTQUgHbAVABbAVQCpIOljyhIS4leAO4rwB4pL/sMcbxxdij8dWFO0vjcY7c8Z8mjOeOXPWoAgtFotKsVgc4bGCckfpZO/3+06r1bIpoYywxuVy+WCa5kTAHJSfpK57qZUgA4Cbzca6XC7PeOT6CaCDarXqkKLW67WdBtL0N5zP567ATWu1Wi8NnE9bfm+5XH7GJMReMgFAwzDeXztM8wtpFN7bIYFkD8WFNKM6drudTRrFnhBIG6USF9KkHBUC+fVvY3IFZAHS9kC2V6vV5JZ9boDz+dxyn72QqLu3IDMHhBu/cV0qlfre9hDIUdj4ImUs7AZjQH5gCOyJbXpx7VVof7VDfw+QDra24R/jKWN5Zuo7ioXS9hWLfkN2/eMzn0EWQzKMbCuVMBs5vQLSCggX9VDdw02PYf1yKs3C+uD+sGZ9LgZcHy4ayVqakCZpARS4gfu3fJV90qDUgD44N7DgE2OgAzIVIOLGTy4cFvlnkrjxeDx2dEEqA0pQOxW4R3wYU7ev2WxuT6fTR34WyB4pSgmQrwMScTPcEHBjv02j0ZjJrDLkiGebFKQEWCgUHlDdCdwgyo5nlWeXXiCrpCAlQIbiH7wF57Ed80nCVwdSkPJGjU13m8B2RorKPR5MqjfAtPrnAXWHWz9QLqRRWgElMNUqrYAasxCv+r/WoBz67yiFcPRt6/X6U1z7RIBYY3zgVyiF8A4bVWaAHEJZlE6xj0hWIkC5ndmUo8I+kmtUjPSvRTkJ11F32QR2gQAgFvGMa8R8Wi49cYTf7EkdcH8AUMJ4myTzxNEzZSROKElOhj8+53A4DP02oUl0b56a8pHDFy2+y/g7jKgRAjkgPf+GiBRnvzBz46jE+i8JiDR7F2tlUAAAAABJRU5ErkJggg=="
                      alt="Attachment Icon"
                    />
                    {isAr
                      ? "إرفاق الملف بتنسيق PNG أو JPG أو PDF (اختياري)"
                      : "Attach file in PNG, JPG, or PDF format (optional)"}
                    <input
                      type="file"
                      // ref={inputRef}
                      multiple={true}
                      ref={(element) => {
                        fileInfo = element;
                      }}
                      onChange={(e) => {
                        readFile(e, "files");
                      }}
                    />
                  </div>
                  <span style={{ color: "red" }}>
                    {errors.files || showErrorUpload}
                  </span>
                </div>

                {uploadedFiles.map((file, index) => (
                  <div key={index}>
                    <div className="uploadeditems">
                      <strong>{file.name}</strong>
                      <div className="progresscontainer">
                        <div
                          className="progressbar"
                          id="progressbar"
                          style={{ width: `${file["progress"]}%` }} // Each file has its own progress
                        ></div>
                      </div>
                      <div
                        className="cancelbtn"
                        onClick={() => {
                          removeAttachment(file.name); // Pass the file name to remove it
                        }}
                      >
                        X
                      </div>
                    </div>
                  </div>
                ))}
                {/* <p style={{ color: "gray" }}>
                  {!isAr
                    ? "# You can upload up to 10 documents or images."
                    : "يمكنك تحميل ما يصل إلى 10 مستندات أو صور."}
                </p> */}
              </Col>
              <div className="buttonContainer">
                <PrimaryButton
                  onClick={() => {
                    handleSubmit();
                  }}
                  styles={{ root: { fontSize: "20px" } }}
                  text={!isAr ? "Submit" : "تقديم"}
                  className="submit-formbtn"
                />
                <DefaultButton
                  text={isAr ? "مسح" : "Clear"}
                  className="cancel-formbtn"
                  onClick={() => {
                    setFormData({
                      subject: "",
                      requestedFor: "",
                      requestedFor_Email: "",
                      requestedFor_key: "",
                      serviceName: isAr ? "خدمات الأجهزة" : "Hardware Services",
                      hardwareType: "",
                      hardwareType_key: "",
                      requiredFeatures: "",
                      requiredFeatures_key: "",
                      requiredAccess: "",
                      requiredAccess_key: "",
                      officeLocation: null,
                      contactNumber: "",
                      description: "",
                      files: null,
                    });
                    setShowErrorUpload("");
                    setErrors({});
                    setUploadedFiles([]);
                    fileInfo = null;
                    if (inputRef.current) inputRef.current.value = "";
                  }}
                />
              </div>
            </div>
          </div>
        </div>
      </div>
      {/* <div className="testelement"></div>*/}
    </div>
  );
};

export default HardwareRequestUIForm;
