/*eslint-disable @typescript-eslint/no-explicit-any*/
/*eslint-disable @typescript-eslint/explicit-function-return-type*/
/*eslint-disable @typescript-eslint/no-floating-promises*/
/* eslint-disable @typescript-eslint/no-unused-vars */
import * as React from "react";
import styles from "../ElnSystem.module.scss";
import { CloseOutlined, SaveOutlined, EditOutlined } from "@ant-design/icons";

import { Input, Select, Form, Button, Upload, message, Radio } from "antd";
import { sp } from "@pnp/sp/presets/all";
import {
  addSharePointItem,
  addFileInSharepoint,
} from "../../Services/SharepointServices";
// import { getSharePointData } from "../../Services/SharepointServices";
interface ELNFormProps {
  onSubmit?: (values: any) => void;
  onCancel?: () => void;
  mode?: "Create" | "Editable";
  initialValues?: any;
  userloginDetails?: {
    name?: string;
    email?: string;
    department?: string;
  };
  form?: any; // <-- Accept form instance from parent
  context: any; // <-- Add context property for SharePoint context
}

const { Option } = Select;

const ELNForm: React.FC<ELNFormProps> = (props) => {
  const elnDepartmentList = "ELN Department Master";
  const elnRequestTypeList = "Master - ELN Request Type";
  const operationalList = "ELN Operational List";
  const elnDocLibrary = "ELN Documents";
  const elnAdminLibrary = "ELNAdmin Documents";

  const { onSubmit, onCancel, mode = "Create", initialValues } = props;
  const [formInstance] = Form.useForm();
  const form = props.form || formInstance;
  const [departments, setDepartments] = React.useState<string[]>([]);
  const [departmentData, setDepartmentData] = React.useState<any[]>([]); // Store full department objects
  const [loadingDepartments, setLoadingDepartments] = React.useState(false);
  const [requestTypes, setRequestTypes] = React.useState<string[]>([]);
  const [loadingRequestTypes, setLoadingRequestTypes] = React.useState(false);
  const [isELNAdmin, setIsELNAdmin] = React.useState(false);
  const [supportingFileList, setSupportingFileList] = React.useState<any[]>([]);
  const [adminSupportingFileList, setAdminSupportingFileList] = React.useState<
    any[]
  >([]);

  console.log("ELNForm props:", props);

  React.useEffect(() => {
    // Fetch department master list
    const fetchDepartments = async () => {
      setLoadingDepartments(true);
      try {
        const items = await sp.web.lists
          .getByTitle(elnDepartmentList)
          .items.select(
            "Title",
            "IsActive",
            "ELN_x0020_Spoc/Id",
            "ELN_x0020_Spoc/Title",
            "ELN_x0020_Spoc/EMail",
            "RDIT_x0020_Spoc/Id",
            "RDIT_x0020_Spoc/Title",
            "RDIT_x0020_Spoc/EMail"
          )
          .filter("IsActive eq 'Yes'")
          .expand("ELN_x0020_Spoc", "RDIT_x0020_Spoc")

          .get();
        setDepartmentData(items); // Store full objects
        console.log("Fetched departments:", items);

        setDepartments(items.map((item: any) => item.Title));
      } catch (err) {
        message.error("Failed to load departments");
      } finally {
        setLoadingDepartments(false);
      }
    };
    // Fetch request types
    const fetchRequestTypes = async () => {
      setLoadingRequestTypes(true);
      try {
        const items = await sp.web.lists
          .getByTitle(elnRequestTypeList)
          .items.select("Title")
          .get();
        console.log("Fetched request types:", items);
        setRequestTypes(items.map((item: any) => item.Title));
      } catch (err) {
        message.error("Failed to load request types");
      } finally {
        setLoadingRequestTypes(false);
      }
    };
    fetchDepartments();
    fetchRequestTypes();
  }, []);
  React.useEffect(() => {
    const setFormAndAdmin = async () => {
      if (mode === "Create" && props.userloginDetails) {
        const { name, email, department } = props.userloginDetails;
        form.setFieldsValue({
          Requester: name || "",
          RequesterEmail: email || "",
          Function: department || "",
        });
        setSupportingFileList([]);
        form.setFieldsValue({ SupportingDocuments: [] });
        setIsELNAdmin(false);
      } else if (initialValues && mode === "Editable") {
        form.setFieldsValue({
          Requester: initialValues.Title || "",
          RequesterEmail: initialValues.RequesterEmail || "",
          Function: initialValues.FunctionName || "",
          Department: initialValues.Department || "",
          ELNSPOCs: initialValues.ELNSpoc || "",
          ELNSPOCsEmail: initialValues.ELNSpocEmail || "",
          RDITSPOCs: initialValues.RDITSpoc || "",
          RDITSPOCsEmail: initialValues.RDITSpocEmail || "",

          ExtNo: initialValues.ExtNo || "",
          ELNSpocEmail: initialValues.ELNSPOCsEmail || "",
          ELNRefNo: initialValues.ELNRefNo || "",
          RequestType: initialValues.RequestType || "",
          ChangeRequest: initialValues.Description || "",
          ChangeRequestApproval:
            initialValues.ChangeRequestApprovalStatus || "",
          RejectionComments: initialValues.RejectionComments || "",
          ChangesRequstDoneOrNot: initialValues.ELNAdminApprovalStatus || "",
          ELNAdminComments: initialValues.ELNAdminComments || "",
        });

        // Check ELN Admin group
        if (props.userloginDetails?.email) {
          try {
            const currentUser = await sp.web.currentUser.get();
            const groups = await sp.web.siteUsers
              .getById(currentUser.Id)
              .groups.get();
            const isAdmin = groups.some((g: any) => g.Title === "ELN Admin");
            setIsELNAdmin(isAdmin);
          } catch (err) {
            setIsELNAdmin(false);
          }
        } else {
          setIsELNAdmin(false);
        }

        // Fetch supporting documents from elnDocLibrary
        if (initialValues.ID) {
          try {
            const files = await sp.web.lists
              .getByTitle(elnDocLibrary)
              .items.filter(`ELNRequestID eq '${initialValues.ID}'`)
              .select("ID", "FileLeafRef", "FileRef", "Title")
              .get();

            const fileList = files.map((file: any, idx: number) => ({
              uid: String(file.ID),
              name: file.FileLeafRef,
              status: "done",
              url: file.FileRef,
            }));

            setSupportingFileList(fileList);
            form.setFieldsValue({ SupportingDocuments: fileList });
          } catch {
            setSupportingFileList([]);
            form.setFieldsValue({ SupportingDocuments: [] });
          }

          // Fetch admin supporting documents from elnAdminLibrary
          try {
            const adminFiles = await sp.web.lists
              .getByTitle(elnAdminLibrary)
              .items.filter(`ELNRequestID eq '${initialValues.ID}'`)
              .select("ID", "FileLeafRef", "FileRef", "Title")
              .get();
            const adminFileList = adminFiles.map((file: any) => ({
              uid: String(file.ID),
              name: file.FileLeafRef,
              status: "done",
              url: file.FileRef,
            }));
            form.setFieldsValue({
              AdminSupportingDocuments: adminFileList,
            });
            setAdminSupportingFileList(adminFiles);
          } catch {
            form.setFieldsValue({ AdminSupportingDocuments: [] });
            setAdminSupportingFileList([]);
          }
        }
      } else {
        setSupportingFileList([]);
        form.setFieldsValue({ SupportingDocuments: [] });
        setAdminSupportingFileList([]);
        form.setFieldsValue({ AdminSupportingDocuments: [] });

        setIsELNAdmin(false);
      }
    };

    setFormAndAdmin();
  }, [mode, form, props.userloginDetails, props.initialValues]);
  //   React.useEffect(() => {
  //     const checkELNAdminGroup = async () => {

  //     };
  //     checkELNAdminGroup();
  //   }, [mode, props.userloginDetails?.email]);

  const handleSubmit = async (values: any) => {
    try {
      const data = {
        Title: values.Requester,
        FunctionName: values.Function,
        Description: values.ChangeRequest,
        RequesterEmail: values.RequesterEmail,
        Department: values.Department,
        ExtNo: values.ExtNo,
        ELNSpoc: values.ELNSPOCs,
        ELNSpocEmail: values.ELNSPOCsEmail,
        RDITSpoc: values.RDITSPOCs,
        RDITSpocEmail: values.RDITSPOCsEmail,
        ELNRefNo: values.ELNRefNo,
        RequestType: values.RequestType,
        // Status: "Open",
        Status: "Pending with Group Leader",
        ChangeRequestFlag: "Yes",
        NeedMoreInfo: "No",
      };

      const savedItem = await addSharePointItem(
        props.context.pageContext.web.absoluteUrl,
        operationalList,
        data
      );

      if (!savedItem?.ID) {
        throw new Error("Failed to save main item.");
      }

      // 2. Update RequestNo
      const itemId = savedItem.ID;
      const currentYear = new Date().getFullYear();
      const requestNo = `ELN-${itemId}-${currentYear}`;
      await sp.web.lists
        .getByTitle(operationalList)
        .items.getById(itemId)
        .update({ RequestNumber: requestNo, RunWF: "Yes" });

      // 3. Handle attachment upload (if any)
      const attachmentField = values.SupportingDocuments;
      if (Array.isArray(attachmentField) && attachmentField.length > 0) {
        for (const fileObj of attachmentField) {
          if (fileObj?.originFileObj) {
            const file = fileObj.originFileObj;
            const updatedMetadata = {
              Title: `Supporting Document for ${itemId}`,
              ELNRequestID: String(itemId),
              // Add more metadata fields as needed
            };
            const filterQuery = "";
            const selectedValues = "Title,FileRef";

            await addFileInSharepoint(
              file,
              updatedMetadata,
              elnDocLibrary,
              filterQuery,
              selectedValues
            );
          }
        }
      }

      message.success("Request submitted successfully!");
      if (onSubmit) onSubmit(values);
      if (onCancel) onCancel();
      form.resetFields();
    } catch (error) {
      message.error("Failed to submit request");
    }
  };

  const handleUpdate = async () => {
    try {
      // Only proceed if Status is 'Pending with Group Leader' and in Editable mode
      if (
        mode === "Editable" &&
        initialValues?.Status === "Pending with Group Leader"
      ) {
        const itemId = initialValues.ID;
        const approval = form.getFieldValue("ChangeRequestApproval");
        const rejectionComments = form.getFieldValue("RejectionComments");
        await sp.web.lists
          .getByTitle(operationalList)
          .items.getById(itemId)
          .update({
            RunWF: "Yes",
            ChangeRequestApprovalStatus: approval,
            Status:
              approval === "Reject"
                ? "Rejected by Group Leader"
                : "Pending with ELN Administrator",
            RejectionComments: approval === "Reject" ? rejectionComments : "",
          });
        message.success("Request updated and sent to ELN Administrator!");
        if (onSubmit) onSubmit(form.getFieldsValue());
        if (onCancel) onCancel();
      }
      if (
        mode === "Editable" &&
        initialValues?.Status === "Pending with ELN Administrator"
      ) {
        const itemId = initialValues.ID;
        const adminComments = form.getFieldValue("ELNAdminComments");
        const adminAction = form.getFieldValue("ChangesRequstDoneOrNot");
        // Upload admin supporting documents if present
        const adminFiles = form.getFieldValue("AdminSupportingDocuments");
        if (Array.isArray(adminFiles) && adminFiles.length > 0) {
          for (const fileObj of adminFiles) {
            if (fileObj?.originFileObj) {
              const file = fileObj.originFileObj;
              const updatedMetadata = {
                Title: `Admin Supporting Document for ${itemId}`,
                ELNRequestID: String(itemId),
              };
              const filterQuery = "";
              const selectedValues = "Title,FileRef";
              try {
                await addFileInSharepoint(
                  file,
                  updatedMetadata,
                  elnAdminLibrary,
                  filterQuery,
                  selectedValues
                );
              } catch (err) {
                message.error(
                  `Failed to upload admin supporting document: ${file.name}`
                );
              }
            }
          }
        }
        await sp.web.lists
          .getByTitle(operationalList)
          .items.getById(itemId)
          .update({
            RunWF: "Yes",
            ELNAdminComments: adminComments,
            ELNAdminApprovalStatus: adminAction,
            Status:
              adminAction === "Yes" ? "Completed" : "Rejected by ELN Admin",
          });
        message.success("Request updated by ELN Admin!");
        if (onSubmit) onSubmit(form.getFieldsValue());
        if (onCancel) onCancel();
      }
    } catch (error) {
      message.error("Failed to update request");
    }
  };

  // Handler for Department change
  const handleDepartmentChange = (deptTitle: string) => {
    const dept = departmentData.find((d: any) => d.Title === deptTitle);
    if (dept && Array.isArray(dept.ELN_x0020_Spoc)) {
      const emails = dept.ELN_x0020_Spoc.map((spoc: any) => spoc.EMail)
        .filter(Boolean)
        .join(";");
      const titles = dept.ELN_x0020_Spoc.map((spoc: any) => spoc.Title)
        .filter(Boolean)
        .join(", ");

      const rditEmails = dept.RDIT_x0020_Spoc.map(
        (editSpoc: any) => editSpoc.EMail
      )
        .filter(Boolean)
        .join(";");
      const rditTitles = dept.RDIT_x0020_Spoc.map(
        (editSpoc: any) => editSpoc.Title
      )
        .filter(Boolean)
        .join(", ");

      form.setFieldsValue({ ELNSPOCsEmail: emails });
      form.setFieldsValue({ ELNSPOCs: titles });
      form.setFieldsValue({ RDITSPOCs: rditTitles });
      form.setFieldsValue({ RDITSPOCsEmail: rditEmails });
    } else {
      form.setFieldsValue({ ELNSPOCsEmail: "" });
      form.setFieldsValue({ ELNSPOCs: "" });
      form.setFieldsValue({ RDITSPOCs: "" });
      form.setFieldsValue({ RDITPOCsEmail: "" });
    }
  };

  return (
    <Form
      form={form}
      layout="vertical"
      onFinish={handleSubmit}
      //   style={{ maxWidth: 900, margin: "0 auto" }}
    >
      <div style={{ display: "flex", gap: 16 }}>
        <Form.Item
          label="Requester"
          name="Requester"
          rules={[{ required: true, message: "Please enter requester name" }]}
          style={{ flex: 1 }}
        >
          <Input placeholder="Requester" disabled />
        </Form.Item>
        <Form.Item
          label="Requester Email"
          name="RequesterEmail"
          rules={[{ required: true, message: "Please enter requester email" }]}
          style={{ flex: 1 }}
        >
          <Input
            placeholder="Requester Email"
            type="email"
            disabled
            value={initialValues?.RequesterEmail || ""}
          />
        </Form.Item>
        <Form.Item
          label="Function"
          name="Function"
          rules={[{ required: true, message: "Please enter function" }]}
          style={{ flex: 1 }}
        >
          <Input
            placeholder="Function"
            disabled={
              (props.userloginDetails && props.userloginDetails.department) ||
              mode === "Editable"
            }
          />
        </Form.Item>
        <Form.Item
          label="Department"
          name="Department"
          rules={[{ required: true, message: "Please enter department" }]}
          style={{ flex: 1 }}
        >
          <Select
            placeholder="Select Department"
            loading={loadingDepartments}
            disabled={mode === "Editable"}
            showSearch
            optionFilterProp="children"
            onChange={handleDepartmentChange}
          >
            {departments.map((dept) => (
              <Select.Option key={dept} value={dept}>
                {dept}
              </Select.Option>
            ))}
          </Select>
        </Form.Item>
      </div>

      <div style={{ display: "flex", gap: 16 }}>
        <Form.Item
          label="ELN SPOC's"
          name="ELNSPOCs"
          rules={[{ required: true, message: "Please enter ELN SPOC's" }]}
          style={{ flex: 1 }}
        >
          <Input placeholder="ELN SPOC's" disabled />
        </Form.Item>
        <Form.Item
          label="ELN SPOC's Email"
          name="ELNSPOCsEmail"
          rules={[{ required: true, message: "Please enter ELN SPOC's Email" }]}
          style={{ flex: 1 }}
        >
          <Input placeholder="ELN SPOC's" disabled />
        </Form.Item>

        <Form.Item
          label="RDIT SPOC's"
          name="RDITSPOCs"
          rules={[{ required: true, message: "Please enter RDIT SPOC's" }]}
          style={{ flex: 1 }}
        >
          <Input placeholder="RDIT SPOC's" disabled />
        </Form.Item>
        <Form.Item
          label="RDIT SPOC's Email"
          name="RDITSPOCsEmail"
          rules={[
            { required: true, message: "Please enter RDIT SPOC's Email" },
          ]}
          style={{ flex: 1 }}
        >
          <Input placeholder="RDIT SPOC's" disabled />
        </Form.Item>
      </div>
      <div style={{ display: "flex", gap: 16 }}>
        <Form.Item
          label="Ext No."
          name="ExtNo"
          rules={[{ required: true, message: "Please enter extension number" }]}
          style={{ flex: 1 }}
        >
          <Input
            placeholder="Ext No."
            type="number"
            disabled={mode === "Editable"}
          />
        </Form.Item>
        <Form.Item
          label="ELN Reference No. (Experiment No., Protocol No. etc)"
          name="ELNRefNo"
          rules={[
            { required: true, message: "Please enter ELN Reference No." },
          ]}
          style={{ flex: 1 }}
        >
          <Input
            placeholder="ELN Reference No."
            disabled={mode === "Editable"}
          />
        </Form.Item>
        <Form.Item
          label="Request Type"
          name="RequestType"
          rules={[{ required: true, message: "Please select request type" }]}
          style={{ flex: 1 }}
        >
          <Select
            placeholder="Select Request Type"
            disabled={mode === "Editable"}
            loading={loadingRequestTypes}
          >
            {requestTypes.map((type) => (
              <Option key={type} value={type}>
                {type}
              </Option>
            ))}
          </Select>
        </Form.Item>
        {/* <Form.Item
          label="Upload Supporting Document"
          name="SupportingDocuments"
          valuePropName="fileList"
          getValueFromEvent={(e) => (Array.isArray(e) ? e : e && e.fileList)}
          style={{ flex: 1 }}
        >
          <Upload
            name="file"
            accept=".pdf,.jpg,.jpeg,.png,.docx,.doc,.pptx,.ppt,.xlsx,.xls"
            multiple
            beforeUpload={(file) => {
              const isValid =
                /\.(pdf|jpg|jpeg|png|docx|doc|pptx|ppt|xlsx|xls)$/i.test(
                  file.name
                );
              if (!isValid) {
                message.error("Unsupported file type.");
              }
              return isValid || Upload.LIST_IGNORE;
            }}
            showUploadList={true}
            disabled={mode === "Editable"}
          >
            <Button>Select Files</Button>
          </Upload>
        </Form.Item> */}

        <Form.Item
          label="Upload Supporting Document"
          name="SupportingDocuments"
          valuePropName="fileList"
          getValueFromEvent={(e) => (Array.isArray(e) ? e : e && e.fileList)}
          style={{ flex: 1 }}
        >
          <Upload
            name="file"
            accept=".pdf,.jpg,.jpeg,.png,.docx,.doc,.pptx,.ppt,.xlsx,.xls"
            multiple
            fileList={supportingFileList}
            showUploadList={{
              showRemoveIcon: false, // Hide remove in editable mode
              showPreviewIcon: true,
              showDownloadIcon: true,
            }}
            beforeUpload={() => false} // Prevent upload in Editable mode
            disabled={mode === "Editable"}
            onPreview={(file) => {
              window.open(file.url || file.thumbUrl, "_blank");
            }}
            listType="text"
          >
            {mode !== "Editable" && <Button>Select Files</Button>}
          </Upload>
        </Form.Item>
        <Form.Item
          label="Change Request"
          name="ChangeRequest"
          rules={[
            { required: true, message: "Please enter change request details" },
          ]}
          style={{ flex: 1 }}
        >
          <Input.TextArea
            placeholder="Change Request"
            rows={4}
            disabled={mode === "Editable"}
          />
        </Form.Item>
      </div>

      {/* Change Request Approval Section - Only show if GroupLeaderEmail matches user email or ELN Admin for ELN Admin status */}
      
      {mode === "Editable" &&
        (
            (initialValues?.Status === "Pending with Group Leader" &&
        initialValues?.GroupLeaderEmail?.toLowerCase() === props.userloginDetails?.email?.toLowerCase()) ||
        initialValues?.Status === "Pending with ELN Administrator" ||
        initialValues?.Status === "Rejected by Group Leader" ||
        initialValues?.Status === "Rejected by ELN Admin" ||
        initialValues?.Status === "Completed") && (
        <div
          style={{
            marginBottom: 24,
            border: "1px solid #e8e8e8",
            padding: 10,
            borderRadius: 4,
          }}
        >
          <h3 className={styles.heading}>
            Change Request Approval (By Group Leader)
          </h3>
          <div style={{ display: "flex", gap: 30 }}>
            {/* <div style={{ display: "flex", gap:4}}> */}
            <Form.Item
              label="Change Request Approval"
              name="ChangeRequestApproval"
              rules={[
                {
                  required: true,
                  message: "Please select approval status",
                },
              ]}
              //   style={{ flex: 3 }}
            >
              <Radio.Group>
                <Radio
                  value="Approve"
                  disabled={
                    !(
                      mode === "Editable" &&
                      initialValues?.Status === "Pending with Group Leader" &&
                      initialValues?.GroupLeaderEmail?.toLowerCase() ===
                        props.userloginDetails?.email?.toLowerCase()
                    )
                  }
                >
                  Approve
                </Radio>
                <Radio
                  value="Reject"
                  disabled={
                    !(
                      mode === "Editable" &&
                      initialValues?.Status === "Pending with Group Leader" &&
                      initialValues?.GroupLeaderEmail?.toLowerCase() ===
                        props.userloginDetails?.email?.toLowerCase()
                    )
                  }
                >
                  Reject
                </Radio>
              </Radio.Group>
            </Form.Item>
            {/* Show Rejection Comments if Reject is selected, using dependencies for reactivity */}
            <Form.Item
              noStyle
              shouldUpdate={(prev, curr) =>
                prev.ChangeRequestApproval !== curr.ChangeRequestApproval
              }
            >
              {({ getFieldValue }) =>
                getFieldValue("ChangeRequestApproval") === "Reject" && (
                  <Form.Item
                    label="Rejection Comments"
                    name="RejectionComments"
                    rules={[
                      {
                        required: true,
                        message: "Please enter rejection comments",
                      },
                    ]}
                    // style={{ flex: 1 }}
                  >
                    <Input.TextArea
                      placeholder="Enter rejection comments"
                      rows={3}
                      disabled={
                        !(
                          mode === "Editable" &&
                          initialValues?.Status ===
                            "Pending with Group Leader" &&
                          initialValues?.GroupLeaderEmail?.toLowerCase() ===
                            props.userloginDetails?.email?.toLowerCase()
                        )
                      }
                    />
                  </Form.Item>
                )
              }
            </Form.Item>
            {/* </div> */}
          </div>
        </div>
      )}

      {/* ELN Admin Change Request Section */}
      {((mode === "Editable" &&
        initialValues?.Status === "Pending with ELN Administrator" &&
        isELNAdmin) ||
        initialValues?.Status === "Rejected by ELN Admin" ||
        initialValues?.Status === "Completed") && (
        <div
          style={{
            marginBottom: 24,
            border: "1px solid #e8e8e8",
            padding: 10,
            borderRadius: 4,
          }}
        >
          <h3 className={styles.heading}>Change Request (By ELN Admin)</h3>
          <div style={{ display: "flex", gap: 30 }}>
            <Form.Item
              label="Changes Requst Done?"
              name="ChangesRequstDoneOrNot"
              rules={[{ required: true, message: "Please select an action" }]}
              // style={{ flex: 1 }}
            >
              <Radio.Group>
                <Radio
                  value="Yes"
                  disabled={
                    !(
                      mode === "Editable" &&
                      initialValues?.Status ===
                        "Pending with ELN Administrator" &&
                      isELNAdmin
                    )
                  }
                >
                  Yes
                </Radio>
                <Radio
                  value="No"
                  disabled={
                    !(
                      mode === "Editable" &&
                      initialValues?.Status ===
                        "Pending with ELN Administrator" &&
                      isELNAdmin
                    )
                  }
                >
                  No
                </Radio>
              </Radio.Group>
            </Form.Item>
            <Form.Item
              noStyle
              shouldUpdate={(prev, curr) =>
                prev.ChangesRequstDoneOrNot !== curr.ChangesRequstDoneOrNot
              }
            >
              {({ getFieldValue }) => (
                <Form.Item
                  label={
                    getFieldValue("ChangesRequstDoneOrNot") === "Yes"
                      ? "ELN Admin Changes Request Done Comments"
                      : "ELN Admin Changes Request Not Done Comments"
                  }
                  name="ELNAdminComments"
                  rules={[{ required: true, message: "Please enter comments" }]}
                  // style={{ flex: 1 }}
                >
                  <Input.TextArea
                    placeholder="Enter comments"
                    rows={3}
                    disabled={
                      !(
                        mode === "Editable" &&
                        initialValues?.Status ===
                          "Pending with ELN Administrator" &&
                        isELNAdmin
                      )
                    }
                  />
                </Form.Item>
              )}
            </Form.Item>
            <Form.Item
              label="Upload Supporting Document"
              name="AdminSupportingDocuments"
              valuePropName="fileList"
              getValueFromEvent={(e) =>
                Array.isArray(e) ? e : e && e.fileList
              }
            //   style={{ flex: 1 }}
            >
              <Upload
                name="file"
                accept=".pdf,.jpg,.jpeg,.png,.docx,.doc,.pptx,.ppt,.xlsx,.xls"
                multiple
                fileList={adminSupportingFileList}
                showUploadList={{
                  showRemoveIcon: false, // Hide remove in editable mode
                  showPreviewIcon: true,
                  showDownloadIcon: true,
                }}
                beforeUpload={() => false} // Prevent upload in Editable mode
                disabled={
                  mode === "Editable"
                    ? !(
                        initialValues?.Status ===
                          "Pending with ELN Administrator" && isELNAdmin
                      )
                    : false
                }
                onPreview={(file) => {
                  window.open(file.url || file.thumbUrl, "_blank");
                }}
                listType="text"
              >
                {mode === "Editable" &&
                initialValues?.Status === "Pending with ELN Administrator" &&
                isELNAdmin ? (
                  <Button>Select Files</Button>
                ) : null}
              </Upload>
            </Form.Item>
          </div>
        </div>
      )}

      <Form.Item>
        {mode !== "Editable" && (
          <Button
            icon={<SaveOutlined />}
            className={styles.primaryButton}
            type="primary"
            htmlType="submit"
            style={{ marginRight: 8 }}
          >
            Submit
          </Button>
        )}
        {mode === "Editable" &&
          ((initialValues?.Status === "Pending with Group Leader" &&
            initialValues?.GroupLeaderEmail?.toLowerCase() ===
              props.userloginDetails?.email?.toLowerCase()) ||
            (initialValues?.Status === "Pending with ELN Administrator" &&
              (initialValues?.GroupLeaderEmail?.toLowerCase() ===
                props.userloginDetails?.email?.toLowerCase() ||
                isELNAdmin))) && (
            <Button
              icon={<EditOutlined />}
              className={styles.secondaryButton}
              type="primary"
              onClick={handleUpdate}
              style={{ marginRight: 8 }}
            >
              Update
            </Button>
          )}
        <Button
          // onClick={onCancel}
          icon={<CloseOutlined />}
          className={styles.cancelBtn}
          onClick={() => {
            form.resetFields();
            if (onCancel) onCancel();
          }}
        >
          Cancel
        </Button>
      </Form.Item>
    </Form>
  );
};

export default ELNForm;
