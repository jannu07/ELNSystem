/*eslint-disable @typescript-eslint/no-explicit-any*/
/*eslint-disable @typescript-eslint/no-floating-promises*/
/*eslint-disable @typescript-eslint/explicit-function-return-type*/
/*eslint-disable @rushstack/security/no-unsafe-regexp */

import * as React from "react";
import styles from "./ElnSystem.module.scss";
import type { IElnSystemProps } from "./IElnSystemProps";
// import { escape } from '@microsoft/sp-lodash-subset';
import { useState, useEffect, useCallback } from "react";
import { sp } from "@pnp/sp/presets/all";
import { Table, Input, Spin, Drawer, Button, Form } from "antd";
import { SearchOutlined, FormOutlined, PlusOutlined } from "@ant-design/icons";
import ELNForm from "./ELNForm/ELNForm";

export default function ElnSystem(
  props: IElnSystemProps
): React.ReactElement<IElnSystemProps> {
  // console.log("ELNDashboard props:", props);

  const operationalList = "ELN Operational List";

  const [loading, setLoading] = useState<boolean>(true);
  const [items, setItems] = useState<any[]>([]);
  const [allItems, setAllItems] = useState<any[]>([]); // <-- Add this line
  const [isDrawerVisible, setIsDrawerVisible] = useState(false);
  const [drawerMode, setDrawerMode] = useState<"Create" | "Editable">("Create");
  const [editRow, setEditRow] = useState<any | null>(null);
  const [form] = Form.useForm();
  const [autoOpened, setAutoOpened] = useState(false);

/*  function getQueryParam(key: string): string | null {
    if (typeof window !== "undefined") {
      const urlParams = new URLSearchParams(window.location.search);
      // Also support /?itemID=123 and /?mode=Editable/itemID=123
      if (urlParams.has(key)) return urlParams.get(key);
      // Support path-ish params e.g. mode=Editable/itemID=85
      const raw = window.location.search + window.location.hash;
      const match = raw.match(new RegExp(`${key}=(\\d+)`));
      if (match) return match[1];
    }
    return null;
  }
*/

  function getQueryParam(key: string): string | null {
    if (typeof window !== "undefined") {
      const urlParams = new URLSearchParams(window.location.search);

      if (urlParams.has(key)) return urlParams.get(key);

      let foundValue: string | null = null;
      urlParams.forEach((paramValue, paramKey) => {
        if (foundValue !== null) return;
        const decoded = decodeURIComponent(paramValue);
        const match = decoded.match(new RegExp(`${key}=([\\w-]+)`));
        if (match) foundValue = match[1];
      });
      if (foundValue) return foundValue;

      const raw = decodeURIComponent(
        window.location.search + window.location.hash
      );
      const match = raw.match(new RegExp(`${key}=([\\w-]+)`));
      if (match) return match[1];
    }
    return null;
  }

  const fetchAllItemsFromList = async (
    listTitle: string,
    selectFields: string[],
    expandFields: string[] = []
  ): Promise<any[]> => {
    let allItems: any[] = [];
    const batchSize = 4999;
    let lastId = 0;
    let hasMore = true;

    while (hasMore) {
      let query = sp.web.lists
        .getByTitle(listTitle)
        .items.select(...selectFields)
        .orderBy("ID", true)
        .top(batchSize)
        .filter(`ID gt ${lastId}`);

      if (expandFields.length > 0) {
        query = query.expand(...expandFields);
      }

      const items = await query.get();
      allItems = allItems.concat(items);

      if (items.length < batchSize) {
        hasMore = false;
      } else {
        lastId = items[items.length - 1].ID;
      }
    }

    return allItems;
  };
  const fetchParcelDetails = useCallback(async () => {
    try {
      const email = props.userloginDetails?.email;

      console.log("userloginDetails:", email);

      const elnSelect = [
        "Title,ID",
        "RequesterEmail",
        "ELNSpoc",
        "RDITSpoc",
        "RDITSpocEmail",
        "FunctionName",
        "Description",
        "ViewItem",
        "EditItem",
        "RunWF",
        "ELNSpocEmail",
        // "ELNSpocPeoplePicker",
        "Status",
        "ChangeRequestFlag",
        "NeedMoreInfo",
        "RequestNumber",
        "ChangeRequestDetails",
        "GroupLeaderName",
        "GroupLeaderEmail",
        "ChangeRequestApprovalStatus",
        "RejectionComments",
        "ELNRefNo",
        "ELNAdminComments",
        "RequestType",
        "RequestTypeOthers",
        "ELNSpocEnhancements",
        "ELNAdminApprovalStatus",
        "Department",
        "RDITSpocEmail",
        "ExtNo",
        "Created",
      ];

      const elnExpand = [""];

      const allItems = await fetchAllItemsFromList(
        operationalList,
        elnSelect,
        elnExpand
      );

      const filteredItems = allItems;

      setAllItems(allItems); 

      const elnData = filteredItems.map((item: any) => ({
        key: item.ID,
        ...item,
      }));

      elnData.sort((a, b) => b.key - a.key);

      setItems(elnData);
      console.log(elnData, "elnData");

      const itemIDFromUrl = getQueryParam("itemID");
      if (itemIDFromUrl && !autoOpened) {
        const found = elnData.find(
          (item: any) => String(item.ID) === itemIDFromUrl
        );
        if (found) {
          setEditRow(found);
          setDrawerMode("Editable");
          setIsDrawerVisible(true);
          setAutoOpened(true);
        }
      }
    } catch (error) {
      console.error("Error fetching parcel details:", error);
    }
  }, [props.userloginDetails?.email, props.currentUserId, autoOpened]);

  useEffect(() => {
    (async (): Promise<void> => {
      setLoading(true);
      try {
        await fetchParcelDetails();
      } catch (error) {
        console.error("Error in useEffect:", error);
      } finally {
        setLoading(false);
      }
    })();
  }, [fetchParcelDetails]);

  const handleEdit = (row: any): void => {
    setEditRow(row);
    setDrawerMode("Editable");
    setIsDrawerVisible(true);
  };

  const handleDrawerClose = () => {
    setIsDrawerVisible(false);
    setEditRow(null);
    setDrawerMode("Create");
    form.resetFields(); 
    fetchParcelDetails(); 

    /*if (typeof window !== "undefined") {
      const url = window.location.href;
      const newUrl = url
        .replace(/([?&]mode=Editable\/itemID=\d+)/, "")
        .replace(/([?&]itemID=\d+)/, "")
        .replace(/[?&]$/, ""); 
      window.history.replaceState({}, document.title, newUrl);
    }*/

       if (typeof window !== "undefined") {
    const url = window.location.href;
    const aspxIndex = url.toLowerCase().indexOf(".aspx");
    let newUrl = url;
    if (aspxIndex !== -1) {
      newUrl = url.substring(0, aspxIndex + 5); 
    }
    window.history.replaceState({}, document.title, newUrl);
  }
  };

  //--- Table Columns ----//
  const columns = [
    {
      title: "Action",
      key: "action",
      render: (_: any, record: any) => (
        <Button
          icon={<FormOutlined />}
          type="link"
          onClick={() => handleEdit(record)}
          style={{
            fontSize: "20px",
            backgroundColor: "#e6d11f",
            color: "#1964af",
            fontWeight: "bold",
            minWidth: "2em",
          }}
        />
      ),
    },
    {
      title: "Request Number",
      dataIndex: "RequestNumber",
      key: "RequestNumber",
    },
    {
      title: "Title",
      dataIndex: "Title",
      key: "Title",
    },
    {
      title: "ELN Spoc",
      dataIndex: "ELNSpoc",
      key: "ELNSpoc",
    },
    {
      title: "Function Name",
      dataIndex: "FunctionName",
      key: "FunctionName",
    },
    {
      title: "Department",
      dataIndex: "Department",
      key: "Department",
    },
    {
      title: "RequestType",
      dataIndex: "RequestType",
      key: "RequestType",
    },
    {
      title: "RequestType",
      dataIndex: "RequestType",
      key: "RequestType",
    },
    {
      title: "Description",
      dataIndex: "Description",
      key: "Description",
    },
    {
      title: "Group Leader Name",
      dataIndex: "GroupLeaderName",
      key: "GroupLeaderName",
    },
    {
      title: "Status",
      dataIndex: "Status",
      key: "Status",
    },
  ];

  return (
    <div className={styles.dashboardContainer}>
      <div
        style={{
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          marginBottom: 16,
        }}
      >
        <h1 style={{ color: "#1964af" }}>ELN-CBOE Change Request System</h1>
        <div
          className={styles.headerSection}
          style={{ display: "flex", gap: "10px", alignItems: "center" }}
        >
          <Input
            placeholder="Search..."
            prefix={<SearchOutlined />}
            className={styles.searchBar}
            style={{ maxWidth: 300 }}
            onChange={(e: React.ChangeEvent<HTMLInputElement>) => {
              const searchValue = e.target.value.toLowerCase();
              if (!searchValue) {
                setItems(allItems); 
              } else {
                const filteredItems = allItems.filter((item: any) =>
                  Object.values(item as Record<string, any>).some((val: any) =>
                    typeof val === "string" || typeof val === "number"
                      ? val.toString().toLowerCase().includes(searchValue)
                      : false
                  )
                );
                setItems(filteredItems);
              }
            }}
          />
          {/* <Button
            className={styles.primaryButton}
            icon={<PlusOutlined />}
            onClick={() => setIsDrawerVisible(true)}
          >
            Create
          </Button> */}
          <Button
            className={styles.primaryButton}
            icon={<PlusOutlined />}
            onClick={() => {
              form.resetFields();
              form.setFieldsValue({
                Requester: props.userloginDetails?.name || "",
                RequesterEmail: props.userloginDetails?.email || "",
                Function: props.userloginDetails?.department || "",
              });
              setDrawerMode("Create");
              setEditRow(null);
              setIsDrawerVisible(true);
            }}
          >
            Create
          </Button>
        </div>
      </div>

      <div style={{ overflowX: "auto", width: "100%" }}>
        <Table
          columns={columns}
          dataSource={items}
          bordered
          pagination={{ pageSize: 10 }}
          className={styles.tableContainer}
          scroll={{ x: 1800, y: 400 }} 
        />
      </div>
      {loading && <Spin size="large" tip="Loading data..." />}
      <Drawer
        width="90%"
        open={isDrawerVisible}
        onClose={handleDrawerClose}
        title={drawerMode === "Editable" ? "Edit Request" : "Create Request"}
      >
        <ELNForm
          mode={drawerMode}
          initialValues={editRow}
          onCancel={handleDrawerClose}
          {...props}
          form={form}
        />
      </Drawer>
    </div>
  );
}
