import * as React from 'react';
import { ICrudOperationProps, IStudent, IPeoplePickerUser } from './ICrudOperationProps';
import { getSP } from "../../../utils/pnpjsConfig";
//import { spfi, SPFx } from '@pnp/sp';
import { useState, useEffect } from 'react';
import { PeoplePicker, PrincipalType } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import { IPeoplePickerContext } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import DataTable, { TableColumn } from 'react-data-table-component';

import { Delete, Edit } from "@mui/icons-material";
import { Dialog, DialogActions, DialogContent, DialogTitle, IconButton } from '@mui/material';
import { Button } from 'primereact/button';

import 'primereact/resources/themes/saga-blue/theme.css';
import 'primereact/resources/primereact.min.css';
import 'primeicons/primeicons.css';

const CrudOperation: React.FC<ICrudOperationProps> = ({ webPartTitle, listName, context }) => {
  const sp = getSP();
  const [students, setStudents] = useState<IStudent[]>([]);
  const [loading, setLoading] = useState<boolean>(true);
  const [formData, setFormData] = useState<Partial<IStudent> & { selectedDepartmentId?: number; selectedEmail?: string[]; loginNames?: string[] }>({});
  const [editMode, setEditMode] = useState<boolean>(false);
  const [editingId, setEditingId] = useState<number | null>(null);
  const [openModel, setOpenModal] = useState(false);
  const [departments, setDepartmets] = useState<{ Id: number, Department: string }[]>([]);


  // build PeoplePicker context object from WebPartContext
  const peoplePickerContext: IPeoplePickerContext = {
    absoluteUrl: context.pageContext.web.absoluteUrl,
    msGraphClientFactory: context.msGraphClientFactory,
    spHttpClient:
      context.spHttpClient,
  };


// the below code fetches the sharepoint list column values
  const fetchData = async (): Promise<void> => {
    try {

      const items: IStudent[] = await sp.web.lists.getById(listName).items
        .select('Id', 'Title', 'StudentDescription', 'Class', 'Dateofjoining', 'StudentRegisterNumber', 'Department/Department', 'Department/Id', 'Email/Title', 'Email/EMail', 'Email/Id').expand('Department', 'Email')
        .top(10)();

      setStudents(items);
      setFormData({});
    } catch (e) {
      console.log('Error reading list:', e);
    } finally {
      setLoading(false);
    }
  };



  useEffect(() => {
    if (listName) {
      // eslint-disable-next-line no-void
      void fetchData();

    }
  }, [listName]);

  useEffect(() => {

    const fetchdepartments = async (): Promise<void> => {

      try {

        const data = await sp.web.lists.getByTitle("Department").items.select("Id", "Department").top(10)();
        setDepartmets(data);
      }
      catch (error) {

        console.log("error fetching departments", error)
      }
    };
    // eslint-disable-next-line no-void
    void fetchdepartments();
  }, []);

  const createOrUpdateItem = async (): Promise<void> => {
    if (!listName) return;
    setLoading(true);

    try {
      const userIds = await Promise.all(
        (formData.loginNames || []).map(async (login) => {
          const user = await sp.web.ensureUser(login);
          return user.Id;
        })
      );


      const payload = {
        Title: formData.Title || '',
        StudentDescription: formData.StudentDescription || '',
        Class: formData.Class || '',
        Dateofjoining: formData.Dateofjoining || '',
        StudentRegisterNumber: formData.StudentRegisterNumber || '',
        DepartmentId: formData.selectedDepartmentId || null,
        EmailId: userIds 
      };

  

      if (editMode && editingId !== null) {
        await sp.web.lists.getById(listName).items.getById(editingId).update(payload);
        alert("Item Updated successfully");
      } else {
        await sp.web.lists.getById(listName).items.add(payload);
        alert("New Item Created Successfully");
      }

      setFormData({});
      setEditingId(null);
      setEditMode(false);
      setOpenModal(false);
      await fetchData();
    } catch (error) {
      console.error("Error creating/updating item", error);
      alert("Failed to save item. Please check console.");
    } finally {
      setLoading(false);
    }
  };

  {/* const createOrUpdateItem = async (): Promise<void> => {
    if (!listName) return;
    setLoading(true);
 

    //const user = await sp.web.ensureUser(formData.selectedEmail  || '');
    //const UserId = user.Id;

    try {
      // Ensure all selected users exist in SharePoint

    const userIds = await Promise.all(
      (formData.loginNames || []).map(async (login) => {
        const user = await sp.web.ensureUser(login);
        return user.Id;
      })
    );

      if (editMode && editingId !== null) {

        await sp.web.lists.getById(listName).items.getById(editingId).update({

          Title: formData.Title,
          StudentDescription: formData.StudentDescription,
          Class: formData.Class,
          Dateofjoining: formData.Dateofjoining,
          StudentRegisterNumber: formData.StudentRegisterNumber,
          DepartmentId: formData.selectedDepartmentId,
          EmailId: { results : userIds },

        })
        alert("Item Updated successfully")

      }
      else {
        //create new item
        await sp.web.lists.getById(listName).items.add({
          Title: formData.Title || '',
          StudentDescription: formData.StudentDescription || '',
          Class: formData.Class || '',
          Dateofjoining: formData.Dateofjoining || '',
          StudentRegisterNumber: formData.StudentRegisterNumber || '',
          DepartmentId: formData.selectedDepartmentId || '',
          EmailId:  { results : userIds } 
        });
        alert(" New Item Created Successfully")
      }

      setFormData({});
      setEditingId(null);
      setEditMode(false);
      setOpenModal(false);
      await fetchData();
    } catch (error) {
      console.error("Error creating item", error);
      alert("Failed to create item. Please check console.");
    } finally {
      setLoading(false);
    }
  };*/}


  const handleDelete = async (Id: number): Promise<void> => {
    if (!listName)
      return;

    try {

      const ConfirmDelete = window.confirm("Are you sure you want to delete the item?")
      if (!ConfirmDelete) return;



      await sp.web.lists.getById(listName).items.getById(Id).recycle();
      await fetchData();
      alert("Item Deleted Successfully")

    }
    catch (error) {
      console.log("error deleting item", error);
      alert("failed to delete item");

    }

  }

  const handleOpenCreate = (): void => {
    setEditMode(false);
    setEditingId(null);
    setFormData({});
    setOpenModal(true);

  }

  const handleOpenEdit = (student: IStudent): void => {
    setFormData({
      Id: student.Id,
      Title: student.Title,
      StudentDescription: student.StudentDescription,
      Class: student.Class,
     Dateofjoining: student.Dateofjoining
  ? new Date(student.Dateofjoining).toISOString().split("T")[0]
  : "",

      StudentRegisterNumber: student.StudentRegisterNumber,
      selectedDepartmentId: student.Department?.Id,
      selectedEmail: Array.isArray(student.Email)
        ? student.Email.map((e) => e.EMail)
        : student.Email
          ? [student.Email.EMail]
          : [],

    });

    setEditMode(true);
    setEditingId(student.Id);
    setOpenModal(true);
  };



  const handleCloseModal = (): void => {
    setFormData({});
    setEditMode(false);
    setEditingId(null);
    setOpenModal(false);

  }




  const columns: TableColumn<IStudent>[] = [
    {
      name: 'ID',
      selector: (row: IStudent) => row.Id,
      sortable: true,
    },
    {
      name: 'Title',
      selector: (row: IStudent) => row.Title || '',
      sortable: true,
    },
    {
      name: 'Description',
      selector: (row: IStudent) => row.StudentDescription || '',
      sortable: true,
    },
    {
      name: 'Class',
      selector: (row: IStudent) => row.Class || '',
      sortable: true,
    },
    {
      name: 'Date of Joining',
      selector: (row: IStudent) =>
         row.Dateofjoining ? new Date(row.Dateofjoining).toISOString().split("T")[0]:'',
      sortable: true,
    },
    {
      name: 'Email',
      selector: (row: IStudent) =>
        row.Email && Array.isArray(row.Email)
          ? row.Email.map((e) => e.EMail).join(", ")
          : row.Email?.EMail || "",
      sortable: true,
    },
    // {
    //   name: 'Email',
    //  selector: (row: IStudent) => row.Email?.EMail || '',
    //   sortable: true,
    // },
    {
      name: 'Register Number',
      selector: (row: IStudent) => row.StudentRegisterNumber || '',
      sortable: true,
    },
    {
      name: 'Department',
      selector: (row: IStudent) => row.Department?.Department || '',
      sortable: true,
    },
    {
      name: 'Actions',
      cell: (row) => (
        <>

          <IconButton onClick={() => handleDelete(row.Id)}><Delete /></IconButton>
          <IconButton onClick={() => handleOpenEdit(row)}> <Edit /></IconButton>
        </>
      ),
    }

  ];
  return (
    <>
      <div>
        <h2>{webPartTitle}</h2>


        <Button
          label="Create"
          icon="pi pi-plus"
          className="p-button-primary"
          onClick={handleOpenCreate}
          disabled={loading}
        />


        {/* Display data table */}
        <DataTable
          columns={columns}
          data={students}
          progressPending={loading}
          pagination
          highlightOnHover

        />
        {/* Form for creating a new student */}
        {/* Modal for Create/Edit */}
        <Dialog open={openModel} onClose={handleCloseModal} >
          <DialogTitle>{editMode ? "Edit Student" : "Create Student"}</DialogTitle>
          <DialogContent>
            <label>Title:</label>
            <input
              type="text"
              value={formData.Title || ''}
              onChange={(e) => setFormData({ ...formData, Title: e.target.value })}
            />

            <label>Description:</label>
            <input
              type="textarea"


              value={formData.StudentDescription || ''}
              onChange={(e) => setFormData({ ...formData, StudentDescription: e.target.value })}
            />

            <label>Class:</label>
            <input
              type="text"
              value={formData.Class || ''}
              onChange={(e) => setFormData({ ...formData, Class: e.target.value })}
            />

            <label>Date of Joining:</label>
            <input
              type="date"
              value={formData.Dateofjoining || ''}
              onChange={(e) => setFormData({ ...formData, Dateofjoining: e.target.value })}
            />

            <label>Register Number:</label>
            <input
              type="text"
              value={formData.StudentRegisterNumber || ''}
              onChange={(e) => setFormData({ ...formData, StudentRegisterNumber: Number(e.target.value) })}
            />

            <label>Department:</label>
            <select
              value={formData.selectedDepartmentId || ''}
              onChange={(e) =>
                setFormData({ ...formData, selectedDepartmentId: Number(e.target.value) })
              }
            >
              <option value="">-- Select Department --</option>
              {departments.map((dept) => (
                <option key={dept.Id} value={dept.Id}>
                  {dept.Department}
                </option>
              ))}
            </select>
            <label>Email</label>
            <PeoplePicker
              context={peoplePickerContext}
              required={true}
              personSelectionLimit={5}
              defaultSelectedUsers={formData.selectedEmail || []} 
              // onChange={(items) => {
              //   if (items.length > 0) {
              //     setFormData({ ...formData, selectedEmail : items.map((i)=> i.secondaryText ),
              //       loginName : items.map((i)=> i.loginName)
              //     })
              //    // setFormData({ ...formData, selectedEmail: items[0].secondaryText }); 
              //   } else {
              //     setFormData({ ...formData, selectedEmail: '' });
              //   }
              // }}
              onChange={(items: any[]) => {
                const emails = items
                  .map((i: IPeoplePickerUser) => i.secondaryText)
                  .filter((email): email is string => !!email);

                const logins = items
                  .map((i: IPeoplePickerUser) => i.loginName)
                  .filter((login): login is string => !!login);

                setFormData({ ...formData, selectedEmail: emails, loginNames: logins });
              }}


              principalTypes={[PrincipalType.User]}

            />


          </DialogContent>
          <DialogActions>
            {/* <Button onClick={handleCloseModal}>Cancel</Button>
            <Button className="p-button-primary"  onClick={createOrUpdateItem} disabled={loading}>
              {editMode ? "Update" : "Create"}
            /Button> */}

            <Button
              label='Cancel'
              className='p-button-secondary'
              onClick={handleCloseModal}
            />
            <Button
              label={editMode ? "Update" : "Create"}
              className='p-button-primary'
              onClick={createOrUpdateItem}
              disabled={loading}
            />

          </DialogActions>
        </Dialog>


      </div>
    </>
  );

};

export default CrudOperation;


