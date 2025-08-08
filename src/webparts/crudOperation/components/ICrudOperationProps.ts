import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface ICrudOperationProps {
  webPartTitle: string;
  listName: string;
  context: WebPartContext;
}


export interface IPeoplePickerUser {
  id: string;
  text: string;
  secondaryText?: string; // email
  loginName?: string;     // SharePoint loginName
}

export interface IStudent {
  Email: any;
  
  Id: number;
  Title: string;
  StudentDescription?: string;
  Class?: string;
  Dateofjoining: string;
  
  StudentRegisterNumber: number;
  Department?:{
    Id : number;
    Department : string;
    Email?:{
      Id : number;
      Title : string;
      EMail : string;
      
    }
  }
}
