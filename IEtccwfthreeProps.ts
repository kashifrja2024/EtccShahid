import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPHttpClient } from '@microsoft/sp-http';
export interface IEtccwfthreeProps {
  description: string;
  siteurl:string;
  context: WebPartContext;
  itemId:number;
  newsessionID:any;
  graphClient: any;
  spHttpClient: SPHttpClient; 
}

