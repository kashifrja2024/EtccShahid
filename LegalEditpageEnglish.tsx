import * as React from 'react';
import styles from './Etccwfthree.module.scss';
import { IEtccwfthreeProps } from './IEtccwfthreeProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { SPComponentLoader } from "@microsoft/sp-loader"
import * as $ from "jquery";
import swal from "sweetalert";
import Swal from 'sweetalert2';

import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/webs";
import { sp } from "@pnp/sp";
import { Web } from "@pnp/sp/webs";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import * as moment from "moment";
import "@pnp/sp/site-users";
import "@pnp/sp/site-groups";
import { IDropdownOption, Dropdown } from "office-ui-fabric-react/lib/Dropdown";

import { autobind } from 'office-ui-fabric-react';

import { Log } from '@microsoft/sp-core-library';


import * as html2canvas from 'html2canvas';
import SignaturePad from 'signature_pad';
import * as strings from 'EtccwfthreeWebPartStrings';
import { flatten } from 'office-ui-fabric-react';
import Etccwfthree from './Etccwfthree';
import Editpage from './Editpage';



export interface IEtccNewFormstate {
    Age: any[];
    JobAttachmentspic: any[],
    OutreachPartner: boolean;
    OutreachApprover: any[];
    Outreach_L3_complaint: boolean;
    Exp: any[];
    Emirates: any[];
    nafis: any[];
    category: any[];
    reqstatus: any[];
    QualificationData: any[];
    All_Items: any[];
    ReportMasterData: any[];
    NumberofCells: any[];
    Attachmentspic: any[];
    AttachmentsOthers: any[];
    AttachmentsEmirates: any[];
    AttachmentsCV: any[];
    department: IDropdownOption[];
    selecteddepartmentDropdownOption: string;
    department1: string;
    EntityMaster: IDropdownOption[];
    Currentposition: string
    CurrentUserName: string;
    SiteLogo: string;
    IsLegalEtccwfthreeEnglishLoaded: boolean;
    IsIsLegalEtccViewFormEnglishLoaded: boolean,
    IsLegalEditpageEnglishLoaded: boolean;
    Attachments: any[];
    employeename: string;
    employeeEmail: string;
    CurrentUserDesignation: string,
    CurrentUserProfilePic: string,
    LevelOneDropdownOptions: IDropdownOption[];
    LevelTwoDropdownOptions: IDropdownOption[];
    LevelThreeDropdownOptions: IDropdownOption[];
    selectedLevelOneDropdownOption: string;
    selectedLevelTwoDropdownOption: string;
    selectedLevelThreeDropdownOption: string;
    selectedEntityTypeDropdownOption: string;
    selectedLevelOneDropdownvalue: string;
    selectedLevelTwoDropdownvalue: string;
    selectedLevelThreeDropdownvalue: string;
    Name: string;
    UserId: number;
    EmailId: string;
    // L1_UserIds: string;
    requestid: string;
    Id: number,
    entityname: string;
    nameofentity: string;
    InAttachFile: any[];
    employeeemail: string;
    WFStatus: string;
    Status: string;
    requesttypel1: string;
    requesttypel2: string;
    requesttypel3: string;
    InitatorComments: string;
    ApproverComments: string;
    Department: string;
    selcteddep1: string;
    selecteddepartmentDropdownOptionValve: string;
    L1_UserIds: any[];
    ApproverIds: any[];
    Level1Modified: boolean;
    Level2Modified: boolean;
    Level3Modified: boolean;
    LevelOneDropdownEnvalue: string;
    LevelTwoDropdownEnvalue: string;
    LevelThreeDropdownEnvalue: string;
    CommentModified: boolean;
    EntityTypeModified: boolean;
    NameOfEntityModified: boolean;
    EmployeeNameModified: boolean;
    EmployeeEmailModified: boolean;
    DepartmentModified: boolean;
    oldEntityType: string;
    olddepartment: string;
    AttachmentModified: boolean;
    Approverlist: any[];
    UserDept: number;
    IsEditpageLoaded: boolean;
    LegalEditpageEnglishId: number;
    WFHistoryDetails: any[]
    ActionTakenBy: string,
    Disablevalues: boolean;
    Typesofreq: any[],
    Jobseekerstatus: any[],
    RequestorReferral:IDropdownOption[];
    selectedRequestorReferralDropdownOption:string;
    RequestorReferralvalue:string;
    IsRequestorReferralOthers:boolean;
    RequestorReferralOthers1:boolean;
    OldRequestorReferralOther:string;
}
interface IDropdownOption1 {
    key: string;
    text: string;
}
var Dept_folder_value = ""
var Submmittype = "English"
var fileArr = [];
var OthersfileArr = [], CVfileArr = [], EmiratefileArr = [], Picturefile = [], JobPicturefile = []
var signaturePad
var signatureData_url = "";
var CurrentUserID
var userLogin = "";
var CurrentuserEmail
var attacharray = [];
var totalattachmentlength: any = []
var GlobalDept;
var Category;
var FilesLength;
var attachemetmodified = ""

const newweb = Web("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE");

var WFH_Status = "";
var Main_Status = "";

var Pending_With_Name = ""
// const newweb = Web(
// "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE");

// var img = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img";
var img = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img";

export default class LegalEditpageEnglish extends React.Component<IEtccwfthreeProps, IEtccNewFormstate, {}> {

    private canvasRef: React.RefObject<HTMLCanvasElement>;
    constructor(props: IEtccwfthreeProps, state: IEtccNewFormstate) {
        super(props);
        this.canvasRef = React.createRef();
        this.state = {
            Age: [],
            Typesofreq: [],
            Jobseekerstatus: [],
            JobAttachmentspic: [],
            Exp: [],
            Emirates: [],
            nafis: [],
            category: [],
            reqstatus: [],
            QualificationData: [],
            All_Items: [],
            ReportMasterData: [],
            NumberofCells: [],
            Attachmentspic: [],
            AttachmentsOthers: [],
            AttachmentsEmirates: [],
            AttachmentsCV: [],

            OutreachPartner: false,
            OutreachApprover: [],
            Outreach_L3_complaint: false,
            Attachments: [],
            EntityMaster: [],
            Currentposition: "",
            CurrentUserName: "",
            SiteLogo: "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/content.png",
            employeename: "",
            employeeEmail: "",
            CurrentUserDesignation: "",
            CurrentUserProfilePic: "",
            LevelOneDropdownOptions: [],
            LevelTwoDropdownOptions: [],
            LevelThreeDropdownOptions: [],
            selecteddepartmentDropdownOption: "",
            department1: '',
            selcteddep1: "",
            selectedLevelOneDropdownOption: "",
            selectedLevelTwoDropdownOption: "",
            selectedLevelThreeDropdownOption: "",
            selectedEntityTypeDropdownOption: "",
            selectedLevelOneDropdownvalue: "",
            selectedLevelTwoDropdownvalue: "",
            selectedLevelThreeDropdownvalue: "",
            requestid: "",
            IsLegalEtccwfthreeEnglishLoaded: false,
            IsIsLegalEtccViewFormEnglishLoaded: false,
            IsLegalEditpageEnglishLoaded: true,
            Id: 0,
            Name: '',
            UserId: 0,
            EmailId: '',
            // L1_UserIds: "",
            entityname: "",
            nameofentity: "",
            InAttachFile: [],
            employeeemail: "",
            WFStatus: "",
            Status: "",
            requesttypel1: "",
            requesttypel2: "",
            requesttypel3: "",
            InitatorComments: "",
            ApproverComments: "",
            Department: "",
            department: [],
            selecteddepartmentDropdownOptionValve: "",
            L1_UserIds: [],
            ApproverIds: [],
            Level1Modified: false,
            Level2Modified: false,
            Level3Modified: false,
            LevelOneDropdownEnvalue: "",
            LevelTwoDropdownEnvalue: "",
            LevelThreeDropdownEnvalue: "",

            CommentModified: false,
            EntityTypeModified: false,
            NameOfEntityModified: false,
            EmployeeNameModified: false,
            EmployeeEmailModified: false,
            DepartmentModified: false,
            oldEntityType: "",
            olddepartment: "",
            AttachmentModified: false,
            Approverlist: [],
            UserDept: 0,
            IsEditpageLoaded: false,
            LegalEditpageEnglishId: 0,
            WFHistoryDetails: [],
            ActionTakenBy: "",
            Disablevalues: false,
            RequestorReferral:[],
            selectedRequestorReferralDropdownOption:"",
            RequestorReferralvalue:"",
            IsRequestorReferralOthers:false,
            RequestorReferralOthers1:false,
            OldRequestorReferralOther:"",
        };
        SPComponentLoader.loadCss("https://maxcdn.bootstrapcdn.com/bootstrap/3.4.1/css/bootstrap.min.css")
        SPComponentLoader.loadCss("https://fonts.gstatic.com")
        SPComponentLoader.loadCss("https://fonts.googleapis.com/css2?family=Kanit:wght@300;400;500;600;700&display=swap")
        SPComponentLoader.loadCss("https://fonts.googleapis.com/css2?family=Kanit:wght@300;400;500;600;700&display=swap")
        SPComponentLoader.loadScript("https://ajax.googleapis.com/ajax/libs/jquery/3.5.1/jquery.min.js")
        SPComponentLoader.loadScript("https://maxcdn.bootstrapcdn.com/bootstrap/3.4.1/js/bootstrap.min.js")

        SPComponentLoader.loadCss('https://maxcdn.bootstrapcdn.com/bootstrap/3.3.7/css/bootstrap.min.css')
        SPComponentLoader.loadCss('https://maxcdn.bootstrapcdn.com/bootstrap/3.3.7/css/bootstrap.min.css')
        SPComponentLoader.loadCss("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/ETCClegal/CSS/style.css?v=503.9")
        SPComponentLoader.loadCss("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/ETCClegal/CSS/Printstyle.css?v=19.0")
    }

    public async componentDidMount() {
        $(".loader_inprogress").show();
        $(".date-edit-eng-content").hide()


        setTimeout(() => {
            $(".loader_inprogress").hide();
            $(".date-edit-eng-content").show()
        }, 3500);
        this.setState({ IsLegalEditpageEnglishLoaded: true });
        this.setState({ IsEditpageLoaded: false });
        $("#editenglish").removeClass("arabic");
        this.getattachemnt();
        this.GetAllDropDowsData();
        this.GetStaticlogo();
        $("#error-entity-type").hide();
        $("#error-level1").hide();
        this.GetAllsupportinglistData();
        this.GetAllsupportinglistDataReferral();
        //this.spLoggedInUserDetails();
        this.GetCurrentUserDetails();
        // this.GenerateRequestId();
        let userDetails = await this._getCurrentLoggedInUser();
        this.setState({ UserId: userDetails.Id });



        var DuplicateArr: any = [];
        // .items.select("Level1", "Level1En")
        newweb.lists.getByTitle("Legal Department Type Master")
            .items.select("*").getAll().then((results: any[]) => {

                var aa = this.state.selecteddepartmentDropdownOptionValve;
                const options: IDropdownOption[] = results.map((item) => ({
                    key: item.Title,
                    text: item.Title,
                }));;
                this.setState({ department: options });

            });
        const url: any = new URL(window.location.href);
        const ViewIDValue = url.searchParams.get("ViewID");

        if (ViewIDValue) {
            this.getItemById(ViewIDValue);
        } else {
            this.getItemById(this.props.itemId);
        }
        this.GetWfHistoryData()
    }


    public async GetAllDropDowsData() {
        $(document).on('click', '.delete-reports-rows', function () {

            swal({
                title: "Are you sure?",
                text: "You want to delete this row!",
                icon: "warning",
                buttons: ["No", "Yes"],
                dangerMode: true,
            } as any).then((willadd) => {
                if (willadd) {
                    $(this).closest('tr').remove();

                    setTimeout(() => {
                        $('#add_new_reports input.ordernumber').each(function (index) {
                            $(this).val(index + 1);
                        });
                    }, 300);
                }


            })

        });
        $(document).on('click', '.delete-call-reports-rows', function () {

            swal({
                title: "Are you sure?",
                text: "You want to delete this row!",
                icon: "warning",
                buttons: ["No", "Yes"],
                dangerMode: true,
            } as any).then((willadd) => {
                if (willadd) {
                    $(this).closest('tr').remove();

                    setTimeout(() => {
                        $('#add_call_reports input.ordernumber').each(function (index) {
                            $(this).val(index + 1);
                        });
                    }, 300);
                }


            })

        });

        const Agedata = await newweb.lists.getByTitle("Age Master").items.select("*").getAll();
        if (Agedata.length != 0) {
            this.setState({
                Age: Agedata
            })
        }

        const Jobseekerstatus = await newweb.lists.getByTitle("Job Seekers Status").items.select("*").getAll();
        if (Jobseekerstatus.length != 0) {
            this.setState({
                Jobseekerstatus: Jobseekerstatus
            })
        }


        const Typesofreq = await newweb.lists.getByTitle("Type of Request").items.select("*").getAll();
        if (Typesofreq.length != 0) {
            this.setState({
                Typesofreq: Typesofreq
            })
        }

        const Qualification = await newweb.lists.getByTitle("Qualification").items.select("*").getAll();
        if (Qualification.length != 0) {
            this.setState({
                QualificationData: Qualification
            })
        }
        const res_req = await newweb.lists.getByTitle("Request Status").items.select("*").getAll();
        if (res_req.length != 0) {
            this.setState({
                reqstatus: res_req
            })
        }
        const Category = await newweb.lists.getByTitle("Category").items.getAll();
        if (Category.length != 0) {
            this.setState({
                category: Category
            })
        }
        const nafis = await newweb.lists.getByTitle("Nafis Registration Status").items.select("*").getAll();
        if (nafis.length != 0) {
            this.setState({
                nafis: nafis
            })
        }
        const Emirates = await newweb.lists.getByTitle("Emirates").items.select("*").getAll();
        if (res_req.length != 0) {
            this.setState({
                Emirates: Emirates
            })
        }
        const Experinece = await newweb.lists.getByTitle("Experience").items.select("*").getAll();
        if (Experinece.length != 0) {
            this.setState({
                Exp: Experinece
            })
        }

        //NumberofCells
        const NumberofCellsdata = await newweb.lists.getByTitle("Number of Cells Master").items.select("*").getAll();
        if (NumberofCellsdata.length != 0) {
            this.setState({
                NumberofCells: NumberofCellsdata
            })
        }
    }
    public async GetWfHistoryData() {

        let WFHistoryList = [];

        await newweb.lists.getByTitle("Legal Department Work Flow History").items
            // await newweb.lists.getByTitle("Work Flow History").items

            // .select("*")
            .select("*", "Title", "Id", "AssignedTo/Id", "AssignedTo/Title", "ActionTakenBy/Id", "ActionTakenOn", "ActionTakenBy/Title", "Status", "CurrentPosition", "Department", "Comments")
            .expand("AssignedTo", "ActionTakenBy")
            .filter("RequestID eq  '" + this.props.itemId + "'")
            .getAll()
            .then((response) => {

                ////(response);
                for (var i = 0; i < response.length; i++) {
                    var AssignedToArr = [];
                    var AssignedTitle = "";
                    var ActionTakenBy = response[i].ActionTakenBy;
                    if (ActionTakenBy) {
                        this.setState({ ActionTakenBy: ActionTakenBy.Title });
                    }
                    var assigned_to = response[i].AssignedTo
                    if (assigned_to) {
                        for (var j = 0; j < response[i].AssignedTo.length; j++) {

                            AssignedToArr.push(response[i].AssignedTo[j].Title)
                        }
                    }

                    if (AssignedToArr.length > 1) {

                        AssignedTitle = AssignedToArr.join(",\n")
                        // ////(AssignedTitle);
                    }
                    else {

                        AssignedTitle = AssignedToArr[0]
                    }

                    WFHistoryList.push({
                        ActionTakenOn: response[i].ActionTakenOn,
                        WFHStatus: response[i].Status,
                        AssignedTo: AssignedTitle,
                        ActionTakenBy: response[i].ActionTakenBy.Title,
                        Status: response[i].Status,
                        Comments: response[i].Comments,
                        CurrentPosition: response[i].CurrentPosition,
                        Department: response[i].Department,
                        RequestId: this.props.itemId,
                        itemId: response[i].Id,
                        Level: response[i].ApproverLevel
                    })

                }





                this.setState({

                    WFHistoryDetails: WFHistoryList

                })
            })


        // }


    }
    // public async GetWFApprovers1(userId : number) {
    //     let lstApproverIds = [];
    //     let IntiatorIds = [];

    //     return await newweb.lists.getByTitle("Legal Department Approver Master").
    //     // items.select("*").expand("").get()

    //         // return await newweb.lists.getByTitle("Approver Master").
    //         items.select("ID", "ApproverName/Title", "ApproverName/ID","DepartmentId").expand("ApproverName").get()
    //         .then((results) => {

    //             if (results.length != 0) {
    //                 this.setState({ Approverlist : results})

    //                  results.forEach(item=>{


    //                     item.ApproverName.forEach(element=>{

    //                         if(element.ID==userId){
    //                             this.setState({UserDept:item.DepartmentId})
    //                         }


    //                     })
    //                  });


    //             }
    //         })};
    public async GetGroup() {

        return await newweb.lists.getByTitle("Legal Department Group").
            items.select("Emails/Id", "Emails/Title", "Group", "Viewingnumber"
            ).expand("Emails").getAll();

    };

    private createYearMonthFolders = async (level1: string, level2: string, level3: string): Promise<any> => {
        const currentDate = new Date();
        const currentYear = moment().format('YYYY');
        const currentMonth = moment().format('MMM');
        var Dept_folder_value = this.state.department1
        level3 = level3.replace("/", "_");
        // const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/ETCC%20Attachment/${level1}`;
        const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/Legal%20Department%20ETCC%20Attachment/${Dept_folder_value}/${level1}`;

        const level2FolderUrl = `${level1FolderUrl}/${level2}`;
        const level3FolderUrl = `${level2FolderUrl}/${level3}`;
        let yearFolderUrl = `${level2FolderUrl}/${currentYear}`;

        if (level3 != "NA") {

            yearFolderUrl = `${level3FolderUrl}/${currentYear}`


        }
        const monthFolderUrl = `${yearFolderUrl}/${currentMonth}`;
        const requestFolderUrl = `${monthFolderUrl}/${this.state.requestid}`;

        try {

            // Create level1 folder if it doesn't exist
            // let level1folder = await newweb.getFolderByServerRelativePath(level1FolderUrl).select('Exists').get();
            // if (!level1folder.Exists) {
            await newweb.folders.add(level1FolderUrl);
            // }
            // Create level2 folder if it doesn't exist
            // const level2folder = await newweb.getFolderByServerRelativePath(level2FolderUrl).select('Exists').get();
            // if (!level2folder.Exists) {
            await newweb.folders.add(level2FolderUrl);
            // }
            if (level3 != "NA") {
                // Create level3 folder if it doesn't exist
                // const level3folder = await newweb.getFolderByServerRelativePath(level3FolderUrl).select('Exists').get();
                // if (!level3folder.Exists) {
                await newweb.folders.add(level3FolderUrl);

                // }
            }
            // Create the year folder if it doesn't exist
            // const yearFolder = await newweb.getFolderByServerRelativePath(yearFolderUrl).select('Exists').get();
            // if (!yearFolder.Exists) {
            await newweb.folders.add(yearFolderUrl);

            // }

            // Create the month folder if it doesn't exist
            // const monthFolder = await newweb.getFolderByServerRelativePath(monthFolderUrl).select('Exists').get();
            // if (!monthFolder.Exists) {
            await newweb.folders.add(monthFolderUrl);

            // }
            // Create request folder if it doesn't exist
            // const request = await newweb.getFolderByServerRelativePath(requestFolderUrl).select('Exists').get();
            // if (!request.Exists) {
            // await newweb.getFolderByServerRelativePath(requestFolderUrl);
            await newweb.folders.add(requestFolderUrl);

            // }



        } catch (error) {
            ////(error);
            this.ErrorLog(error, "createYearMonthFoldersedit");

        }

        return requestFolderUrl;
    };
    private createFolders = async (level1: string, level2: string, level3: string): Promise<any> => {
        const currentDate = new Date();
        let filepath: string = "";
        const currentYear = moment().format('YYYY');
        const currentMonth = moment().format('MMM');
        var Dept_folder_value = this.state.department1
        level3 = level3.replace("/", "_");
        // const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/ETCC%20Attachment/${level1}`;
        const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/Legal%20Department%20ETCC%20Attachment/${Dept_folder_value}/${level1.trim()}`;

        const level2FolderUrl = `${level1FolderUrl}/${level2.trim()}`;
        const level3FolderUrl = `${level2FolderUrl}/${level3.trim()}`;
        let yearFolderUrl = `${level2FolderUrl}/${currentYear}`;

        if (level3 != "NA") {
            yearFolderUrl = `${level3FolderUrl}/${currentYear}`

        }
        const monthFolderUrl = `${yearFolderUrl}/${currentMonth}`;
        const requestFolderUrlS = `${monthFolderUrl}/${this.state.requestid}`;


        try {

            // Create level1 folder if it doesn't exist
            await newweb.folders.add(level1FolderUrl);

            // Create level2 folder if it doesn't exist
            await newweb.folders.add(level2FolderUrl);

            if (level3 != "NA") {
                // Create level3 folder if it doesn't exist
                await newweb.folders.add(level3FolderUrl);
            }
            // Create the year folder if it doesn't exist           
            await newweb.folders.add(yearFolderUrl);

            // Create the month folder if it doesn't exist
            await newweb.folders.add(monthFolderUrl);

            // Create request folder if it doesn't exist
            await newweb.folders.add(requestFolderUrlS);

            let folderUrl = "";

            // this.state.InAttachFile.forEach(async (response) => {

            //     let destinationUrl = `${requestFolderUrlS}/${response.File.Name}`;
            //     folderUrl = response.FilePath;
            //     await newweb.getFileByServerRelativePath(response.File.ServerRelativeUrl).moveTo(destinationUrl);

            // })

            //     if(this.state.InAttachFile.length!=0){


            // await this.state.InAttachFile.forEach(async (response, requestFolderUrl) => {

            //     let destinationUrl: string = `${requestFolderUrlS}`;
            //     // Get the file metadata
            //     const file = await sp.web.getFileByServerRelativePath(response.File.ServerRelativeUrl).get();
            //     const { Name } = file;

            //     // Get the file content
            //     // const fileContent = await file.download();
            //     const responses = await fetch(`${response.File.ServerRelativeUrl}`);
            //     // Create a new file in the destination folder with the same metadata and content
            //     if ( responses.ok) {
            //         // Read the file content as a Blob
            //         const fileContent = await responses.blob();

            //         // Create a new file in the destination folder with the same metadata and content
            //         const datainitiator = await sp.web.getFolderByServerRelativeUrl(destinationUrl).files.add( "Etccworkflow_"+this.state.requestid+"_"+Name, fileContent, true);
            //         const item = await datainitiator.file.getItem();
            //         await item.update({
            //             RequestId: this.state.requestid,
            //             UploadedBy: "Initiated",
            //             Date:moment(response.Date).format("MM/DD/YYYY")
            //         });
            //         await newweb.lists.getByTitle("Legal Department ETCC Attachment").items.getById(response.ID).delete();
            //         ////(`File '${Name}' recreated successfully in '${destinationUrl}'.`);
            //     } else {
            //         throw new Error(`Failed to download file: ${response.statusText}`);
            //     }




            // })

            //}
            // if (folderUrl) {
            //     await newweb.getFolderByServerRelativePath(folderUrl).delete();
            // }




        } catch (error) {
            ////(error);
            this.ErrorLog(error, "createFoldersedit");

        }

        return requestFolderUrlS;
    };

    private async _getCurrentLoggedInUser() {

        return await newweb.currentUser.get()
    }
    private getItemById = async (id: number) => {
        try {
            let userDetails = await this._getCurrentLoggedInUser();


            const item: any = await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items

                .select("*", "Processor/Title", "Author/Title").expand("Processor", "Author").filter("RequestID eq  '" + id + "'").get();
            this.setState({
                All_Items: item
            })

            Submmittype = item[0].SubmissionType;
            WFH_Status = item[0].WorkFlowStatus;
            Main_Status = item[0].Status;
            if (WFH_Status == "تم رد الطلب") {
                Pending_With_Name = item[0].Author.Title
            } else {
                if (item[0].Processor != undefined || item[0].Processor != null) {
                    Pending_With_Name = item[0].Processor[0].Title;

                    if (item[0].Processor != undefined || item[0].Processor != null) {
                        Pending_With_Name = item[0].Processor[0].Title

                        var AssignedToArrdata = [];
                        var procssorid = [];
                        if (item[0].Processor) {
                            for (var j = 0; j < item[0].Processor[j].length; j++) {

                                AssignedToArrdata.push(item[0].Processor[j].Title)
                                procssorid.push(item[0].Processor[j].Id)
                            }
                        }

                        if (AssignedToArrdata.length > 1) {

                            Pending_With_Name = AssignedToArrdata.join(",\n")
                        }


                    }
                }
            }

            var L1modified = (item[0].Level1Modified == true) ? $("#modified1").addClass("edit_data_modified") : $("#modified1").removeClass("edit_data_modified");
            var L2modified = (item[0].Level2Modified == true) ? $("#modified2").addClass("edit_data_modified") : $("#modified2").removeClass("edit_data_modified");
            var L3modified = (item[0].Level3Modified == true) ? $("#modified3").addClass("edit_data_modified") : $("#modified3").removeClass("edit_data_modified");


            var modifiedcom = item[0].CommentModified;
            $(document).ready(function () {
                if (modifiedcom == true) {

                    $("#Modified").addClass("edit_data_modified");


                } else {

                    $("#Modified").removeClass("edit_data_modified");


                }
            });
            if (item[0].RequestorReferralOthers == "Others" || item[0].RequestorReferralOthers == "أخرى"
            ) {
                this.setState({
                    IsRequestorReferralOthers: true
                })
            }
            var eng_dept_againstArabic = item[0].Department;
            await newweb.lists.getByTitle("Legal Department Type Master").items.select("*", 'ArabicDepartmentName', "Title").filter(`ArabicDepartmentName eq '${item[0].Department}'`).get().then((response) => {

                if (response.length != 0) {
                    eng_dept_againstArabic = response[0].Title


                }

            })
            var entytype = item[0].EntityType
            if (Submmittype == "English") {

            } else {
                await newweb.lists.getByTitle("Legal Department Entity Type Master").

                    items.select("ID", "Title", "TitleEnglish").filter(`Title eq '${item[0].EntityType}'`).get().then((results) => {
                        if (results.length != 0) {
                            entytype = results[0].TitleEnglish
                        }
                    })
            }

            this.setState({
                Id: item[0].Id,

                requestid: item[0].RequestID,
                entityname: entytype,
                nameofentity: item[0].NameOfEntity,
                employeename: item[0].EmployeeName,
                employeeemail: item[0].EmployeeEmail,
                WFStatus: item[0].WorkFlowStatus,
                requesttypel1: item[0].Level1,
                requesttypel2: item[0].Level2,
                requesttypel3: item[0].Level3,
                selectedLevelOneDropdownvalue: item[0].Level1En,
                selectedLevelTwoDropdownvalue: item[0].Level2En,
                selectedLevelThreeDropdownvalue: item[0].Level3En,
                InitatorComments: item[0].InitatorComments,
                Status: item[0].Status,
                RequestorReferralvalue:item[0].Requestor,
                OldRequestorReferralOther:item[0].RequestorReferralOthers,

                ApproverComments: item[0].ApproverComments,
                // selecteddepartmentDropdownOption: item[0].Department,
                department1: eng_dept_againstArabic,// item[0].Department,
                // selcteddep1: item[0].Department,
                selecteddepartmentDropdownOptionValve: eng_dept_againstArabic,
                Level1Modified: item[0].Level1Modified,
                Level2Modified: item[0].Level2Modified,
                Level3Modified: item[0].Level3Modified,
                LevelOneDropdownEnvalue: item[0].Level1En,
                LevelTwoDropdownEnvalue: item[0].Level2En,
                LevelThreeDropdownEnvalue: item[0].Level3En,
                CommentModified: item[0].CommentModified,
                oldEntityType: item[0].EntityType,
                olddepartment: eng_dept_againstArabic,//item[0].Department





            });
            Category = item[0].Level1En

            if (Submmittype == "English") {
                this.fetchLeveloneDropdownValues(item[0].Department, "");
                this.fetchLevelTwoDropdownValues(item[0].Level1En, item[0].Department, "");
                this.fetchLevelThreeDropdownValues(item[0].Level2En, item[0].Department, "");
            } else {
                ////(this.state.department);

                debugger
                await newweb.lists.getByTitle("Legal Department Type Master").items.select("*", 'ArabicDepartmentName', "Title").filter(`ArabicDepartmentName eq '${item[0].Department}'`).get().then((response) => {

                    if (response.length != 0) {
                        var eng_dept_againstArabic = response[0].Title;
                        this.fetchLeveloneDropdownValues(eng_dept_againstArabic, "");
                        this.fetchLevelTwoDropdownValues(item[0].Level1En, eng_dept_againstArabic, "");
                        this.fetchLevelThreeDropdownValues(item[0].Level2En, eng_dept_againstArabic, "");

                    }

                })
            }

            if (Submmittype != "English") {
                this.setState({
                    Disablevalues: true
                })
            }
        }
        catch (e) {
            console.error(e);
        }
    }
    public GetCurrentUserDetails() {
        var reacthandler = this;
        let urlUsernameProfile = `${this.props.siteurl}/_layouts/15/userphoto.aspx?size=l&username=`;
        $.ajax({
            url: `${reacthandler.props.siteurl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`,
            type: "GET",
            headers: { 'Accept': 'application/json; odata=verbose;' },
            success: function (resultData) {
                ////(resultData)
                //.log(resultData);
                userLogin = resultData.d.AccountName;
                let CurrentuserEmail = resultData.d.Email;
                var Name = resultData.d.DisplayName;
                var Designation = resultData.d.Title;
                var properties = resultData.d.UserProfileProperties.results;
                for (var i = 0; i < properties.length; i++) {
                    if (properties[i].Key == "Department") {
                        GlobalDept = properties[i].Value;


                    }
                }
                if (Designation == undefined || Designation == null) {
                    Designation = "NA"
                }
                reacthandler.setState({
                    Name: Name,
                    Currentposition: Designation,
                    EmailId: CurrentuserEmail,
                    CurrentUserProfilePic: `${urlUsernameProfile}${CurrentuserEmail}`,
                    Department: GlobalDept,

                })
                ////(resultData)

            },
            error: function (jqXHR, textStatus, errorThrown) {
            }
        }).then(() => {
        })
    }

    // public GenerateRequestId() {
    //     newweb.lists
    //     // .getByTitle("Requestor Information Transaction")
    //     newweb.lists.getByTitle("Legal Department Requestor Information Transaction")

    //         .items.select("ID", "RequestID").orderBy("Created", false).top(1).get().then((results) => {
    //             if (results.length != 0) {
    //                 ////(results);

    //                 var reqid = results[0].RequestID;
    //                 const reqNumber = parseInt(reqid.slice(3));
    //                 const nextReqNumber: any = reqNumber + 1;
    //                 `REQ${nextReqNumber.toString().padStart(4, '0')}`;
    //                 this.setState({ requestid: `REQ${nextReqNumber.toString().padStart(4, '0')}` })



    //             } else {

    //                 this.setState({ requestid: "REQ0001" })

    //             }
    //         })
    // }
    // @autobind
    // private async CancelRequest(e) {

    //     if (!this.state.IsEtccwfthreeLoaded) {
    //         this.setState({ IsEtccNewFormLoaded: false });
    //         this.setState({ IsEtccwfthreeLoaded: true });
    //     }

    //     return;
    // }
    public GetAllsupportinglistDataReferral() {



        newweb.lists.getByTitle("Requestor Referral Type Master").

            items.select("ID", "Title","TitleArabic").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.Title,
                        text: item.Title
                    }));


                    this.setState({
                        RequestorReferral: options
                    })
                }
            })
        }
    public GetAllsupportinglistData() {


        // newweb.lists.getByTitle("Entity Type Master").
        newweb.lists.getByTitle("Legal Department Entity Type Master").

            items.select("ID", "Title", "TitleEnglish").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.TitleEnglish.trim(),
                        text: item.TitleEnglish
                    }));


                    this.setState({
                        EntityMaster: options
                    })
                }
            })



    }

    // validation

    public Formvalidation() {
        var Status = true;
        // ////(this.state.Attachments)
        if ($("#nameofentity").val() == "") {
            $("#error-entity-of-name").show()
            Status = false;
        } else {
            $("#error-entity-of-name").hide()

        }
        if (this.state.department1 == "") {
            $("#error-department").show()
            Status = false;
        } else {
            $("#error-department").hide()
        }




        if ($("#emaployeename").val() == "") {
            $("#error-employee-name").show()
            Status = false;
        } else {
            $("#error-employee-name").hide()

        }

        if ($("#emaployeeEmail").val() == "") {
            $("#error-employee-email").show()
            Status = false;
        } else {
            $("#error-employee-email").hide()

        }

        if (this.state.InAttachFile.length == 0) {

            (this.state.Attachments.length)
            if (this.state.Attachments.length == 0) {
                $("#atta-doc").show()
                Status = false;
            } else {
                $("#atta-doc").hide()
            }


        } else {
            $("#atta-doc").hide()

        }

        if (this.state.requesttypel1 == "") {
            $("#error-level1").show()
            Status = false;
        } else {
            $("#error-level1").hide()

        }
        if (this.state.requesttypel2 == "") {
            $("#error-level2").show()
            Status = false;
        } else {
            $("#error-level2").hide()

        }
        if (this.state.requesttypel3 == "") {
            $("#error-level3").show()
            Status = false;
        } else {
            $("#error-level3").hide()

        }



        return Status;
    }

    // public async GetWFApprovers() {
    //     return await newweb.lists.getByTitle("Legal Department Approver Master").

    //         // return await newweb.lists.getByTitle("Approver Master").
    //         items.select("ID", "ApproverName/Title", "ApproverName/ID").expand("ApproverName").top(1).get().then((results) => {

    //             if (results.length != 0) {

    //                 this.setState({ L1_UserIds: results[0].ApproverName.ID })
    //             }


    //         });

    // };
    public async GetWFApprovers() {
        let lstApproverIds = [];
        let IntiatorIds = [];

        return await newweb.lists.getByTitle("Legal Department Approver Master").items.select("ID", "ApproverName/Title", "DepartmentArabic/ArabicDepartmentName", "DepartmentArabic/Id", "ApproverName/ID", "Department/Title", "Department/Id").expand("ApproverName", "Department", "DepartmentArabic").get().then((results) => {
            if (results.length != 0) {
                results.forEach(item => {
                    if (item.Department.Title == this.state.selecteddepartmentDropdownOptionValve) {

                        item.ApproverName.forEach(element => {
                            IntiatorIds.push(element.ID)
                        });

                        this.setState({ L1_UserIds: IntiatorIds })
                    }

                    if (item.Department.Title != this.state.selecteddepartmentDropdownOptionValve) {
                        item.ApproverName.forEach(element => {
                            lstApproverIds.push(element.ID)
                        });
                        this.setState({ ApproverIds: lstApproverIds })

                    }

                });

            }


        });

    };

    public showFileName() {
        $(".delete_icon").addClass("active");

        var input: any = document.getElementById("fileupload");
        var fileCount = input.files.length;
        let myfile = (document.querySelector("#fileupload") as HTMLInputElement).files.length;
        for (var j = 0; j < myfile; j++) {
            let fileVal = (document.querySelector("#fileupload") as HTMLInputElement).files[j];
            // var Tag="Office Request Letter".files[j];
            fileArr.push(fileVal);
            // FileArrMatser.push(fileVal);
            totalattachmentlength.push(fileVal)
            attachemetmodified = "Modified"
        }
        this.setState({
            Attachments: fileArr,
        });

        (document.querySelector("#fileupload") as HTMLInputElement).value = '';
        //$("#fileupload_ReqLetter")[0].value ='';
    }
    public async Add_dynamic_permission_to_delete() {

        // const siteUrl = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/";
        // const siteUrl= "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form/";
        const siteUrl = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/";

        const groupName = "Dynamic Etcc Member Group";
        const userEmail = CurrentuserEmail;

        sp.setup({
            sp: {
                baseUrl: siteUrl
            }
        });

        const group = await newweb.siteGroups.getByName(groupName).users();
        newweb.siteGroups.getByName(groupName).users.add(userLogin).then(() => {


        })
    }
    public async clearselectedfile(key, mod) {

        swal({
            title: "Are you sure?",
            text: "You want to delete this file!",
            icon: "warning",
            buttons: ["No", "Yes"],
            dangerMode: true,
        } as any).then(async (willadd) => {
            if (willadd) {

                if (mod == "PHOTO") {
                    Picturefile.splice(key, 1);
                    Picturefile = [];
                    $(".image-upload-photos").show();
                    $("#filenametobedeleted-photo").remove()
                    this.setState({
                        Attachmentspic: Picturefile
                    })
                } else {

                    if (mod == "JOBPHOTO") {
                        JobPicturefile.splice(key, 1);
                        JobPicturefile = [];
                        $(".jobseeker-upload-photos").show()
                        $("#jobfilenametobedeleted-photo").remove()
                        this.setState({
                            JobAttachmentspic: JobPicturefile
                        })
                    } else {
                        fileArr.splice(key, 1);
                        this.setState({
                            Attachments: fileArr
                        })
                        totalattachmentlength.pop()
                    }


                }
                // UploadedDoc.splice(key, 1);

            }
        });


    }
    public async Upload(requestFolderUrl: string) {



        if (fileArr.length != 0) {
            //   var sessionid = new Date().getTime();
            // var datetime = sessionid.toString();
            for (var i = 0; i < fileArr.length; i++) {
                var ext = fileArr[i].name.split(/\.(?=[^\.]+$)/)
                if (ext[1] != "mp4" && ext[1] != "mov" && ext[1] != "wmv" && ext[1] != "flv" && ext[1] != "mov"
                    && ext[1] != "avi" && ext[1] != "avchd" && ext[1] != "webm" && ext[1] != "mkv") {
                    let CurrentTime = moment().format('DMYYYYHMS');
                    // FileNameGenerated = tempfilename[0] + "-" + CurrentTime + "." + tempfilename[1] + "";
                    //   var tempfilename = fileArr[i].name.split(/\.(?=[^\.]+$)/);//split(".");
                    // var  filename  = tempfilename[0] + "-" + CurrentTime + "." + tempfilename[1] + "";
                    var tempfilename = fileArr[i].name.split(/\.(?=[^\.]+$)/);//split(".");
                    var filename = tempfilename[0] + "-" + CurrentTime + "." + tempfilename[1] + "";
                    // var tempfilename = fileArr[i].name.split(".");
                    // var filename = fileArr[i].name + "_" + CurrentTime;
                    ////(fileArr[i]);
                    // await newweb.getFolderByServerRelativeUrl(this.props.context.pageContext.web.serverRelativeUrl +
                    //     `/ETCC%20Attachment`)
                    await newweb.getFolderByServerRelativeUrl(requestFolderUrl)
                        .files.add(filename, fileArr[i], true,)
                        .then((data) => {
                            data.file.getItem().then((item) => {
                                item.update({
                                    RequestId: this.state.requestid,
                                    UploadedBy: "Initiated",

                                }).then(() => {

                                })
                            });

                        })
                        .catch((error) => {
                            ////(error);
                            this.ErrorLog(error, "uploadedit");

                        });
                } else {
                    swal({
                        title: "Please select document file",
                        icon: "warning",
                    } as any)

                    return false;

                }
            }
            setTimeout(async () => {

                await this.RemovePermission();

            }
                , 400);

        }


    }
    @autobind
    private async CancelRequest(e) {

        if (!this.state.IsLegalEtccwfthreeEnglishLoaded) {
            this.setState({ IsLegalEditpageEnglishLoaded: false });
            this.setState({ IsLegalEtccwfthreeEnglishLoaded: true });
        }

        return;
    }
    public removepayslip_errmsg2() {
        $("#error-entity-type").hide();
    }
    // public removepayslip_errmsg3() {
    //     $("#error-level1").hide();
    // }


    // adding user permission
    public async Add_dynamic_permission() {

        // const siteUrl = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/";
        // const siteUrl= "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form/";
        const siteUrl = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/";

        const groupName = "Dynamic Etcc Member Group";
        const userEmail = CurrentuserEmail;

        sp.setup({
            sp: {
                baseUrl: siteUrl
            }
        });

        const group = await newweb.siteGroups.getByName(groupName).users();
        newweb.siteGroups.getByName(groupName).users.add(userLogin).then(() => {

            this.saveData();

        })
    }


    public async RemovePermission() {
        const groupName2 = "Dynamic Etcc Member Group";
        const userEmail = CurrentuserEmail;

        const group = newweb.siteGroups.getByName(groupName2)

        await group.users.removeById(this.state.UserId).then((res) => {
            ////(res, "removed");
        })


    }

    public async saveData() {
        if (Submmittype == "English") {
            // await this.Add_dynamic_permission().then(async () => {

            let validation = this.Formvalidation();
            if (validation) {
                await this.SavelistData()
            }

        } else {
            swal({
                title: `Your initial submission is in arabic`,
                text: "Please proceed with the same language you used for initial submission.",
                icon: "warning"
            })
        }
    }

    public async ErrorLog(error, functionname) {
        await newweb.lists.getByTitle("Error Log Wf3").items.add({

            // FileName:"ServiceProvider",
            // LineNumber:"26",
            Error:error.message,
            FunctionName: functionname,

        })
    }

    public async SavelistData() {

        // await this.Formvalidation();

        await this.GetWFApprovers().then(() => {

            try {

                swal({
                    text: "Please wait and do not refresh the page!",
                    button: false,
                    closeOnClickOutside: false,
                } as any);
                let comments = document.getElementById("comments")['value'];
                const approverIds = { "results": this.state.L1_UserIds };
                const ApproverIds = { "results": this.state.L1_UserIds };
                var NameEntity = $("#nameofentity").val();
                var EmployeeName = $("#emaployeename").val();
                var Email = $("#emaployeeEmail").val();


                newweb.lists.getByTitle("Legal Department Requestor Information Transaction")
                    .items.getById(this.state.Id).update({
                        EntityType: this.state.entityname,
                        NameOfEntity: NameEntity,
                        EmployeeName: EmployeeName,
                        EmployeeEmail: Email,
                        Level1: this.state.requesttypel1,
                        Level2: this.state.requesttypel2,
                        Level3: this.state.requesttypel3,
                        RequestID: this.state.requestid,
                        Level1En: this.state.selectedLevelOneDropdownvalue,
                        Level2En: this.state.selectedLevelTwoDropdownvalue,
                        Level3En: this.state.selectedLevelThreeDropdownvalue,
                        // Department: this.state.selcteddep1,
                        Department: this.state.department1,

                        Year: moment().format("YYYY"),
                        Month: moment().format("MMM"),
                        // WorkFlowStatus: "Re-Submitted",
                        WorkFlowStatus: "اعادة التقديم",
                        ProcessorId: approverIds,
                        ApproversId: ApproverIds,
                        // ProcessorId: this.state.L1_UserIds,
                        Status: "قيد الانتظار",
                        InitatorComments: comments,
                        Level1Modified: (this.state.LevelOneDropdownEnvalue != this.state.selectedLevelOneDropdownvalue) ? true : false,
                        Level2Modified: (this.state.LevelTwoDropdownEnvalue != this.state.selectedLevelTwoDropdownvalue) ? true : false,
                        Level3Modified: (this.state.LevelThreeDropdownEnvalue != this.state.selectedLevelThreeDropdownvalue) ? true : false,

                        CommentModified: (comments != "") ? true : false,
                        // CommentModified: (this.state.ApproverComments != comments) ? true : false
                        EntityTypeModified: (this.state.oldEntityType != this.state.entityname) ? true : false,
                        NameOfEntityModified: (this.state.nameofentity != NameEntity) ? true : false,
                        EmployeeNameModified: (this.state.employeename != EmployeeName) ? true : false,
                        EmployeeEmailModified: (this.state.employeeemail != Email) ? true : false,
                        DepartmentModified: (this.state.olddepartment != this.state.department1) ? true : false,
                        // AttachmentModified:(this.state.InAttachFile.length > this.state.Attachments.length) ? true : (this.state.InAttachFile.length < this.state.Attachments.length)?false:true, // 3 > 3+1 =4 // 4 > 4-1 =3
                        AttachmentModified: (attachemetmodified != "") ? true : false, // 3 > 3+1 =4 // 4 > 4-1 =3
                        PendindWithId: approverIds

                    }).then(async () => {
                        // this.save_work_flow_history()
                        await this.AddHistory("اعادة التقديم");

                        let level1 = this.state.selectedLevelOneDropdownvalue.trim();
                        let level2 = this.state.selectedLevelTwoDropdownvalue.trim();
                        let level3 = this.state.selectedLevelThreeDropdownvalue.trim();

                        if (level1 && level2 && level3) {
                            await this.createFolders(level1, level2, level3).then(async (requestFolderUrl) => {

                                if (fileArr.length > 0) {
                                    await this.Upload(requestFolderUrl);
                                }
                            })
                        } else {
                            if (fileArr.length > 0) {
                                let level1 = this.state.selectedLevelOneDropdownvalue.trim();
                                let level2 = this.state.selectedLevelTwoDropdownvalue.trim();
                                let level3 = this.state.selectedLevelThreeDropdownvalue.trim();
                                await this.createYearMonthFolders(level1, level2, level3).then(async (requestFolderUrl) => {

                                    await this.Upload(requestFolderUrl);
                                })

                            }

                        }



                    }).then(async () => {

                        swal({
                            title: "Submitted Successfully!",
                            icon: "success",
                            buttons: [false],
                            timer: 3000
                        }).then(() => {

                            location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"


                        })


                    })


            }
            catch (e) {
                console.error(e);
                this.ErrorLog(e, "savedataedit");

            }
        })
    }

    private async AddHistory(status: string) {
        let assigned = [];
        if (this.state.UserId) {
            assigned.push(this.state.UserId);
        }
        const approverIds = { "results": assigned };
        var comments = $("#comments").val();

        newweb.lists.getByTitle("Legal Department Work Flow History")
            .items.add({
                RequestID: this.state.requestid,
                ActionTakenOn: moment().format("MMM/DD/YYYY H:mm A"),
                ActionTakenById: this.state.UserId,
                AssignedToId: approverIds,
                Status: status,
                Comments: comments,
                CurrentPosition: this.state.Currentposition,
                Department: this.state.Department,
                ApproverLevel: 'Initiator'
            })
    }


    ///
    public Outreachformvalidation() {

        var Status = true;


        if ($("#nameofentity").val() == "") {
            $("#error-entity-of-name").show()
            Status = false;
        } else {
            $("#error-entity-of-name").hide()
        }


        if (!this.state.selecteddepartmentDropdownOption) {
            $("#error-department").show()
            Status = false;
        } else {
            $("#error-department").hide()
        }

        if (!this.state.entityname) {
            $("#error-entity-type").show()
            Status = false;
        } else {
            $("#error-entity-type").hide()
        }


        if ($("#emaployeename").val() == "") {
            $("#error-employee-name").show()
            Status = false;
        } else {
            $("#error-employee-name").hide()
        }

        if ($("#emaployeeEmail").val() == "") {
            $("#error-employee-email").show()
            Status = false;
        } else {
            $("#error-employee-email").hide()
        }




        if (this.state.selectedLevelOneDropdownOption == "" || this.state.selectedLevelOneDropdownOption == "Select") {
            $("#error-level1").show()
            Status = false;
        } else {
            $("#error-level1").hide()
        }
        if (this.state.selectedLevelTwoDropdownOption == "" ||

            this.state.selectedLevelTwoDropdownOption == "Select"
        ) {
            $("#error-level2").show()
            Status = false;
        } else {
            $("#error-level2").hide()
        }
        if (this.state.selectedLevelThreeDropdownOption == "" ||

            this.state.selectedLevelThreeDropdownOption == "Select"
        ) {
            $("#error-level3").show()
            Status = false;
        } else {
            $("#error-level3").hide()


        }

        // request_status date-of-request referral-requestor category nafis_reg_status job_seeker_name
        // if ($("#nafis_reg_status").val() == "") {
        //     $("#error-nafis_reg_status").show()
        //     Status = false;
        // } else {
        //     $("#error-nafis_reg_status").hide()
        // }
        if ($(".job_seeker_name").val() == "") {
            $("#error-job_seeker_name").show()
            Status = false;
        } else {
            $("#error-job_seeker_name").hide()
        }
        if ($(".category").val() == "Select") {
            $("#error-category").show()
            Status = false;
        } else {
            $("#error-category").hide()
        }
        if ($(".date-of-request").val() == "") {
            $("#error-date-of-request").show()
            Status = false;
        } else {
            $("#error-date-of-request").hide()
        }
        if (!this.state.RequestorReferralvalue ){
            $("#error-referral-requestor").show()
            Status = false;
        } else {
            $("#error-referral-requestor").hide()
        }
        {this.state.RequestorReferralOthers1==true 
            if ($(".ReferralOthers").val() == "") {
                $("#error-ReferralOthers").show();
                $(".ReferralOthers").focus();
                Status = false;
            } else {
                $("#error-ReferralOthers").hide()
            }
        }
        if ($(".request_status").val() == "Select") {
            $("#error-request_status").show()
            Status = false;
        } else {
            $("#error-request_status").hide()
        }



        if ($(".job_seeker_email").val() != "") {

            var mailformat = /^\w+([\.-]?\w+)*@\w+([\.-]?\w+)*(\.\w{2,3})+$/;
            if (($(".job_seeker_email") as any).val().match(mailformat)) {
                $("#error-format-job_seeker_email").hide();

            }
            else {
                $("#error-format-job_seeker_email").show();
                Status = false;
            }


        }


        if ($(".job_seeker_contact").val() != "") {
            var fnumber: any = $(".job_seeker_contact").val()
            var number: any = fnumber.replace(/\s/g, "")


            if (number.startsWith("+971") == true) {

                if (number.length == "13" || number.length == 13 || number.length == "12" || number.length == 12) {
                    $("#error-job_seeker_contact").hide()
                } else {
                    $("#error-job_seeker_contact").show()
                    Status = false
                }
            } else if (number.startsWith("0") == true) {
                if (number.length == "10" || number.length == 10 || number.length == "9" || number.length == 9) {
                    $("#error-job_seeker_contact").hide()
                } else {
                    $("#error-job_seeker_contact").show()
                    Status = false
                }
            } else {
                if (number.length == "9" || number.length == 9) {
                    $("#error-job_seeker_contact").hide()
                } else {
                    $("#error-job_seeker_contact").show()
                    Status = false
                }
            }

        }


        // if ($(".job_seeker_emirates_id_no").val() != "") {
        //     $("#error-job_seeker_emirates_id_no").hide();

        // } else {
        //     $("#error-job_seeker_emirates_id_no").show();
        //     Status = false
        // }




        if ($(".job_seeker_emirates_id_no").val() != "") {
            var inputValue: any = $(".job_seeker_emirates_id_no").val()
            var numbers = /^[0-9]+$/;
            var without_sign_enirate = inputValue.replace(/-/g, '');
            //(without_sign_enirate);

            var emrid: any = $(".job_seeker_emirates_id_no").val().toString();
            var phone = $.trim(($(".job_seeker_emirates_id_no") as any).val());
            if (emrid.replace(/-/g, '').length == 15) {
                $("#error-emirates-id-format").hide();
                if (phone.replace(/-/g, '').match(numbers)) {
                    $("#error-emirates-id-format").hide();
                    if (emrid.startsWith("784")) {
                        $("#error-emirates-id-format").hide();
                        if (/^\d{3}\d{4}\d{7}\d{1}$/.test(inputValue)) {
                            // Apply the formatting based on the specified pattern
                            let formattedValue = inputValue.substr(0, 3) + '-' + inputValue.substr(3, 4) + '-' + inputValue.substr(7, 7) + '-' + inputValue.substr(14, 1);

                            // Display the formatted value in the input field
                            $(".job_seeker_emirates_id_no").val(formattedValue);
                        }
                    } else {

                        Status = false
                        //("784");

                        $("#error-emirates-id-format").show();
                    }
                } else {
                    Status = false
                    //("not-number");
                    $("#error-emirates-id-format").show();
                }
            } else {

                Status = false
                //("lenth-number", emrid.length);
                $("#error-emirates-id-format").show();
            }
        }

        // if ($(".job_seeker_age").val() == "Select") {
        //     $("#error-job_seeker_age").show()
        //     Status = false;
        // } else {
        //     $("#error-job_seeker_age").hide()
        // }
        return Status;

    }

    public Formvalidation_compaint() {
        var Status = true;


        if ($("#nameofentity").val() == "") {
            $("#error-entity-of-name").show()
            Status = false;
        } else {
            $("#error-entity-of-name").hide()
        }


        if (!this.state.selecteddepartmentDropdownOption) {
            $("#error-department").show()
            Status = false;
        } else {
            $("#error-department").hide()
        }

        if (!this.state.entityname) {
            $("#error-entity-type").show()
            Status = false;
        } else {
            $("#error-entity-type").hide()
        }


        if ($("#emaployeename").val() == "") {
            $("#error-employee-name").show()
            Status = false;
        } else {
            $("#error-employee-name").hide()
        }

        if ($("#emaployeeEmail").val() == "") {
            $("#error-employee-email").show()
            Status = false;
        } else {
            $("#error-employee-email").hide()
        }

        if ($(".complaint_contact").val() != "") {
            var fnumber: any = $(".complaint_contact").val()
            var number: any = fnumber.replace(/\s/g, "")


            if (number.startsWith("+971") == true) {

                if (number.length == "13" || number.length == 13 || number.length == "12" || number.length == 12) {
                    $("#error-format-complaint_contact").hide()
                } else {
                    $("#error-format-complaint_contact").show()
                    Status = false
                }
            } else if (number.startsWith("0") == true) {
                if (number.length == "10" || number.length == 10 || number.length == "9" || number.length == 9) {
                    $("#error-format-complaint_contact").hide()
                } else {
                    $("#error-format-complaint_contact").show()
                    Status = false
                }
            } else {
                if (number.length == "9" || number.length == 9) {
                    $("#error-format-complaint_contact").hide()
                } else {
                    $("#error-format-complaint_contact").show()
                    Status = false
                }
            }

        }


        if (this.state.selectedLevelOneDropdownOption == "" || this.state.selectedLevelOneDropdownOption == "Select") {
            $("#error-level1").show()
            Status = false;
        } else {
            $("#error-level1").hide()
        }
        if (this.state.selectedLevelTwoDropdownOption == "" ||

            this.state.selectedLevelTwoDropdownOption == "Select"
        ) {
            $("#error-level2").show()
            Status = false;
        } else {
            $("#error-level2").hide()
        }
        if (this.state.selectedLevelThreeDropdownOption == "" ||

            this.state.selectedLevelThreeDropdownOption == "Select"
        ) {
            $("#error-level3").show()
            Status = false;
        } else {
            $("#error-level3").hide()


        }



        if ($(".complaint_name").val() == "") {
            $("#error-complaint_name").show()
            Status = false;
        } else {
            $("#error-complaint_name").hide()
        }

        if ($(".complaint_email_id").val() == "") {
            $("#error-complaint_email_id").show();
            $(".complaint_email_id").focus()
            Status = false;
        } else {
            $("#error-complaint_email_id").hide()
        }


        if ($(".complaint_email_id").val() != "") {

            var mailformat = /^\w+([\.-]?\w+)*@\w+([\.-]?\w+)*(\.\w{2,3})+$/;
            if (($(".complaint_email_id") as any).val().match(mailformat)) {
                $("#error-email-id-format").hide();

            }
            else {
                $("#error-email-id-format").show();
                $(".complaint_email_id").focus();
                Status = false;
            }


        }
        if ($(".complaint_contact").val() == "") {
            $("#error-complaint_contact").show()
            Status = false;
        } else {
            $("#error-complaint_contact").hide()
        }

        if ($(".complaint_requestdate").val() == "") {
            $("#error-complaint_requestdate").show()
            Status = false;
        } else {
            $("#error-complaint_requestdate").hide()
        }


        if ($(".numberofcells").val() == "Select") {
            $("#error-numberofcells").show()
            Status = false;
        } else {
            $("#error-numberofcells").hide()
        }

        if ($(".complaint_request_Status").val() == "") {
            $("#error-complaint_request_Status").show()
            Status = false;
        } else {
            $("#error-request_Status").hide()
        }

        // if ($(".complaint_emirates_id_no").val() != "") {
        //     $("#error-complaint_emirates_id_no").hide();

        // } else {
        //     $("#error-complaint_emirates_id_no").show();
        //     Status = false
        // }




        if ($(".complaint_emirates_id_no").val() != "") {
            var inputValue: any = $(".complaint_emirates_id_no").val()
            var numbers = /^[0-9]+$/;
            var without_sign_enirate = inputValue.replace(/-/g, '');
            //(without_sign_enirate);

            var emrid: any = $(".complaint_emirates_id_no").val().toString();
            var phone = $.trim(($(".complaint_emirates_id_no") as any).val());
            if (emrid.replace(/-/g, '').length == 15) {
                $("#error-emirates-id-format").hide();
                if (phone.replace(/-/g, '').match(numbers)) {
                    $("#error-emirates-id-format").hide();
                    if (emrid.startsWith("784")) {
                        $("#error-emirates-id-format").hide();
                        if (/^\d{3}\d{4}\d{7}\d{1}$/.test(inputValue)) {
                            // Apply the formatting based on the specified pattern
                            let formattedValue = inputValue.substr(0, 3) + '-' + inputValue.substr(3, 4) + '-' + inputValue.substr(7, 7) + '-' + inputValue.substr(14, 1);

                            // Display the formatted value in the input field
                            $(".complaint_emirates_id_no").val(formattedValue);
                        }
                    } else {

                        Status = false
                        //("784");

                        $("#error-emirates-id-format").show();
                    }
                } else {
                    Status = false
                    //("not-number");
                    $("#error-emirates-id-format").show();
                }
            } else {

                Status = false
                //("lenth-number", emrid.length);
                $("#error-emirates-id-format").show();
            }
        }

        // if ($(".complaint_age").val() == "Select") {
        //     $("#error-complaint_age").show()
        //     Status = false;
        // } else {
        //     $("#error-complaint_age").hide()
        // }
        return Status;
    }

    public validate_reports_table() {

        let inputs = document.querySelectorAll('#reports_tables input[type="datetime-local"]');
        let textareas = document.querySelectorAll('#reports_tables textarea');

        let isValid = true;
        var table = document.getElementById("add_new_reports");
        var rows: number = table.getElementsByTagName("tr").length
        if (rows == 0) {
            isValid = false;
        }
        // Check input fields
        inputs.forEach(input => {
            if ((input as HTMLInputElement).value.trim() == '') {
                isValid = false;
            }
        });

        // Check textareas
        textareas.forEach(textarea => {
            if ((textarea as HTMLTextAreaElement).value.trim() == '') {
                isValid = false;
            }
        });

        if (!isValid) {
            document.getElementById('error-reports-table').style.display = 'block';
        } else {
            document.getElementById('error-reports-table').style.display = 'none';
        }


        return isValid

    }


    public async Add_dynamic_permission_for_out() {

        // const siteUrl = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/";
        // const siteUrl= "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form/";
        const siteUrl = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/";

        const groupName = "Dynamic Etcc Member Group";
        const userEmail = CurrentuserEmail;

        sp.setup({
            sp: {
                baseUrl: siteUrl
            }
        });


        await newweb.siteGroups.getByName(groupName).users.add(userLogin)
    }
    public async saveOutreachdata() {

        try {
            if (Submmittype == "English") {


                let validation = this.state.Outreach_L3_complaint == false ?
                    this.Outreachformvalidation() && this.validate_reports_table() : this.Formvalidation_compaint() && this.validate_call_reports_table()

                if (validation) {
                    swal({
                        text: "Please wait and do not refresh the page!",
                        button: false,
                        closeOnClickOutside: false,
                    } as any);
                    await this.Add_dynamic_permission_for_out();


                    const approverIds = { "results": this.state.OutreachApprover };
                    debugger

                    if (this.state.Outreach_L3_complaint == false) {


                        await newweb.lists.getByTitle("Legal Department Requestor Information Transaction")
                            .items.getById(this.state.Id).update({
                                SubmissionType: "English",
                                EntityType: this.state.entityname,
                                NameOfEntity: $("#nameofentity").val(),
                                EmployeeName: $("#emaployeename").val(),
                                EmployeeEmail: $("#emaployeeEmail").val(),
                                Department: this.state.selecteddepartmentDropdownOption,
                                Level1En: this.state.selectedLevelOneDropdownOption,
                                Level2En: this.state.selectedLevelTwoDropdownOption,
                                Level3En: this.state.selectedLevelThreeDropdownOption,
                                Level1: this.state.selectedLevelOneDropdownvalue,
                                Level2: this.state.selectedLevelTwoDropdownvalue,
                                Level3: this.state.selectedLevelThreeDropdownvalue,
                                Position: this.state.Currentposition,
                                WorkFlowStatus: "Pending With Etcc Partnership",
                                ProcessorId: approverIds,
                                ApproversId: approverIds,
                                Status: "قيد الانتظار",
                                InitatorComments: $("#comments").val(),
                                PendindWithId: approverIds,
                                DeptTypeOutreach: true,
                                RequestStatus: $(".request_status").val(),
                                DateofRequest: $(".date-of-request").val(),
                                Requestor: this.state.RequestorReferralvalue,
                                RequestorReferralOthers:$(".ReferralOthers").val(),

                                Category: $(".category").val(),
                                NafisRegistrationStatus: $(".nafis_reg_status").val(),
                                Name: $(".job_seeker_name").val(),
                                Contact: $(".job_seeker_contact").val(),
                                Email: $(".job_seeker_email").val(),
                                Qualification: $(".job_seeker_qualification").val(),
                                Specialization: $(".job_seeker_specialization").val(),
                                Experinece: $(".job_seeker_exp").val(),
                                Emirate: $(".job_seeker_emirate").val(),
                                City: $(".job_seeker_city").val(),
                                JobSeekersstatus: $(".job_seeker_status").val(),
                                CompanyEntityName: $(".job_seeker_entity_name").val(),
                                TypeofRequest: $(".job_seeker_type_of_req").val(),
                                EmiratesID: $(".job_seeker_emirates_id_no").val(),
                                Age: $(".job_seeker_age").val()
                            }).then(async () => {
                                await this.add_Reports(this.state.requestid)
                            })

                    } else {


                        await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").
                            items.getById(this.state.Id).update({

                                SubmissionType: "English",
                                EntityType: this.state.entityname,
                                NameOfEntity: $("#nameofentity").val(),
                                EmployeeName: $("#emaployeename").val(),
                                EmployeeEmail: $("#emaployeeEmail").val(),
                                Department: this.state.selecteddepartmentDropdownOption,
                                Level1En: this.state.selectedLevelOneDropdownOption,
                                Level2En: this.state.selectedLevelTwoDropdownOption,
                                Level3En: this.state.selectedLevelThreeDropdownOption,
                                Level1: this.state.selectedLevelOneDropdownvalue,
                                Level2: this.state.selectedLevelTwoDropdownvalue,
                                Level3: this.state.selectedLevelThreeDropdownvalue,
                                Position: this.state.Currentposition,

                                WorkFlowStatus: "Pending With Etcc Partnership",
                                ProcessorId: approverIds,
                                ApproversId: approverIds,
                                Status: "قيد الانتظار",
                                InitatorComments: $("#comments").val(),
                                PendindWithId: approverIds,
                                DeptTypeOutreach: true,
                                ComplaintName: $(".complaint_name").val(),
                                ComplaintEmail: $(".complaint_email_id").val(),
                                ComplaintContact: $(".complaint_contact").val(),
                                ComplaintRequestDate: $(".complaint_requestdate").val(),
                                NumberofCells: $(".numberofcells").val(),
                                FinalReport: $(".final_result").val(),
                                Complaint: this.state.Outreach_L3_complaint,
                                Complaint_EmiratesID: $(".complaint_emirates_id_no").val(),
                                Complaint_Age: $(".complaint_age").val(),
                                Complaint_RequestStatus: $(".complaint_request_Status").val(),
                            }).then(async () => {
                                await this.Upload_photos()
                            })

                    }


                }

            } else {
                swal({
                    title: `Your initial submission is in arabic`,
                    text: "Please proceed with the same language you used for initial submission.",
                    icon: "warning"
                })
            }
        }
        catch (error) {
            //(error);
            this.ErrorLog(error, "saveOutreachdataedit");

        }
    }

    private createYear_Month_Folders = async (): Promise<any> => {

        const currentYear = moment().format('YYYY');
        const currentMonth = moment().format('MMM');
        Dept_folder_value = this.state.selecteddepartmentDropdownOption
        let level1 = this.state.selectedLevelOneDropdownvalue.trim();
        let level2 = this.state.selectedLevelTwoDropdownvalue.trim();
        let level3 = this.state.selectedLevelThreeDropdownvalue.trim();

        level3 = level3.replace("/", "_");
        // const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/ETCC%20Attachment/${level1}`;
        const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/Legal Department ETCC Attachment/${Dept_folder_value}/${level1}`;

        const level2FolderUrl = `${level1FolderUrl}/${level2}`;
        const level3FolderUrl = `${level2FolderUrl}/${level3}`;
        let yearFolderUrl = `${level2FolderUrl}/${currentYear}`;

        if (level3 != "NA") {

            yearFolderUrl = `${level3FolderUrl}/${currentYear}`


        }
        const monthFolderUrl = `${yearFolderUrl}/${currentMonth}`;
        const requestFolderUrl = `${monthFolderUrl}/${this.state.requestid}`;



        try {

            // Create level1 folder if it doesn't exist
            let level1folder = await newweb.getFolderByServerRelativePath(level1FolderUrl).select('Exists').get();
            if (!level1folder.Exists) {
                await newweb.folders.add(level1FolderUrl);
            }
            // Create level2 folder if it doesn't exist
            const level2folder = await newweb.getFolderByServerRelativePath(level2FolderUrl).select('Exists').get();
            if (!level2folder.Exists) {
                await newweb.folders.add(level2FolderUrl);
            }
            if (level3 != "NA") {
                // Create level3 folder if it doesn't exist
                const level3folder = await newweb.getFolderByServerRelativePath(level3FolderUrl).select('Exists').get();
                if (!level3folder.Exists) {
                    await newweb.folders.add(level3FolderUrl);

                }
            }
            // Create the year folder if it doesn't exist
            const yearFolder = await newweb.getFolderByServerRelativePath(yearFolderUrl).select('Exists').get();
            if (!yearFolder.Exists) {
                await newweb.folders.add(yearFolderUrl);

            }

            // Create the month folder if it doesn't exist
            const monthFolder = await newweb.getFolderByServerRelativePath(monthFolderUrl).select('Exists').get();
            if (!monthFolder.Exists) {
                await newweb.folders.add(monthFolderUrl);

            }
            // Create request folder if it doesn't exist
            const request = await newweb.getFolderByServerRelativePath(requestFolderUrl).select('Exists').get();
            if (!request.Exists) {
                // await newweb.getFolderByServerRelativePath(requestFolderUrl);
                await newweb.folders.add(requestFolderUrl);

            }

        } catch (error) {
            //(error);
            this.ErrorLog(error, "createYear_Month_Folders_edit");

        }

        return { requestFolderUrl, monthFolderUrl };
    };
    public async Upload_photos() {
        try {
            const result = await this.createYear_Month_Folders();
            /// await this.CreatedFolder_start_from_Dept()
            const currentDate = new Date();
            const currentYear = moment().format('YYYY');
            const currentMonth = moment().format('MMM');
            const level1 = this.state.selectedLevelOneDropdownOption.trim();
            const level2 = this.state.selectedLevelTwoDropdownOption.trim();
            const level3 = this.state.selectedLevelThreeDropdownOption.trim();


            if (Picturefile.length != 0) {
                for (const file of Picturefile) {
                    const ext = file.name.split(/\.(?=[^\.]+$)/);

                    const CurrentTime = moment().format('DMYYYYHMS');
                    const tempfilename = file.name.split(/\.(?=[^\.]+$)/);
                    const filename = `${tempfilename[0]}-${CurrentTime}.${tempfilename[1]}`;

                    const data = await newweb.getFolderByServerRelativeUrl(result.requestFolderUrl)
                        .files.add(filename, file, true);

                    const item = await data.file.getItem();
                    await item.update({
                        RequestId: this.state.requestid,
                        Date: `${moment().format("MMM/DD/YYYY H:mm A")}`,
                        UploadedBy: "Initiated",
                        BelongsTo: "Photo"

                    })



                }

                await this.Upload_complaintattachment()
            } else {

                await this.Upload_complaintattachment()
            }


        } catch (error) {
            //(error);
            this.ErrorLog(error, "uploadphotoedit");

        }
    }

    public async Upload_complaintattachment() {
        try {
            const result = await this.createYear_Month_Folders();
            /// await this.CreatedFolder_start_from_Dept()
            const currentDate = new Date();
            const currentYear = moment().format('YYYY');
            const currentMonth = moment().format('MMM');
            const level1 = this.state.selectedLevelOneDropdownOption.trim();
            const level2 = this.state.selectedLevelTwoDropdownOption.trim();
            const level3 = this.state.selectedLevelThreeDropdownOption.trim();


            if (fileArr.length != 0) {
                for (const file of fileArr) {
                    const ext = file.name.split(/\.(?=[^\.]+$)/);

                    const CurrentTime = moment().format('DMYYYYHMS');
                    const tempfilename = file.name.split(/\.(?=[^\.]+$)/);
                    const filename = `${tempfilename[0]}-${CurrentTime}.${tempfilename[1]}`;

                    const data = await newweb.getFolderByServerRelativeUrl(result.requestFolderUrl)
                        .files.add(filename, file, true);

                    const item = await data.file.getItem();
                    await item.update({
                        RequestId: this.state.requestid,
                        Date: `${moment().format("MMM/DD/YYYY H:mm A")}`,
                        UploadedBy: "Initiated",
                        BelongsTo: "Complaint-Attachment"

                    });

                }
                await this.addworkflowhistrydata("Complaint")
            } else {
                await this.addworkflowhistrydata("Complaint")
            }



        } catch (error) {
            //(error);
            this.ErrorLog(error, "Upload_complaintattachment_edit");

        }
    }

    public async add_Reports(reqid_no) {
        var successCount = 0;

        // Define a variable to keep track of the total number of items to be added
        var totalRows = $("table#reports_tables tbody tr").length;
        var table = document.getElementById("reports_tables");
        var rows = table.getElementsByTagName("tr");
        var handler = this; // Store reference to 'this' for later use
        $("table#reports_tables tbody tr").each(function () {
            var dates = $(this).find(".reports_dates").val();
            var text = $(this).find(".reports_comments").val();
            var Ordervalues = $(this).find(".ordernumber").val();
            //(moment(dates).format("DD/MM/YYYY hh:mm:ss,A"), text);


            newweb.lists.getByTitle("Reports Master").items.add({
                Date: dates,
                Updates: text,
                RequestID: reqid_no,
                OrderNumber: Ordervalues
            }).then(() => {
                successCount++;
                if (successCount === totalRows) {
                    //("All items have been successfully added.");
                    handler.addworkflowhistrydata("")
                }
            })


        });



    }
    public addworkflowhistrydata(mod) {
        var comments = $("#comments").val();
        var teaxtvalues = "تم التقديم"//submitted
        var userid = [this.state.UserId]
        newweb.lists.getByTitle("Legal Department Work Flow History")
            .items.add({
                RequestID: this.state.requestid,
                ActionTakenOn: moment().format("MMM/DD/YYYY H:mm A"),
                ActionTakenById: this.state.UserId,
                AssignedToId: {
                    results: userid
                },
                Status: teaxtvalues,
                Comments: comments,
                CurrentPosition: this.state.Currentposition,
                Department: this.state.Department,
                ApproverLevel: 'Initiator'
            }).then(() => {
                if (mod == "") {
                    this.Upload_EmiratesId()
                } else {
                    this.call_add_Reports(this.state.requestid);
                    // this.SuccessfullySubmitted()
                }

            })
    }



    public async call_add_Reports(rqid) {
        var successCount = 0;

        // Define a variable to keep track of the total number of items to be added
        var totalRows = $("table#callreports_tables tbody tr").length;
        var table = document.getElementById("callreports_tables");
        var rows = table.getElementsByTagName("tr");
        var handler = this; // Store reference to 'this' for later use
        $("table#callreports_tables tbody tr").each(function () {
            var dates = $(this).find(".callreports_dates").val();
            var text = $(this).find(".callreports_comments").val();
            var Ordervalues = $(this).find(".ordernumber").val();
            ////(moment(dates).format("DD/MM/YYYY hh:mm:ss,A"), text);


            newweb.lists.getByTitle("Complaint Call Reports Master").items.add({
                Date: dates,
                Updates: text,
                RequestID: rqid,
                OrderNumber: Ordervalues
            }).then(() => {
                successCount++;
                if (successCount === totalRows) {
                    ////("All items have been successfully added.");
                    handler.SuccessfullySubmitted()
                }
            })


        });



    }
    private create_Year_Month_Folders = async (): Promise<any> => {
        const currentDate = new Date();
        let filepath: string = "";
        const currentYear = moment().format('YYYY');
        const currentMonth = moment().format('MMM');
        Dept_folder_value = this.state.selecteddepartmentDropdownOption
        let level1 = this.state.selectedLevelOneDropdownvalue.trim();
        let level2 = this.state.selectedLevelTwoDropdownvalue.trim();
        let level3 = this.state.selectedLevelThreeDropdownvalue.trim();

        level3 = level3.replace("/", "_");
        // const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/ETCC%20Attachment/${level1}`;
        const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/Legal Department ETCC Attachment/${Dept_folder_value}/${level1}`;

        const level2FolderUrl = `${level1FolderUrl}/${level2}`;
        const level3FolderUrl = `${level2FolderUrl}/${level3}`;
        let yearFolderUrl = `${level2FolderUrl}/${currentYear}`;

        if (level3 != "NA") {

            yearFolderUrl = `${level3FolderUrl}/${currentYear}`


        }
        const monthFolderUrl = `${yearFolderUrl}/${currentMonth}`;
        const requestFolderUrl = `${monthFolderUrl}/${this.state.requestid}`;



        try {

            // Create level1 folder if it doesn't exist
            let level1folder = await newweb.getFolderByServerRelativePath(level1FolderUrl).select('Exists').get();
            if (!level1folder.Exists) {
                await newweb.folders.add(level1FolderUrl);
            }
            // Create level2 folder if it doesn't exist
            const level2folder = await newweb.getFolderByServerRelativePath(level2FolderUrl).select('Exists').get();
            if (!level2folder.Exists) {
                await newweb.folders.add(level2FolderUrl);
            }
            if (level3 != "NA") {
                // Create level3 folder if it doesn't exist
                const level3folder = await newweb.getFolderByServerRelativePath(level3FolderUrl).select('Exists').get();
                if (!level3folder.Exists) {
                    await newweb.folders.add(level3FolderUrl);

                }
            }
            // Create the year folder if it doesn't exist
            const yearFolder = await newweb.getFolderByServerRelativePath(yearFolderUrl).select('Exists').get();
            if (!yearFolder.Exists) {
                await newweb.folders.add(yearFolderUrl);

            }

            // Create the month folder if it doesn't exist
            const monthFolder = await newweb.getFolderByServerRelativePath(monthFolderUrl).select('Exists').get();
            if (!monthFolder.Exists) {
                await newweb.folders.add(monthFolderUrl);

            }
            // Create request folder if it doesn't exist
            const request = await newweb.getFolderByServerRelativePath(requestFolderUrl).select('Exists').get();
            if (!request.Exists) {
                // await newweb.getFolderByServerRelativePath(requestFolderUrl);
                await newweb.folders.add(requestFolderUrl);

            }

        } catch (error) {
            //(error);
        }

        return { requestFolderUrl, monthFolderUrl };
    };

    public async Upload_EmiratesId() {
        try {
            const result = await this.create_Year_Month_Folders();



            if (EmiratefileArr.length != 0) {
                for (const file of EmiratefileArr) {
                    const ext = file.name.split(/\.(?=[^\.]+$)/);

                    const CurrentTime = moment().format('DMYYYYHMS');
                    const tempfilename = file.name.split(/\.(?=[^\.]+$)/);
                    const filename = `${tempfilename[0]}-${CurrentTime}.${tempfilename[1]}`;

                    const data = await newweb.getFolderByServerRelativeUrl(result.requestFolderUrl)
                        .files.add(filename, file, true);

                    const item = await data.file.getItem();
                    await item.update({
                        RequestId: this.state.requestid,
                        Date: `${moment().format("MMM/DD/YYYY H:mm A")}`,
                        UploadedBy: "Initiated",
                        BelongsTo: "Emirates-ID"
                    });


                }


                await this.Upload_CV(result.requestFolderUrl)
            } else {
                await this.Upload_CV(result.requestFolderUrl)
            }



        } catch (error) {
            //(error);
        }
    }
    public async Upload_CV(requestFolderUrla) {
        try {

            /// await this.CreatedFolder_start_from_Dept()
            const currentDate = new Date();
            const currentYear = moment().format('YYYY');
            const currentMonth = moment().format('MMM');
            const level1 = this.state.selectedLevelOneDropdownOption.trim();
            const level2 = this.state.selectedLevelTwoDropdownOption.trim();
            const level3 = this.state.selectedLevelThreeDropdownOption.trim();


            if (CVfileArr.length != 0) {
                for (const file of CVfileArr) {
                    const ext = file.name.split(/\.(?=[^\.]+$)/);
                    if (!["mp4", "mov", "wmv", "flv", "avi", "avchd", "webm", "mkv"].includes(ext[1])) {
                        const CurrentTime = moment().format('DMYYYYHMS');
                        const tempfilename = file.name.split(/\.(?=[^\.]+$)/);
                        const filename = `${tempfilename[0]}-${CurrentTime}.${tempfilename[1]}`;

                        const data = await newweb.getFolderByServerRelativeUrl(requestFolderUrla)
                            .files.add(filename, file, true);

                        const item = await data.file.getItem();
                        await item.update({
                            RequestId: this.state.requestid,
                            Date: `${moment().format("MMM/DD/YYYY H:mm A")}`,
                            UploadedBy: "Initiated",
                            BelongsTo: "CV"
                        });
                    }
                }

                await this.Upload_Others(requestFolderUrla)
            } else {
                await this.Upload_Others(requestFolderUrla)
            }



        } catch (error) {
            //(error);
        }
    }
    public async Upload_Others(requestFolderUrla) {
        try {

            /// await this.CreatedFolder_start_from_Dept()
            const currentDate = new Date();
            const currentYear = moment().format('YYYY');
            const currentMonth = moment().format('MMM');
            const level1 = this.state.selectedLevelOneDropdownOption.trim();
            const level2 = this.state.selectedLevelTwoDropdownOption.trim();
            const level3 = this.state.selectedLevelThreeDropdownOption.trim();


            if (OthersfileArr.length != 0) {
                for (const file of OthersfileArr) {
                    const ext = file.name.split(/\.(?=[^\.]+$)/);
                    if (!["mp4", "mov", "wmv", "flv", "avi", "avchd", "webm", "mkv"].includes(ext[1])) {
                        const CurrentTime = moment().format('DMYYYYHMS');
                        const tempfilename = file.name.split(/\.(?=[^\.]+$)/);
                        const filename = `${tempfilename[0]}-${CurrentTime}.${tempfilename[1]}`;

                        const data = await newweb.getFolderByServerRelativeUrl(requestFolderUrla)
                            .files.add(filename, file, true);

                        const item = await data.file.getItem();
                        await item.update({
                            RequestId: this.state.requestid,
                            Date: `${moment().format("MMM/DD/YYYY H:mm A")}`,
                            UploadedBy: "Initiated",
                            BelongsTo: "Others"
                        });
                    }
                }

                await this.Upload_jobpic(requestFolderUrla)


            } else {
                await this.Upload_jobpic(requestFolderUrla)
            }



        } catch (error) {
            //(error);
        }
    }



    public async Upload_jobpic(requestFolderUrla) {
        try {

            /// await this.CreatedFolder_start_from_Dept()
            const currentDate = new Date();
            const currentYear = moment().format('YYYY');
            const currentMonth = moment().format('MMM');
            const level1 = this.state.selectedLevelOneDropdownOption.trim();
            const level2 = this.state.selectedLevelTwoDropdownOption.trim();
            const level3 = this.state.selectedLevelThreeDropdownOption.trim();


            if (JobPicturefile.length != 0) {
                for (const file of JobPicturefile) {
                    const ext = file.name.split(/\.(?=[^\.]+$)/);
                    if (!["mp4", "mov", "wmv", "flv", "avi", "avchd", "webm", "mkv"].includes(ext[1])) {
                        const CurrentTime = moment().format('DMYYYYHMS');
                        const tempfilename = file.name.split(/\.(?=[^\.]+$)/);
                        const filename = `${tempfilename[0]}-${CurrentTime}.${tempfilename[1]}`;

                        const data = await newweb.getFolderByServerRelativeUrl(requestFolderUrla)
                            .files.add(filename, file, true);

                        const item = await data.file.getItem();
                        await item.update({
                            RequestId: this.state.requestid,
                            Date: `${moment().format("MMM/DD/YYYY H:mm A")}`,
                            UploadedBy: "Initiated",
                            BelongsTo: "JobSeekerPhoto"
                        });
                    }
                }

                await this.SuccessfullySubmitted()


            } else {
                await this.SuccessfullySubmitted()
            }



        } catch (error) {
            //(error);
        }
    }
    public async Modifed_data() {
        var TrlistItem = Object(this.state.All_Items)
        if (this.state.Outreach_L3_complaint == false) {


            await newweb.lists.getByTitle("Legal Department Requestor Information Transaction Modification").items.add({
                Department: TrlistItem[0].Department == this.state.department1 ? "Not-modified" : "data-modified",
                RequestID: this.state.requestid,
                EntityType: TrlistItem[0].EntityType == this.state.entityname ? "Not-modified" : "data-modified",
                NameOfEntity: TrlistItem[0].NameOfEntity == $("#nameofentity").val() ? "Not-modified" : "data-modified",
                EmployeeName: TrlistItem[0].EmployeeName == $("#emaployeename").val() ? "Not-modified" : "data-modified",
                EmployeeEmail: TrlistItem[0].EmployeeEmail == $("#emaployeeEmail").val() ? "Not-modified" : "data-modified",

                Level1: TrlistItem[0].Level1 == this.state.selectedLevelOneDropdownOption ? "Not-modified" : "data-modified",
                Level2: TrlistItem[0].Level2 == this.state.selectedLevelTwoDropdownOption ? "Not-modified" : "data-modified",
                Level3: TrlistItem[0].Level3 == this.state.selectedLevelThreeDropdownOption ? "Not-modified" : "data-modified",

                Name: "Not-modified",

                RequestStatus: "Not-modified",
                DateofRequest: "Not-modified",
                Requestor: "Not-modified",
                Category: "Not-modified",
                NafisRegistrationStatus: "Not-modified",
                Contact: "Not-modified",
                Email: "Not-modified",
                Qualification: "Not-modified",
                Specialization: "Not-modified",
                Experinece: "Not-modified",
                Emirate: "Not-modified",
                City: "Not-modified",
                JobSeekersstatus: "Not-modified",
                CompanyEntityName: "Not-modified",
                TypeofRequest: "Not-modified",


                Complaint: this.state.Outreach_L3_complaint,
                DeptTypeOutreach: true,
                ComplaintName: "Not-modified",
                ComplaintContact: "Not-modified",
                ComplaintRequestDate: "Not-modified",
                NumberofCells: "Not-modified",
                CallReport: "Not-modified",
                FinalReport: "Not-modified",
                EmiratesFile: "Not-modified",
                CVFile: "Not-modified",
                OthersFile: "Not-modified",
                PictureFile: "Not-modified",
                AttachmentFile: "Not-modified",
                Report: "Not-modified",

            }).then(async () => {
                await this.RemovePermission()
                swal({
                    title: 'Updated Successfully!',
                    icon: "success",
                    buttons: [false],
                    timer: 1500
                }).then(async () => {

                    location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"
                })
            })
        } else {
            await newweb.lists.getByTitle("Legal Department Requestor Information Transaction Modification").items.add({

                Department: TrlistItem[0].Department == this.state.department1 ? "Not-modified" : "data-modified",
                RequestID: this.state.requestid,
                EntityType: TrlistItem[0].EntityType == this.state.entityname ? "Not-modified" : "data-modified",
                NameOfEntity: TrlistItem[0].NameOfEntity == $("#nameofentity").val() ? "Not-modified" : "data-modified",
                EmployeeName: TrlistItem[0].EmployeeName == $("#emaployeename").val() ? "Not-modified" : "data-modified",
                EmployeeEmail: TrlistItem[0].EmployeeEmail == $("#emaployeeEmail").val() ? "Not-modified" : "data-modified",

                Level1: TrlistItem[0].Level1 == this.state.selectedLevelOneDropdownOption ? "Not-modified" : "data-modified",
                Level2: TrlistItem[0].Level2 == this.state.selectedLevelTwoDropdownOption ? "Not-modified" : "data-modified",
                Level3: TrlistItem[0].Level3 == this.state.selectedLevelThreeDropdownOption ? "Not-modified" : "data-modified",
                Name: "Not-modified",
                ComplaintName: "Not-modified",
                ComplaintContact: "Not-modified",
                ComplaintRequestDate: "Not-modified",
                NumberofCells: "Not-modified",
                CallReport: "Not-modified",
                FinalReport: "Not-modified",
                Complaint: this.state.Outreach_L3_complaint,
                DeptTypeOutreach: true,
                RequestStatus: "Not-modified",
                DateofRequest: "Not-modified",
                // Requestor: "Not-modified",
                Requestor: TrlistItem[0].Requestor == this.state.RequestorReferralvalue ? "Not-modified" : "data-modified",

                Category: "Not-modified",
                NafisRegistrationStatus: "Not-modified",
                Contact: "Not-modified",
                Email: "Not-modified",
                Qualification: "Not-modified",
                Specialization: "Not-modified",
                Experinece: "Not-modified",
                Emirate: "Not-modified",
                City: "Not-modified",
                JobSeekersstatus: "Not-modified",
                CompanyEntityName: "Not-modified",
                TypeofRequest: "Not-modified",
                EmiratesFile: "Not-modified",
                CVFile: "Not-modified",
                OthersFile: "Not-modified",
                PictureFile: "Not-modified",
                AttachmentFile: "Not-modified",
                Report: "Not-modified",
            }).then(() => {
                swal({
                    title: 'Updated Successfully!',
                    icon: "success",
                    buttons: [false],
                    timer: 1500
                }).then(() => {
                    location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"
                })
            })
        }
    }
    public async SuccessfullySubmitted() {
        // this.Modifed_data();
        swal({
            title: 'Submitted Successfully!',
            icon: "success",
            buttons: [false],
            timer: 1500
        }).then(() => {
            location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"
        })
    }

    public ShowDashboard() {
        // sessionid = sessionidvalue;

        this.setState({
            IsLegalEtccwfthreeEnglishLoaded: true,
            IsIsLegalEtccViewFormEnglishLoaded: false,
            IsLegalEditpageEnglishLoaded: false
        });
        // location.reload();
    }
    public getattachemnt() {
        // debugger;

        attacharray = [];
        newweb.lists.getByTitle('Legal Department ETCC Attachment')

            // newweb.lists.getByTitle('ETCC Attachment')
            .items
            .select('*')
            .filter(`RequestId eq '${this.props.itemId}'`)
            .expand("File")
            .get()
            .then((files) => {
                if (files.length != 0) {

                    for (var i = 0; i < files.length; i++) {
                        if (files[i].RequestId == this.props.itemId) {
                            attacharray.push(files[i]);
                            totalattachmentlength.push(files[i])
                        }
                    }

                    this.setState({
                        InAttachFile: attacharray,
                        // Attachments:  attacharray

                    })
                    FilesLength = attacharray.length;
                }
            })
        // ////(InAttach);
    }

    public GetStaticlogo() {
        var reacthandler = this;
        $.ajax({
            // url: `https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/_api/web/lists/getbytitle('Logo Master')/items?$select=SiteLogo,ID&$top=1&$orderby=Created desc`,
            url: `https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/_api/web/lists/getbytitle('Legal Department Logo Master')/items?$select=SiteLogo,ID&$top=1&$orderby=Created desc`,

            type: "GET",
            headers: { 'Accept': 'application/json; odata=verbose;' },
            success: function (resultData) {
                //.log(resultData);

                if (resultData.d.results.length != 0) {
                    var RawImageTxt = resultData.d.results[0].SiteLogo
                    if (RawImageTxt != "") {
                        var ImgObj = JSON.parse(RawImageTxt);
                        if (ImgObj.serverRelativeUrl != undefined) {
                            reacthandler.setState({
                                SiteLogo: `${ImgObj.serverRelativeUrl}`
                            });
                        }
                    }

                }


            },
            error: function (jqXHR, textStatus, errorThrown) {
            }
        });

    }

    public GotoDashboard(e) {
        location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"
    }


    public ShowUserDetailBlock() {
        $(".user-profile-details").show()
    }

    public CloseUserDetailsBlock() {
        $(".user-profile-details").hide()
    }



    private entitytypeChangeEvent = (

        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {

            this.setState({
                selectedEntityTypeDropdownOption: option.key.toString(),
                entityname: option.key.toString()
            })


            if (option.key.toString() == "Internal" || option.key.toString() == "داخلي") {

                $("#emaployeename").val(this.state.Name);
                $("#emaployeeEmail").val(this.state.EmailId);
                $("#emaployeename").prop('disabled', true);
                $("#emaployeeEmail").prop('disabled', true);

            } else {

                $("#emaployeename").val("");
                $("#emaployeeEmail").val("");

                $("#emaployeename").prop('disabled', false);
                $("#emaployeeEmail").prop('disabled', false);
            }

        }
    };

    private ondepeDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({
                selecteddepartmentDropdownOption: option.text.toString(),
                selecteddepartmentDropdownOptionValve: option.key.toString()
            });
            this.setState({
                department1: option.key.toString(),

                LevelOneDropdownOptions: [],
                LevelTwoDropdownOptions: [],
                LevelThreeDropdownOptions: [],
            })

            if (option.text == "Partnership and Outreach" || option.text == "الشراكات والتواصل") {
                this.setState({
                    OutreachPartner: true
                })
                this.GetOutreachApprover()
            } else {
                this.setState({
                    OutreachPartner: false
                })
            }
            setTimeout(() => {
                this.fetchLeveloneDropdownValues(option.key, "manaual");
            }, 500);
        }



    };



    public async GetOutreachApprover() {
        var Etccpartnership: any = [];
        var OutreachPartnerUserID = []
        const outreachapprover: any = await newweb.lists.getByTitle("OutreachPartnerUser").items.select("UserName/Title", "UserName/Id", "Name/Title", "Name/Id").orderBy('Created', false).expand("UserName", "Name").getAll();


        if (outreachapprover.length != 0) {

            outreachapprover.forEach(item => {
                item.Name.forEach(element => {
                    OutreachPartnerUserID.push(element.Id)
                });
            })
            for (var i = 0; OutreachPartnerUserID.length; i++) {
                Etccpartnership.push(OutreachPartnerUserID[i].Id)
            }

            this.setState({
                OutreachApprover: Etccpartnership
            })
        }
    }
    private fetchLeveloneDropdownValues = async (selectedOption: any, mod): Promise<void> => {
        ////(selectedOption)
        // Fetch data for the second dropdown based on the selected option of the first dropdown
        // var DuplicateArr: any = [];
        //   .items.filter(`Level1 eq ${selectedOption}`)
        let viewingNumer: string = "";
        let groups = await this.GetGroup();
        for (let j = 0; j < groups.length; j++) {
            // groups[j].Emails
            groups[j].Emails.forEach(element => {

                if (element.Id == this.state.UserId) {
                    viewingNumer = groups[j].Viewingnumber;
                }

            });

        };
        newweb.lists
            // .getByTitle("Request Type Master")
            .getByTitle("Legal Department Request Type Master")
            // .items.select("*")
            .items
            // .filter(`DepartmentId eq '${selectedOption}'`)
            .select("Level1", "Level1En", "*", "Department/Title").
            expand("Department")
            .getAll()
            .then((items: any[]) => {
                ////(items)
                var DuplicateArr: any = [];
                for (var k = 0; k < items.length; k++) {
                    if (items[k].Department != undefined) {
                        if (items[k].Department.Title == selectedOption) {
                            if (DuplicateArr.indexOf(items[k].Level1.trim()) !== -1) {
                            } else {
                                DuplicateArr.push({ Arabic: items[k].Level1.trim(), English: items[k].Level1En.trim() });
                            }
                        }
                    }
                }
                const uniqueValues = [];
                DuplicateArr.forEach(function (employee) {
                    if (uniqueValues.map(emp => emp.English).indexOf(employee.English) === -1) {
                        uniqueValues.push({ Arabic: employee.Arabic, English: employee.English });
                    }
                });

                let levels = viewingNumer.split('\n');

                var levelOneValues: any[] = [];
                uniqueValues.forEach(item => {
                    ////(item.English);
                    var ArabicWord = item.Arabic
                    var EnglishWord = item.English

                    levels.forEach(element => {
                        if (ArabicWord.trim() == element.trim()) {

                            levelOneValues.push({
                                key: EnglishWord,//english word
                                text: EnglishWord, // arabic
                                title: item.EnglishWord // arabic

                            });

                        }
                    })
                });
                const options: IDropdownOption[] = levelOneValues;
                const optionsWithSelect = [...options]
                if (mod == "") {

                    optionsWithSelect.unshift({
                        key: "Select",
                        text: "Select",
                        title: "Select",
                    });
                    this.setState({
                        LevelOneDropdownOptions: optionsWithSelect,

                    });
                } else {
                    optionsWithSelect.unshift({
                        key: "Select",
                        text: "Select",
                        title: "Select",
                    });
                    this.setState({
                        LevelOneDropdownOptions: optionsWithSelect,
                        selectedLevelOneDropdownOption: "Select",
                        selectedLevelOneDropdownvalue: "Select"
                    });
                }


                //  this.setState({ LevelOneDropdownOptions: options });

            });

        // Fetch data for the third dropdown based on the selected option of the first dropdown

    };

    private onLevelOneDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            Category = option.key.toString()


            this.setState({ selectedLevelOneDropdownOption: option.text.toString(), selectedLevelOneDropdownvalue: option.key.toString() });
            this.fetchLevelTwoDropdownValues(Category, this.state.selecteddepartmentDropdownOptionValve.toString(), "manaual");
            this.setState({ requesttypel1: option.text.toString() })

        }
    };

    private fetchLevelTwoDropdownValues = (selectedOption: string, departmentvalve: string, mod): void => {
        // Fetch data for the second dropdown based on the selected option of the first dropdown
        var DuplicateArr: any = [];

        //   .items.filter(`Level1 eq ${selectedOption}`)
        newweb.lists
            // .getByTitle("Request Type Master")
            .getByTitle("Legal Department Request Type Master")


            .items
            .filter(`Level1En eq '${selectedOption}' `)
            .select("Level2", "Level2En", "*", "Department/Title", "Department/ID").expand("Department")

            .getAll()
            .then((items: any[]) => {

                let result = items.filter(x => x.Department.Title == departmentvalve);
                for (var k = 0; k < result.length; k++) {
                    if (DuplicateArr.indexOf(result[k].Level2.trim()) !== -1) {
                        //Value Present
                    } else {
                        // DuplicateArr.push(results[k].Level3.trim());
                        // DuplicateArr.push({ Arabic: items[k].Level2.trim(), English: items[k].Level2En.trim() });
                        DuplicateArr.push({ Arabic: result[k].Level2.trim(), English: result[k].Level2En.trim() });


                    }

                }
                const uniqueValues = [];


                DuplicateArr.forEach(function (employee) {
                    if (uniqueValues.map(emp => emp.English).indexOf(employee.English) === -1) {
                        uniqueValues.push({ Arabic: employee.Arabic, English: employee.English });
                    }
                });


                const options: IDropdownOption[] = uniqueValues.map((item) => ({

                    key: item.English,
                    text: item.English,
                    title: item.English // arabic

                }));
                if (mod == "") {
                    const optionsWithSelect = [...options]
                    optionsWithSelect.unshift({
                        key: "Select",
                        text: "Select",
                        title: "Select",
                    });
                    this.setState({
                        LevelTwoDropdownOptions: optionsWithSelect,
                        // selectedLevelTwoDropdownOption: "Select",
                        //selectedLevelTwoDropdownvalue: "Select"
                    });
                }
                else {
                    const optionsWithSelect = [...options]
                    optionsWithSelect.unshift({
                        key: "Select",
                        text: "Select",
                        title: "Select",
                    });
                    this.setState({
                        LevelTwoDropdownOptions: optionsWithSelect,
                        selectedLevelTwoDropdownOption: "Select",
                        selectedLevelTwoDropdownvalue: "Select"
                    });
                }

                //this.setState({ LevelTwoDropdownOptions: options });
            });

        // Fetch data for the third dropdown based on the selected option of the first dropdown

    };
    private onLevelTwoDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedLevelTwoDropdownOption: option.text.toString(), selectedLevelTwoDropdownvalue: option.key.toString() });
            this.fetchLevelThreeDropdownValues(option.key.toString(), this.state.selecteddepartmentDropdownOptionValve.toString(), "manaual");
            this.setState({ requesttypel2: option.text.toString() })

        }
    };

    private fetchLevelThreeDropdownValues = (selectedOption: string, departmentvalve: string, mod): void => {
        var DuplicateArr: any = [];

        // Fetch data for the second dropdown based on the selected option of the first dropdown
        newweb.lists
            // .getByTitle("Request Type Master")
            .getByTitle("Legal Department Request Type Master")

            .items.filter(`Level2En eq '${selectedOption}' and Level1En eq '${Category}'`)
            .select("Level3", "Level3En", "*", "Department/Title", "Department/ID").expand("Department")

            .getAll()
            .then((items: any[]) => {
                let results = items.filter(x => x.Department.Title == departmentvalve);

                for (var k = 0; k < results.length; k++) {
                    if (DuplicateArr.indexOf(results[k].Level3.trim()) !== -1) {
                        //Value Present
                    } else {
                        // DuplicateArr.push(results[k].Level3.trim());
                        DuplicateArr.push({ Arabic: results[k].Level3.trim(), English: results[k].Level3En.trim() });


                    }

                }
                const uniqueValues = [];


                DuplicateArr.forEach(function (employee) {
                    if (uniqueValues.map(emp => emp.English).indexOf(employee.English) === -1) {
                        uniqueValues.push({ Arabic: employee.Arabic, English: employee.English });
                    }
                });
                const options: IDropdownOption[] = uniqueValues.map((item) => ({
                    key: item.English,
                    text: item.English,
                    title: item.English // arabic

                }));

                if (mod == "") {
                    const optionsWithSelect = [...options];
                    optionsWithSelect.unshift({
                        key: "Select",
                        text: "Select",
                        title: "Select",
                    });

                    this.setState({
                        LevelThreeDropdownOptions: optionsWithSelect,
                        //  selectedLevelThreeDropdownOption: "Select",//optionsWithSelect[0].text,
                        // selectedLevelThreeDropdownvalue: "Select" //optionsWithSelect[0].key.toString()
                    });
                } else {
                    const optionsWithSelect = [...options];
                    optionsWithSelect.unshift({
                        key: "Select",
                        text: "Select",
                        title: "Select",
                    });

                    this.setState({
                        LevelThreeDropdownOptions: optionsWithSelect,
                        selectedLevelThreeDropdownOption: "Select",//optionsWithSelect[0].text,
                        selectedLevelThreeDropdownvalue: "Select" //optionsWithSelect[0].key.toString()
                    });
                }



            });

        // Fetch data for the third dropdown based on the selected option of the first dropdown

    };
    private onLevelThreeDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedLevelThreeDropdownOption: option.text.toString(), selectedLevelThreeDropdownvalue: option.key.toString() });
            this.setState({ requesttypel3: option.text.toString() })
            if (option.text == "Complaint") {
                this.setState({
                    Outreach_L3_complaint: true
                })
            } else {
                this.setState({
                    Outreach_L3_complaint: false
                })
            }
        }
    };

    public async RemoveDocLi(key, url) {

        await this.Add_dynamic_permission_to_delete().then(() => {


            swal({
                title: "Are you sure?",
                text: "You want to delete this file!",
                icon: "warning",
                buttons: ["No", "Yes"],
                dangerMode: true,
            } as any).then(async (willadd) => {
                if (willadd) {

                    newweb.getFileByServerRelativeUrl(url).recycle();
                    attacharray.splice(key, 1);
                    this.setState({
                        InAttachFile: attacharray
                    })
                    attachemetmodified = "Modified"
                    setTimeout(() => {
                        totalattachmentlength.pop()
                        this.getattachemnt();

                    }, 500)

                }
            })
        })

    }
    private onRequestorReferralDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedRequestorReferralDropdownOption: option.key.toString() });
            // this.fetchLevelTwoDropdownValues(option.key.toString());
            this.setState({ RequestorReferralvalue: option.key.toString() })

        }
        if (option.text == "Others"||option.text == "أخرى") {
            this.setState({
                IsRequestorReferralOthers: true
            })
        } else {
            this.setState({
                IsRequestorReferralOthers: false
            })
        }
    };
    @autobind
    private async _LoadedArabicRequest(e, id) {

        if (!this.state.IsEditpageLoaded)
            this.setState({ LegalEditpageEnglishId: id });

        this.setState({ IsEditpageLoaded: true });
        // this.setState({ IsNafisEtccWf5ArabicFormLoaded: false });
        // this.setState({ IsEtccNewFormLoaded: false });
        this.setState({ IsLegalEditpageEnglishLoaded: false });
        return;
    }
    public Show_Full_comment(itemid, reqid, comment) {





        var length_comment = comment.length;



        //(length_comment);

        var g = "Lorem ipsum helps them imagine what the lived-in test";

        //(g.length);



        if (length_comment > 50) {

            $(`#show-comment-section-${itemid + "-" + reqid}`).show();

        } else {

            $(`#show-comment-section-${itemid + "-" + reqid}`).hide();

        }

    }



    public hide_comment_section(itemid, reqid) {

        $(`#show-comment-section-${itemid + "-" + reqid}`).hide();

    }



    public clearselectedfile_outreach(key, mod) {
        var Hander = this
        swal({
            title: "Are you sure?",
            text: "You want to delete this file!",
            icon: "warning",
            buttons: ["No", "Yes"],
            dangerMode: true,
        } as any).then((willadd) => {
            if (willadd) {
                if (mod == "Emirates-ID") {
                    EmiratefileArr.splice(key, 1);
                    Hander.setState({
                        AttachmentsEmirates: EmiratefileArr
                    })
                    $(".em_hide").show()
                } else if (mod == "CV") {
                    CVfileArr.splice(key, 1);
                    Hander.setState({
                        AttachmentsCV: CVfileArr
                    })
                    $(".cv_hide").show()

                } else if (mod == "Others") {
                    OthersfileArr.splice(key, 1);
                    Hander.setState({
                        AttachmentsOthers: OthersfileArr
                    })

                }



            }
        })


    }


    public showFileName_outreachdept(event, mod) {
        $(".delete_icon").addClass("active");
        if (mod == "Emirates-ID") {
            var input: any = document.getElementById("emirates-upload");
            var fileCount = input.files.length;
            let myfile = (document.querySelector("#emirates-upload") as HTMLInputElement).files.length;
            for (var j = 0; j < myfile; j++) {
                let fileVal = (document.querySelector("#emirates-upload") as HTMLInputElement).files[j];
                // var Tag="Office Request Letter".files[j];
                EmiratefileArr.push(fileVal);
                this.setState({
                    AttachmentsEmirates: EmiratefileArr
                })

            }


            (document.querySelector("#emirates-upload") as HTMLInputElement).value = '';
            $(".em_hide").hide()
        } else if (mod == "CV") {
            var input: any = document.getElementById("cv-upload");
            var fileCount = input.files.length;
            let myfile = (document.querySelector("#cv-upload") as HTMLInputElement).files.length;
            for (var j = 0; j < myfile; j++) {
                let fileVal = (document.querySelector("#cv-upload") as HTMLInputElement).files[j];
                // var Tag="Office Request Letter".files[j];
                CVfileArr.push(fileVal);
                this.setState({
                    AttachmentsCV: CVfileArr
                })
            }


            (document.querySelector("#cv-upload") as HTMLInputElement).value = '';

            $(".cv_hide").hide()
        } else if (mod == "Others") {
            var input: any = document.getElementById("others-upload");
            var fileCount = input.files.length;
            let myfile = (document.querySelector("#others-upload") as HTMLInputElement).files.length;
            for (var j = 0; j < myfile; j++) {
                let fileVal = (document.querySelector("#others-upload") as HTMLInputElement).files[j];
                // var Tag="Office Request Letter".files[j];
                OthersfileArr.push(fileVal);
                this.setState({
                    AttachmentsOthers: OthersfileArr
                })
            }


            (document.querySelector("#others-upload") as HTMLInputElement).value = '';
        }


    }

    public add_newsreports() {

        var table = document.getElementById("add_new_reports");
        var rows: number = table.getElementsByTagName("tr").length
        var status = true;
        var date = $("#add_new_reports tr:last").find("input").val();
        var updates = $("#add_new_reports tr:last").find("textarea").val();

        if (rows < 20) {
            if (date != "" && updates != "") {
                $('#add_new_reports').append(`
            <tr> 
                <td> <input type="datetime-local" class="form-control reports_dates"></td>
                <td> <textarea class="form-control reports_comments"></textarea></td>
               
                 <td><input style="display:none"  type="number" class="form-control ordernumber"><img class="delete-reports-rows" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/close_img.svg"></d>
                 </tr>
         `);


                setTimeout(() => {
                    $('#add_new_reports input.ordernumber').each(function (index) {
                        $(this).val(index + 1);
                    });
                }, 300);
            } else {
                swal({
                    title: "Please fill the data in the reports table",
                    icon: "warning",
                    showConfirmButton: false,
                    timer: 2000,
                } as any);
            }
        } else {
            swal({
                title: "Maximum 20 rows are allowed to add in a request",
                icon: "warning",
                showConfirmButton: false,
                timer: 2000,
            } as any);
        }
    }


    public showFileNamepicture(event) {


        var input: any = document.getElementById("file-upload-picture");
        var fileCount = input.files.length;
        let myfile = (document.querySelector("#file-upload-picture") as HTMLInputElement).files.length;
        for (var j = 0; j < myfile; j++) {
            let fileVal = (document.querySelector("#file-upload-picture") as HTMLInputElement).files[j];
            // var Tag="Office Request Letter".files[j];

            Picturefile.push(fileVal);
        }
        this.setState({
            Attachmentspic: Picturefile,
        });


        (document.querySelector("#file-upload-picture") as HTMLInputElement).value = '';
        $(".image-upload-photos").hide()
    }


    public jobshowFileNamepicture(event) {


        var input: any = document.getElementById("jobseeker-picture");
        var fileCount = input.files.length;
        let myfile = (document.querySelector("#jobseeker-picture") as HTMLInputElement).files.length;
        for (var j = 0; j < myfile; j++) {
            let fileVal = (document.querySelector("#jobseeker-picture") as HTMLInputElement).files[j];
            // var Tag="Office Request Letter".files[j];

            JobPicturefile.push(fileVal);
        }
        this.setState({
            JobAttachmentspic: JobPicturefile,
        });


        (document.querySelector("#jobseeker-picture") as HTMLInputElement).value = '';
        $(".jobseeker-upload-photos").hide()
    }


    public validate_call_reports_table() {

        let inputs = document.querySelectorAll('#callreports_tables input[type="datetime-local"]');
        let textareas = document.querySelectorAll('#callreports_tables textarea');

        let isValid = true;
        var table = document.getElementById("add_call_reports");
        var rows: number = table.getElementsByTagName("tr").length
        if (rows == 0) {
            isValid = false;
        }
        // Check input fields
        inputs.forEach(input => {
            if ((input as HTMLInputElement).value.trim() == '') {
                isValid = false;
            }
        });

        // Check textareas
        textareas.forEach(textarea => {
            if ((textarea as HTMLTextAreaElement).value.trim() == '') {
                isValid = false;
            }
        });

        if (!isValid) {
            document.getElementById('error-reports-table').style.display = 'block';
        } else {
            document.getElementById('error-reports-table').style.display = 'none';
        }


        return isValid

    }

    public add_call_reports() {
        var table = document.getElementById("add_call_reports");
        var rows: number = table.getElementsByTagName("tr").length

        var status = true;
        var date = $("#add_call_reports tr:last").find("input").val();
        var updates = $("#add_call_reports tr:last").find("textarea").val();
        if (rows < 20) {
            if (date != "" && updates != "") {
                $('#add_call_reports').append(`
                <tr> 
                    <td> <input type="datetime-local" class="form-control callreports_dates"></td>
                    <td> <textarea class="form-control callreports_comments"></textarea></td>
                     <td><input style="display:none"  type="number" class="form-control ordernumber"><img class="delete-call-reports-rows" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/close_img.svg"></d>
                    </tr>
             `);

                setTimeout(() => {
                    $('#add_call_reports input.ordernumber').each(function (index) {
                        $(this).val(index + 1);
                    });
                }, 300);
            } else {
                swal({
                    title: "Please fill the data in the reports table",
                    icon: "warning",
                    showConfirmButton: false,
                    timer: 2000,
                } as any);
            }
        } else {
            swal({
                title: "Maximum 20 rows are allowed to add in a request",
                icon: "warning",
                showConfirmButton: false,
                timer: 2000,
            } as any);
        }






    }
    public render(): React.ReactElement<IEtccwfthreeProps> {
        var reacthandler = this;
        var handler = this;


        const JobAttachmentspic: JSX.Element[] = this.state.JobAttachmentspic.map(function (item, key) {

            var FileName = item.name;
            var Len = FileName.length;
            var Dot = FileName.lastIndexOf(".");
            var res = FileName.substring(Dot + 1, Len);
            var ext = res.toLowerCase();

            return (


                <li >
                    <span id='jobfilenametobedeleted-photo'> {item.name}  </span>
                    <img src={`${reacthandler.props.siteurl}/SiteAssets/IMAGES/img/close_img.svg`} onClick={() => reacthandler.clearselectedfile(key, "JOBPHOTO")} /></li>)

        });
        const Attachments: JSX.Element[] = this.state.InAttachFile.map(function (item, key) {

            // var count = 0;

            // var str = $.trim(item.Tag);
            // if (str == "Attachment") {
            //     count = 1;

            //     $("#attach_official").show();
            // }
            // if (count == 1) {
            //     if (str == "Attachment") {

            return (

                // <li className="clearfix">
                //    <img src={`${handler.props.siteurl}/SiteAssets/IMAGES/img/close_img.svg`}onClick={() => reacthandler.clearselectedfile(key)} />
                //     <div className="document_details edit-doc-name">
                //         <a href={item.File.ServerRelativeUrl} className="word_img">  <p className="doc_name">{item.File.Name} </p></a>

                //     </div>
                // </li>
                <>
                    <li>
                        <a href={`${item.File.ServerRelativeUrl}`} data-interception="off" target='_blank'>
                            <span id='filenametobedeleted'> {item.File.Name}  </span></a>
                        <img className="delete_img" src={`${reacthandler.props.siteurl}/SiteAssets/IMAGES/img/close_img.svg`} onClick={() => reacthandler.RemoveDocLi(key, item.File.ServerRelativeUrl)} />
                    </li>
                </>

            );





        });



        const showfileitems: JSX.Element[] = this.state.Attachments.map(function (item, key) {

            var FileName = item.name;
            var Len = FileName.length;
            var Dot = FileName.lastIndexOf(".");
            var res = FileName.substring(Dot + 1, Len);
            var ext = res.toLowerCase();

            return (
                <li >
                    <span id='filenametobedeleted'> {item.name}  </span>
                    <img src={`${reacthandler.props.siteurl}/SiteAssets/IMAGES/img/close_img.svg`} onClick={() => reacthandler.clearselectedfile(key, "")} /></li>)
            // <a href="#">
            //     <span id='filenametobedeleted'> {item.name}  </span>
            //     <img src={`${reacthandler.props.siteurl}/SiteAssets/IMAGES/img/close_img.svg`} onClick={() => reacthandler.clearselectedfile(key)} />          </a>)

        });


        const showfileothers: JSX.Element[] = this.state.AttachmentsOthers.map(function (item, key) {

            var FileName = item.name;
            var Len = FileName.length;
            var Dot = FileName.lastIndexOf(".");
            var res = FileName.substring(Dot + 1, Len);
            var ext = res.toLowerCase();

            return (


                <li >
                    <span id='filenametobedeleted'> {item.name}  </span>
                    <img src={`${reacthandler.props.siteurl}/SiteAssets/IMAGES/img/close_img.svg`} onClick={() => reacthandler.clearselectedfile_outreach(key, "Others")} /></li>)

        });
        const showfileEmirates: JSX.Element[] = this.state.AttachmentsEmirates.map(function (item, key) {

            var FileName = item.name;
            var Len = FileName.length;
            var Dot = FileName.lastIndexOf(".");
            var res = FileName.substring(Dot + 1, Len);
            var ext = res.toLowerCase();

            return (


                <li >
                    <span id='filenametobedeleted'> {item.name}  </span>
                    <img src={`${reacthandler.props.siteurl}/SiteAssets/IMAGES/img/close_img.svg`} onClick={() => reacthandler.clearselectedfile_outreach(key, "Emirates-ID")} /></li>)

        });

        const showfileCV: JSX.Element[] = this.state.AttachmentsCV.map(function (item, key) {

            var FileName = item.name;
            var Len = FileName.length;
            var Dot = FileName.lastIndexOf(".");
            var res = FileName.substring(Dot + 1, Len);
            var ext = res.toLowerCase();

            return (


                <li >
                    <span id='filenametobedeleted'> {item.name}  </span>
                    <img src={`${reacthandler.props.siteurl}/SiteAssets/IMAGES/img/close_img.svg`} onClick={() => reacthandler.clearselectedfile_outreach(key, "CV")} /></li>)

        });
        const showfileitemspicture: JSX.Element[] = this.state.Attachmentspic.map(function (item, key) {

            var FileName = item.name;
            var Len = FileName.length;
            var Dot = FileName.lastIndexOf(".");
            var res = FileName.substring(Dot + 1, Len);
            var ext = res.toLowerCase();

            return (


                <li >
                    <span id='filenametobedeleted-photo'> {item.name}  </span>
                    <img src={`${reacthandler.props.siteurl}/SiteAssets/IMAGES/img/close_img.svg`} onClick={() => reacthandler.clearselectedfile(key, "PHOTO")} /></li>)

        });






        return (
            // <body className="arabic" >LegalEditpageEnglishId
            <div>

                {this.state.IsLegalEditpageEnglishLoaded && this.state.IsLegalEditpageEnglishLoaded == true && this.state.IsEditpageLoaded == false &&
                    <>
                        <div className='date-edit-eng-content' id="editenglish">
                            <header>
                                <div className="container clearfix" >

                                    <div className="logo">
                                        {/* <a href="#">  <img src={img + "/logo.svg"} alt="image" /> </a> */}

                                        <a href="#" > <img src={this.state.SiteLogo} alt="image" /> </a>
                                    </div>
                                    <div className="notification-part">
                                        <ul onClick={() => this.ShowUserDetailBlock()} onMouseLeave={() => this.CloseUserDetailsBlock()}>
                                            <li> <span> {this.state.Name} </span> </li>
                                            <li> <a href="#"> <img className="user_img" src={this.state.CurrentUserProfilePic} alt="image" /> </a> </li>

                                            <div style={{ display: "none" }} className="user-profile-details">
                                                <h3>  {this.state.Name} </h3>
                                                <p> {this.state.CurrentUserDesignation} </p>
                                                <div className="logou-bck">
                                                    <a href="https://login.windows.net/common/oauth2/logout"><i className="fa fa-sign-out" aria-hidden="true"></i>Logout</a>
                                                </div>
                                            </div>


                                        </ul>
                                    </div>
                                </div>
                            </header>

                            <section>
                                <div className="container">
                                    <div className="dashboard-wrap-create view_form_etcc">
                                        <div className="create-heading-block clearfix">
                                            {/* <a onClick={(e) => this.GotoDashboard(e)} href="#"> <img className="return-to-dashboard" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/next.svg" /> */}
                                            <a onClick={(e) => this.GotoDashboard(e)} href="#"> <img className="return-to-dashboard" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/next.svg" />

                                                <span> Request Form</span>

                                            </a>
                                            <div className='language'> <a href="#" onClick={() => this._LoadedArabicRequest(event, this.state.requestid)} > Change To Arabic</a></div>
                                            <ul>
                                                <li className="number"> {this.state.requestid} </li>
                                                {/* <li className="status pending"> {this.state.WFStatus}</li> */}
                                                <li className={`status  ${this.state.Status == "قيد الانتظار" ? "pending" : this.state.Status == "Pending" ? "pending" : this.state.Status == "مرفوض" ? "rejected" : this.state.Status == "Rejected" ? "rejected" : "completed"} `}>{this.state.Status == "قيد الانتظار" ? "Pending" : this.state.Status}</li>

                                            </ul>
                                        </div>
                                        <div className="create_banner">
                                            <div className="coor_details clearfix">
                                                <h2> Requestor Details </h2>
                                                <ul className="clearfix">
                                                    <li> <span> Name: </span> {this.state.Name} </li>
                                                    <li> <span> Position: </span>{this.state.Currentposition} </li>
                                                </ul>
                                            </div>
                                            <div className="create_details">
                                                <h2> Details of Employee </h2>
                                                <div className="row">
                                                    <div className="col-md-3">

                                                        <Dropdown label="Entity Type" required id='entitytype'
                                                            className="entity-type"
                                                            options={this.state.EntityMaster}
                                                            onChange={this.entitytypeChangeEvent}
                                                            selectedKey={this.state.entityname}
                                                            onChangeCapture={() => this.removepayslip_errmsg2()}
                                                            disabled={this.state.Disablevalues} />
                                                        <p id="error-entity-type" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                    </div>
                                                    <div className="col-md-3">
                                                        <label> Name of Entity/Department<i className='required'>*</i></label>
                                                        <input id='nameofentity' type="text" className="form-control name-of-entity" placeholder="Enter Name of Entity/Department" defaultValue={this.state.nameofentity} />
                                                        <p id="error-entity-of-name" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                    </div>
                                                    <div className="col-md-3">
                                                        <label> Employee Name<i className='required'>*</i> </label>
                                                        <input id='emaployeename' type="text" className="form-control employee-position" placeholder="Enter Employee Name" defaultValue={this.state.employeename} />
                                                        <p id="error-employee-name" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                    </div>
                                                    <div className="col-md-3">
                                                        <label> Employee Email<i className='required'>*</i> </label>
                                                        <input id='emaployeeEmail' type="text" className="form-control employee-email" placeholder="Enter Employee Email" defaultValue={this.state.employeeemail} />
                                                        <p id="error-employee-email" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                    </div>

                                                </div>

                                            </div>
                                            <div className="create_details">
                                                <h2>Request Details </h2>
                                                <div className="row level dropdown">
                                                    <div className="col-md-3">


                                                        <Dropdown className="depatment" id='req-5'
                                                            selectedKey={this.state.department1}

                                                            label="Department" required
                                                            options={this.state.department}
                                                            onChange={this.ondepeDropdownChange}
                                                            // onClickCapture={() => this.removepayslip_errmsg3()}


                                                            disabled={this.state.Disablevalues} />
                                                        <p id="error-department" className='error-validation' style={{ color: "red", display: "none" }}>هذا الحقل مطلوب</p>


                                                    </div>


                                                    {this.state.Level1Modified == true ?

                                                        <div className="col-md-3 edit_data_modified" id="modified1">


                                                            <Dropdown className="request-type1" id='req-1'

                                                                selectedKey={this.state.selectedLevelOneDropdownvalue}
                                                                label="Level 1" required
                                                                options={this.state.LevelOneDropdownOptions}
                                                                onChange={this.onLevelOneDropdownChange}
                                                                title={this.state.selectedLevelOneDropdownvalue}

                                                                // onChangeCapture={() => this.removepayslip_errmsg3()}
                                                                //   {this.state.level1 ==true&&  <p></p>}

                                                                disabled={this.state.Disablevalues} />

                                                            <span className="DM_span">

                                                                <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/modified.svg" alt="error" className="modified_img" />
                                                                <span className="modified_tt"> Modified </span>
                                                            </span>


                                                            <p id="error-level1" className='error-validation' style={{ color: "red", display: "none" }}>هذا الحقل مطلوب</p>

                                                        </div> :
                                                        <div className="col-md-3" id="modified1">


                                                            <Dropdown className="request-type1" id='req-1'

                                                                selectedKey={this.state.selectedLevelOneDropdownvalue}
                                                                label="Level 1" required
                                                                options={this.state.LevelOneDropdownOptions}
                                                                onChange={this.onLevelOneDropdownChange}
                                                                title={this.state.selectedLevelOneDropdownvalue}

                                                                // onChangeCapture={() => this.removepayslip_errmsg3()}
                                                                //   {this.state.level1 ==true&&  <p></p>}

                                                                disabled={this.state.Disablevalues} />
                                                        </div>}
                                                    {this.state.Level2Modified == true ?

                                                        <div className="col-md-3 edit_data_modified" id="modified2">

                                                            <Dropdown className="request-type2" id='req-2'
                                                                selectedKey={this.state.selectedLevelTwoDropdownvalue}
                                                                label="Level 2" required
                                                                options={this.state.LevelTwoDropdownOptions}
                                                                onChange={this.onLevelTwoDropdownChange}
                                                                title={this.state.selectedLevelTwoDropdownvalue}


                                                                disabled={this.state.Disablevalues} />

                                                            <span className="DM_span">

                                                                <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/modified.svg" alt="error" className="modified_img" />
                                                                <span className="modified_tt"> Modified </span>
                                                            </span>

                                                            <p id="error-level2" className='error-validation' style={{ color: "red", display: "none" }}>هذا الحقل مطلوب</p>

                                                        </div> :
                                                        <div className="col-md-3" id="modified2">

                                                            <Dropdown className="request-type2" id='req-2'
                                                                selectedKey={this.state.selectedLevelTwoDropdownvalue}
                                                                label="Level 2" required
                                                                options={this.state.LevelTwoDropdownOptions}
                                                                onChange={this.onLevelTwoDropdownChange}
                                                                title={this.state.selectedLevelTwoDropdownvalue}


                                                                disabled={this.state.Disablevalues} />
                                                        </div>}

                                                    {this.state.Level3Modified == true ?

                                                        <div className="col-md-3 edit_data_modified" id="modified3">

                                                            <Dropdown className="request-type3" id='req-3'
                                                                selectedKey={this.state.selectedLevelThreeDropdownvalue}
                                                                label="Level 3" required
                                                                options={this.state.LevelThreeDropdownOptions}
                                                                onChange={this.onLevelThreeDropdownChange}
                                                                title={this.state.selectedLevelThreeDropdownvalue}

                                                                disabled={this.state.Disablevalues} />

                                                            <span className="DM_span">

                                                                <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/modified.svg" alt="error" className="modified_img" />
                                                                <span className="modified_tt"> Modified </span>
                                                            </span>

                                                            <p id="error-level3" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                        </div> :
                                                        <div className="col-md-3 " id="modified3">

                                                            <Dropdown className="request-type3" id='req-3'
                                                                selectedKey={this.state.selectedLevelThreeDropdownvalue}
                                                                label="Level 3" required
                                                                options={this.state.LevelThreeDropdownOptions}
                                                                onChange={this.onLevelThreeDropdownChange}
                                                                title={this.state.selectedLevelThreeDropdownvalue}

                                                                disabled={this.state.Disablevalues} /></div>}




                                                </div>

                                                {this.state.OutreachPartner == false &&

                                                    <div className="row document attachment_block">
                                                        <div className="col-md-12">
                                                            <label> Attachments <i className='required'>*</i></label>
                                                            <div className="image-upload">
                                                                <label htmlFor="fileupload" className="img-uploads">
                                                                    <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                                    Upload
                                                                </label>
                                                                <input accept=".pdf,.pptx,.xlsx,.docx,.png,.jpeg,.jpg" id="fileupload" onChange={() => this.showFileName()} multiple className="uploadFile" name="file-upload" type="file" />

                                                            </div>

                                                            <ul className='imgupload_files edit_uploadblock'>
                                                                {showfileitems}
                                                                {Attachments}
                                                            </ul>
                                                        </div>
                                                        <p id="atta-doc" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>



                                                    </div>
                                                }



                                                <>
                                                    {(this.state.OutreachPartner == true && this.state.Outreach_L3_complaint == false) &&
                                                        <>
                                                            <h2> Request </h2>
                                                            <div className='row requester_block'>


                                                                <div className='col-md-3'>
                                                                    <label>Request Status <i className='required'>*</i></label>
                                                                    <select className='form-control request_status'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.reqstatus && this.state.reqstatus.map((item, key) => {
                                                                            return (
                                                                                <option value={item.EnglishRequestStatus}>{item.EnglishRequestStatus}</option>
                                                                            )
                                                                        })}

                                                                    </select>
                                                                    <p id="error-request_status" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Date of Request <i className='required'>*</i></label>
                                                                    <input type='date' className='form-control date-of-request'></input>
                                                                    <p id="error-date-of-request" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                {/* <div className='col-md-3'>
                                                                    <label> Requestor/Referral <i className='required'>*</i></label>
                                                                    <input placeholder='Enter Requestor/Referral' type='text' className='form-control referral-requestor'></input>
                                                                    <p id="error-referral-requestor" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div> */}
                                                                <div className="col-md-3">

                                                                    <Dropdown label="Requestor/Referral" required id='RequestorReferral' className="entity-type" options={this.state.RequestorReferral} selectedKey={this.state.RequestorReferralvalue} onChange={this.onRequestorReferralDropdownChange} />
                                                                    <p id="error-RequestorReferral" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                {this.state.IsRequestorReferralOthers==true&&
                                                                <div className='col-md-3'>
                                                                    <label> Requestor/ Referral Others <i className='required'>*</i></label>
                                                                    <input placeholder='Enter Name' type='text' defaultValue={this.state.OldRequestorReferralOther} className='form-control ReferralOthers' />
                                                                    <p id="error-ReferralOthers" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>}
                                                                <div className='col-md-3'>
                                                                    <label>Priority <i className='required'>*</i></label>
                                                                    <select className='form-control category'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.category && this.state.category.map((item, key) => {
                                                                            return (
                                                                                <option value={item.EnglishCategory}>{item.EnglishCategory}</option>
                                                                            )
                                                                        })}
                                                                    </select>
                                                                    <p id="error-category" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Nafis Registration Status </label>
                                                                    <select className='form-control nafis_reg_status'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.nafis && this.state.nafis.map((item, key) => {
                                                                            return (
                                                                                <option value={item.NafisRegEnglish}>{item.NafisRegEnglish}</option>
                                                                            )
                                                                        })}
                                                                    </select>
                                                                    <p id="error-nafis_reg_status" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>
                                                            {/* <div className='row'>
                                                                <div className='col-md-3'>
                                                                    <label>Nafis Registration Status </label>
                                                                    <select className='form-control nafis_reg_status'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.nafis && this.state.nafis.map((item, key) => {
                                                                            return (
                                                                                <option value={item.NafisRegEnglish}>{item.NafisRegEnglish}</option>
                                                                            )
                                                                        })}
                                                                    </select>
                                                                    <p id="error-nafis_reg_status" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                {this.state.IsRequestorReferralOthers==true&&
                                                                <div className='col-md-3'>
                                                                    <label> Requestor/ Referral Others <i className='required'>*</i></label>
                                                                    <input placeholder='Enter Name' type='text' defaultValue={this.state.OldRequestorReferralOther} className='form-control ReferralOthers' />
                                                                    <p id="error-ReferralOthers" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>}
                                                            </div> */}


                                                            <h2> Job Seeker Details
                                                            </h2>
                                                            <div className='row'>
                                                                <div className='col-md-3'>
                                                                    <label>Name <i className='required'>*</i></label>
                                                                    <input placeholder='Enter Name' type='text' className='form-control job_seeker_name' />
                                                                    <p id="error-job_seeker_name" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>Contact Number</label>
                                                                    <input type='number' placeholder='Enter Contact Number' className='form-control job_seeker_contact' />
                                                                    <p id="error-job_seeker_contact" className='error-validation' style={{ color: "red", display: "none" }}>Please add corect contact number</p>
                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>Emirates ID Number </label>
                                                                    <input type='text' placeholder='Enter Emirates ID Number' className='form-control job_seeker_emirates_id_no' />
                                                                    <p id="error-job_seeker_emirates_id_no" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                    <p id="error-emirates-id-format" className='error-validation' style={{ color: "red", display: "none" }}>Please add correct Emirates ID</p>

                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>Age </label>
                                                                    {/* <input type='text' placeholder='Enter Qualification' className='form-control job_seeker_qualification' /> */}
                                                                    <select className='form-control job_seeker_age'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.Age && this.state.Age.map((item, key) => {
                                                                            return (
                                                                                <option value={item.AgeEnglish}>{item.AgeEnglish}</option>
                                                                            )
                                                                        })}
                                                                    </select>
                                                                    <p id="error-job_seeker_age" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>


                                                            </div>

                                                            <div className='row'>


                                                                <div className='col-md-3'>
                                                                    <label>Email Address</label>
                                                                    <input type='text' placeholder='Enter Email Address' className='form-control job_seeker_email' />
                                                                    <p className='error-validation' id="error-format-job_seeker_email" style={{ display: "none", color: "red" }}>Please add correct email Id</p>
                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>Education</label>
                                                                    {/* <input type='text' placeholder='Enter Qualification' className='form-control job_seeker_qualification' /> */}
                                                                    <select className='form-control job_seeker_qualification'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.QualificationData && this.state.QualificationData.map((item, key) => {
                                                                            return (
                                                                                <option value={item.QualificationEnglish}>{item.QualificationEnglish}</option>
                                                                            )
                                                                        })}
                                                                    </select>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Specialization</label>
                                                                    <input type='text' placeholder='Enter Specialization' className='form-control job_seeker_specialization' />

                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>Experience</label>

                                                                    <select className='form-control job_seeker_exp'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.Exp && this.state.Exp.map((item, key) => {
                                                                            return (
                                                                                <option value={item.ExpEnglish}>{item.ExpEnglish}</option>
                                                                            )
                                                                        })}
                                                                    </select>

                                                                </div>



                                                            </div>
                                                            <div className='row'>
                                                                <div className='col-md-3'>
                                                                    <label>Emirate</label>
                                                                    <select className='form-control job_seeker_emirate'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.Emirates && this.state.Emirates.map((item, key) => {
                                                                            return (
                                                                                <option value={item.EmiratesEnglish}>{item.EmiratesEnglish}</option>
                                                                            )
                                                                        })}
                                                                    </select>

                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>City</label>
                                                                    <input type='text' placeholder='Enter City' className='form-control job_seeker_city' />

                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>Job Seekers Status
                                                                    </label>
                                                                    {/* <input type='text' placeholder='Enter Job Seekers Status' className='form-control job_seeker_status' /> */}
                                                                    <select className='form-control job_seeker_status'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.Jobseekerstatus && this.state.Jobseekerstatus.map((item, key) => {
                                                                            return (
                                                                                <option value={item.JobSeekerEnglish}>{item.JobSeekerEnglish}</option>
                                                                            )
                                                                        })}
                                                                    </select>
                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>Company/Entity Name
                                                                    </label>
                                                                    <input type='text' placeholder='Enter Company/Entity Name' className='form-control job_seeker_entity_name' />

                                                                </div>




                                                            </div>
                                                            <div className='row'>
                                                                <div className='col-md-3'>
                                                                    <label>Type of Request
                                                                    </label>
                                                                    {/* <input type='text' placeholder='Enter Type of Request' className='form-control job_seeker_type_of_req' /> */}
                                                                    <select className='form-control job_seeker_type_of_req'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.Typesofreq && this.state.Typesofreq.map((item, key) => {
                                                                            return (
                                                                                <option value={item.TypeofRequestEnglish}>{item.TypeofRequestEnglish}</option>
                                                                            )
                                                                        })}
                                                                    </select>
                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>The duration of the file until it is closed</label>
                                                                    <input type='text' disabled value="0" placeholder='Enter duration' className='form-control job_seeker_durations' />

                                                                </div>


                                                                <div className='col-md-3'>

                                                                    <div className=" document attachment_block">
                                                                        <div>
                                                                            <label>Picture</label>
                                                                            <div className="image-upload jobseeker-upload-photos">
                                                                                <label htmlFor="jobseeker-picture" className="img-uploads">
                                                                                    <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                                                    Upload
                                                                                </label>
                                                                                <input accept=".png,.jpeg,.jpg" id="jobseeker-picture" onChange={(event) => this.jobshowFileNamepicture(event)} className="uploadFile" name="file-upload-picture" type="file" />

                                                                            </div>



                                                                            <ul className='imgupload_files photos'>
                                                                                {JobAttachmentspic}
                                                                            </ul>
                                                                        </div>
                                                                        <p id="jobseeker-picture" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                                    </div>

                                                                </div>
                                                            </div>
                                                            <div className='reports_table'>
                                                                <h2> Reports</h2>
                                                                <table id='reports_tables' className='table table_bordered'>
                                                                    <thead>
                                                                        <tr>
                                                                            <th className='datetime_th'>Date & Time <i className='required'>*</i></th>
                                                                            <th className='update_th'>Updates <i className='required'>*</i></th>
                                                                            <th className='action_th'>Action </th>
                                                                        </tr>
                                                                    </thead>
                                                                    <tbody id="add_new_reports">
                                                                        <tr>
                                                                            <td><input type='datetime-local' className='form-control reports_dates'></input></td>
                                                                            <td><textarea className='form-control reports_comments'></textarea></td>
                                                                            <td><input style={{ display: "none" }} type="number" className="form-control ordernumber" /></td>
                                                                        </tr>
                                                                    </tbody>

                                                                </table>
                                                                <p id='error-reports-table' style={{ display: "none", color: "red" }} className='error-validation'>This row is mandatory</p>
                                                                <div className='add_btn'>
                                                                    <button onClick={() => this.add_newsreports()}>Add new reports</button>
                                                                </div>



                                                            </div>
                                                            <div>
                                                                <h2>Documents Uploads</h2>

                                                                <div className='row'>
                                                                    <div className="document attachment_block col-md-3">

                                                                        <label>Emirates ID </label>
                                                                        <div className="image-upload em_hide">
                                                                            <label htmlFor="emirates-upload" className="img-uploads">
                                                                                <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                                                Upload
                                                                            </label>
                                                                            <input accept=".pdf" id="emirates-upload" onChange={(event) => this.showFileName_outreachdept(event, "Emirates-ID")} className="uploadFile" name="file-upload" type="file" />

                                                                        </div>



                                                                        <ul className='imgupload_files'>
                                                                            {showfileEmirates}
                                                                        </ul>

                                                                        <p id="error-emirates-upload" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                                    </div>


                                                                    <div className="document attachment_block col-md-3">

                                                                        <label>CV</label>
                                                                        <div className="image-upload cv_hide">
                                                                            <label htmlFor="cv-upload" className="img-uploads">
                                                                                <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                                                Upload
                                                                            </label>
                                                                            <input accept=".pdf" id="cv-upload" onChange={(event) => this.showFileName_outreachdept(event, "CV")} className="uploadFile" name="file-upload" type="file" />

                                                                        </div>



                                                                        <ul className='imgupload_files'>
                                                                            {showfileCV}
                                                                        </ul>

                                                                        <p id="error-cv-upload" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                                    </div>



                                                                    <div className="document attachment_block col-md-3">

                                                                        <label>Others </label>
                                                                        <div className="image-upload">
                                                                            <label htmlFor="others-upload" className="img-uploads">
                                                                                <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                                                Upload
                                                                            </label>
                                                                            <input accept=".pdf" id="others-upload" onChange={(event) => this.showFileName_outreachdept(event, "Others")} multiple className="uploadFile" name="file-upload" type="file" />

                                                                        </div>



                                                                        <ul className='imgupload_files'>
                                                                            {showfileothers}
                                                                        </ul>

                                                                        <p id="error-others-upload" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                                    </div>
                                                                </div>
                                                            </div>
                                                        </>
                                                    }

                                                    {(this.state.OutreachPartner == true && this.state.Outreach_L3_complaint == true) &&
                                                        // <>

                                                        //     <div className='row'>


                                                        //         <div className='col-md-3'>
                                                        //             <label>Name <i className='required'>*</i></label>
                                                        //             <input type='text' placeholder='Enter Name' className='form-control complaint_name'>



                                                        //             </input>
                                                        //             <p id="error-complaint_name" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                        //         </div>
                                                        //         <div className='col-md-3'>
                                                        //             <label> Contact Number <i className='required'>*</i></label>
                                                        //             <input type='number' placeholder='Enter Contact' className='form-control complaint_contact'></input>
                                                        //             <p id="error-complaint_contact" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                        //             <p id="error-format-complaint_contact" className='error-validation' style={{ color: "red", display: "none" }}>Please add corect Contact number</p>

                                                        //         </div>
                                                        //         <div className='col-md-3'>
                                                        //             <label>Request Date <i className='required'>*</i></label>
                                                        //             <input type='date' className='form-control complaint_requestdate'></input>
                                                        //             <p id="error-complaint_requestdate" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                        //         </div>

                                                        //         <div className='col-md-3'>
                                                        //             <label>  Number of Calls <i className='required'>*</i></label>
                                                        //             <select className='form-control numberofcells'>
                                                        //                 <option value="Select">Select</option>
                                                        //                 {this.state.NumberofCells && this.state.NumberofCells.map((item, key) => {
                                                        //                     return (
                                                        //                         <option value={item.EnglishCells}>{item.EnglishCells}</option>
                                                        //                     )
                                                        //                 })}

                                                        //             </select>
                                                        //             <p id="error-numberofcells" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                        //         </div>


                                                        //     </div>
                                                        //     <div className='row'>





                                                        //         {/* <div className='col-md-12'>
                                                        //             <label> Call Report <i className='required'>*</i></label>
                                                        //             <textarea placeholder='Enter Call Report' className='form-control  call_report'>



                                                        //             </textarea>
                                                        //             <p id="error-call_report" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                        //         </div> */}



                                                        //     </div>
                                                        //     <div className='row'>
                                                        //         <div className='col-md-12'>
                                                        //             <label> Final Result </label>
                                                        //             <textarea placeholder='Enter Final Result' className='form-control final_result'>



                                                        //             </textarea>
                                                        //             <p id="error-final_result" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                        //         </div>
                                                        //     </div>

                                                        //     <div className='reports_table'>
                                                        //         <h2>Call Reports</h2>
                                                        //         <table id='callreports_tables' className='table table_bordered'>
                                                        //             <thead>
                                                        //                 <tr>
                                                        //                     <th className='datetime_th'>Date & Time <i className='required'>*</i></th>
                                                        //                     <th className='update_th'>Call Report <i className='required'>*</i></th>
                                                        //                     <th className='action_th'>Action </th>
                                                        //                 </tr>
                                                        //             </thead>
                                                        //             <tbody id="add_call_reports">
                                                        //                 <tr>
                                                        //                     <td><input type='datetime-local' className='form-control callreports_dates'></input></td>
                                                        //                     <td><textarea className='form-control callreports_comments'></textarea></td>
                                                        //                     <td><input style={{ display: "none" }} type="number" className="form-control ordernumber" /></td>
                                                        //                 </tr>
                                                        //             </tbody>

                                                        //         </table>
                                                        //         <p id='error-reports-table' style={{ display: "none", color: "red" }} className='error-validation'>This row is mandatory</p>
                                                        //         <div className='add_btn'>
                                                        //             <button onClick={() => this.add_call_reports()}>Add call reports</button>
                                                        //         </div>



                                                        //     </div>
                                                        //     <div className="row document attachment_block">
                                                        //         <div className='col-md-3'>

                                                        //             <div className=" document attachment_block">
                                                        //                 <div className="col-md-6">
                                                        //                     <label>Picture</label>
                                                        //                     <div className="image-upload image-upload-photos">
                                                        //                         <label htmlFor="file-upload-picture" className="img-uploads">
                                                        //                             <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                        //                             Upload
                                                        //                         </label>
                                                        //                         <input accept=".png,.jpeg,.jpg" id="file-upload-picture" onChange={(event) => this.showFileNamepicture(event)} className="uploadFile" name="file-upload-picture" type="file" />

                                                        //                     </div>



                                                        //                     <ul className='imgupload_files photos'>
                                                        //                         {showfileitemspicture}
                                                        //                     </ul>
                                                        //                 </div>
                                                        //                 <p id="att-picture" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                        //             </div>
                                                        //             <p id="error-category" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                        //         </div>
                                                        //         <div className="col-md-9">
                                                        //             <label> Attachments </label>
                                                        //             <div className="image-upload">
                                                        //                 <label htmlFor="fileupload" className="img-uploads">
                                                        //                     <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                        //                     Upload
                                                        //                 </label>
                                                        //                 <input accept=".pdf" id="fileupload" onChange={() => this.showFileName()} multiple className="uploadFile" name="file-upload" type="file" />

                                                        //             </div>



                                                        //             <ul className='imgupload_files'>
                                                        //                 {showfileitems}
                                                        //             </ul>
                                                        //         </div>
                                                        //         <p id="att-doc" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                        //     </div>

                                                        // </>
                                                        <>

                                                            <div className='row'>


                                                                <div className='col-md-3'>
                                                                    <label>Name <i className='required'>*</i></label>
                                                                    <input type='text' placeholder='Enter Name' className='form-control complaint_name'>



                                                                    </input>
                                                                    <p id="error-complaint_name" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Email Address <i className='required'>*</i></label>
                                                                    <input type='text' placeholder='Enter Email Address' className='form-control complaint_email_id' />
                                                                    <p id="error-complaint_email_id" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                    <p id="error-email-id-format" className='error-validation' style={{ color: "red", display: "none" }}>Please add correct Email address</p>

                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label> Contact Number <i className='required'>*</i></label>
                                                                    <input type='number' placeholder='Enter Contact Number' className='form-control complaint_contact'></input>
                                                                    <p id="error-complaint_contact" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                    <p id="error-format-complaint_contact" className='error-validation' style={{ color: "red", display: "none" }}>Please add corect Contact number</p>

                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>Emirates ID Number </label>
                                                                    <input type='text' placeholder='Enter Emirates ID Number' className='form-control complaint_emirates_id_no' />
                                                                    <p id="error-complaint_emirates_id_no" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                    <p id="error-emirates-id-format" className='error-validation' style={{ color: "red", display: "none" }}>Please add correct Emirates ID</p>

                                                                </div>





                                                            </div>

                                                            <div className='row'>
                                                                <div className='col-md-3'>
                                                                    <label>Age </label>
                                                                    {/* <input type='text' placeholder='Enter Qualification' className='form-control job_seeker_qualification' /> */}
                                                                    <select className='form-control complaint_age'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.Age && this.state.Age.map((item, key) => {
                                                                            return (
                                                                                <option value={item.AgeEnglish}>{item.AgeEnglish}</option>
                                                                            )
                                                                        })}
                                                                    </select>
                                                                    <p id="error-complaint_age" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>


                                                                <div className='col-md-3'>
                                                                    <label>Request Status <i className='required'>*</i></label>
                                                                    <select className='form-control complaint_request_status'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.reqstatus && this.state.reqstatus.map((item, key) => {
                                                                            return (
                                                                                <option value={item.EnglishRequestStatus}>{item.EnglishRequestStatus}</option>
                                                                            )
                                                                        })}

                                                                    </select>
                                                                    <p id="error-complaint_request_status" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Request Date <i className='required'>*</i></label>
                                                                    <input type='date' className='form-control complaint_requestdate'></input>
                                                                    <p id="error-complaint_requestdate" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <label>  Number of Calls <i className='required'>*</i></label>
                                                                    <select className='form-control numberofcells'>
                                                                        <option value="Select">Select</option>
                                                                        {this.state.NumberofCells && this.state.NumberofCells.map((item, key) => {
                                                                            return (
                                                                                <option value={item.EnglishCells}>{item.EnglishCells}</option>
                                                                            )
                                                                        })}

                                                                    </select>
                                                                    <p id="error-numberofcells" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>


                                                            </div>
                                                            <div className='row'>
                                                                <div className='col-md-3'>
                                                                    <label>The duration of the file until it is closed</label>
                                                                    <input type='text' disabled value="0" placeholder='Enter duration' className='form-control job_seeker_durations' />

                                                                </div>
                                                            </div>

                                                            <div className='row'>
                                                                <div className='col-md-12'>
                                                                    <label> Final Result </label>
                                                                    <textarea placeholder='Enter Final Result' className='form-control final_result'>



                                                                    </textarea>
                                                                    <p id="error-final_result" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>

                                                            </div>

                                                            <div className='reports_table'>
                                                                <h2>Call Reports</h2>
                                                                <table id='callreports_tables' className='table table_bordered'>
                                                                    <thead>
                                                                        <tr>
                                                                            <th className='datetime_th'>Date & Time <i className='required'>*</i></th>
                                                                            <th className='update_th'>Call Report <i className='required'>*</i></th>
                                                                            <th className='action_th'>Action </th>
                                                                        </tr>
                                                                    </thead>
                                                                    <tbody id="add_call_reports">
                                                                        <tr>
                                                                            <td><input type='datetime-local' className='form-control callreports_dates'></input></td>
                                                                            <td><textarea className='form-control callreports_comments'></textarea></td>
                                                                            <td><input style={{ display: "none" }} type="number" className="form-control ordernumber" /></td>
                                                                        </tr>
                                                                    </tbody>

                                                                </table>
                                                                <p id='error-reports-table' style={{ display: "none", color: "red" }} className='error-validation'>This row is mandatory</p>
                                                                <div className='add_btn'>
                                                                    <button onClick={() => this.add_call_reports()}>Add call reports</button>
                                                                </div>



                                                            </div>

                                                            <div className="row document attachment_block">
                                                                <div className='col-md-3'>

                                                                    <div className=" document attachment_block">
                                                                        <div>
                                                                            <label>Picture</label>
                                                                            <div className="image-upload image-upload-photos">
                                                                                <label htmlFor="file-upload-picture" className="img-uploads">
                                                                                    <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                                                    Upload
                                                                                </label>
                                                                                <input accept=".png,.jpeg,.jpg" id="file-upload-picture" onChange={(event) => this.showFileNamepicture(event)} className="uploadFile" name="file-upload-picture" type="file" />

                                                                            </div>



                                                                            <ul className='imgupload_files photos'>
                                                                                {showfileitemspicture}
                                                                            </ul>
                                                                        </div>
                                                                        <p id="att-picture" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                                    </div>

                                                                </div>

                                                                <div className="col-md-9">
                                                                    <label> Attachments</label>
                                                                    <div className="image-upload">
                                                                        <label htmlFor="fileupload" className="img-uploads">
                                                                            <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                                            Upload
                                                                        </label>
                                                                        <input accept=".pdf" id="fileupload" onChange={() => this.showFileName()} multiple className="uploadFile" name="file-upload" type="file" />

                                                                    </div>



                                                                    <ul className='imgupload_files'>
                                                                        {showfileitems}
                                                                    </ul>
                                                                </div>
                                                                <p id="att-doc" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                            </div>

                                                        </>
                                                    }

                                                </>

                                                {/* <div className="row viewform-cmt">
                                                <div className="col-md-12">

                                                    <label> Comments</label>
                                                    <div className='comm_edit edit_data_modified' id="Modified">
                                                        <ul> {this.state.ApproverComments}</ul>
                                                        {this.state.CommentModified == true &&
                                                            <span className="DM_span">

                                                                <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/modified.svg" alt="error" className="modified_img" />
                                                                <span className="modified_tt"> Modified </span>
                                                            </span>
                                                        }
                                                    </div>
                                                </div>
                                            </div>  */}


                                                <div className="create_details view_details_table">
                                                    <h2> Approvals</h2>
                                                    <div className="approver_table">
                                                        <table className="table">
                                                            <thead>
                                                                <tr>
                                                                    <th className="text-center s-no-th"> S.NO </th>
                                                                    <th className='app-name-th'>  Level </th>
                                                                    <th className='app-name-th'>  Name </th>
                                                                    <th className='action-th'> Action taken by </th>
                                                                    <th className='action-on-th'>Action taken on</th>
                                                                    <th className='dept-th'> Department </th>
                                                                    <th className='position-th'> Position</th>
                                                                    <th className='comment-th'> Comments </th>
                                                                    <th className="text-center status-th"> Status </th>
                                                                </tr>
                                                            </thead>
                                                            <tbody>
                                                                {this.state.WFHistoryDetails && this.state.WFHistoryDetails.map((item, i) => {

                                                                    var status = "";

                                                                    var FinalLevel = ""
                                                                    if (item.Status == "تم التقديم") {
                                                                        status = "Submitted"
                                                                    }

                                                                    if (item.Status == "تم قبول الطلب") {
                                                                        status = "Approved"
                                                                    }


                                                                    if (item.Status == "اعادة التقديم") {
                                                                        status = "Re-Submitted"
                                                                    }

                                                                    if (item.Status == "تم رد الطلب") {
                                                                        status = "Sendback"
                                                                    }


                                                                    if (item.Status == "مرفوض") {
                                                                        status = "Rejected"
                                                                    }

                                                                    if (item.Status == "منجز") {
                                                                        status = "Approved";

                                                                    }



                                                                    i = i + 1;
                                                                    if (i == 1) {
                                                                        return [<tr>
                                                                            <td className="text-center"> {i} </td>
                                                                            <td> {item.Level} </td>
                                                                            <td> {item.ActionTakenBy} </td>
                                                                            <td> {item.ActionTakenBy} </td>
                                                                            <td> {item.ActionTakenOn} </td>
                                                                            <td> {item.Department !== null ? item.Department : "-"} </td>
                                                                            <td> {item.CurrentPosition != null ? item.CurrentPosition : "-"}</td>
                                                                            {/* <td> {item.Comments}</td> */}
                                                                            <td className="comment-sec send_back_comment_sec">



                                                                                <p

                                                                                    onMouseOver={() => this.Show_Full_comment(item.itemId, item.RequestId, item.Comments != null ? item.Comments : "-")}

                                                                                    onMouseLeave={() => this.hide_comment_section(item.itemId, item.RequestId)}>

                                                                                    {item.Comments != null ? item.Comments : "-"}

                                                                                </p>

                                                                                <div className="view_open_wrap" style={{ display: "none" }}

                                                                                    id={`show-comment-section-${item.itemId + "-" + item.RequestId}`}>

                                                                                    <p>{item.Comments != null ? item.Comments : "-"}</p>

                                                                                </div>



                                                                            </td>
                                                                            <td className={`status text-center ${status == "تم التقديم" ? "submitted" : status == "Submitted" ? "submitted" : status == "تم قبول الطلب" ? "approved"
                                                                                : status == "Approved" ? "approved" : status == "اعادة التقديم" ? "resubmitted" : status == "Re-Submitted" ? "resubmitted" :
                                                                                    status == "تم رد الطلب" ? "sendback" : status == "Returned" ? "sendback" : status == "مرفوض" ? "rejected" : status == "Rejected" ? "rejected" : status} `}><span>{status}</span></td>


                                                                        </tr>];
                                                                    } else {
                                                                        return [<tr>
                                                                            <td className="text-center"> {i} </td>
                                                                            <td> {item.Level} </td>
                                                                            <td> {item.AssignedTo} </td>
                                                                            {/* <td>{item.AssignedTo.map(AssignTo => AssignTo.Title).join(', ')}</td> */}
                                                                            {/* <td> {item.Status == "منجز" ? "-" : item.ActionTakenBy} </td> */}
                                                                            <td> {item.ActionTakenBy} </td>

                                                                            <td> {item.ActionTakenOn} </td>
                                                                            <td> {item.Department != null ? item.Department : "-"} </td>
                                                                            <td> {item.CurrentPosition != null ? item.CurrentPosition : "-"}</td>
                                                                            {/* <td> {item.Comments}</td> */}
                                                                            <td className="comment-sec send_back_comment_sec">



                                                                                <p

                                                                                    onMouseOver={() => this.Show_Full_comment(item.itemId, item.RequestId, item.Comments != null ? item.Comments : "-")}

                                                                                    onMouseLeave={() => this.hide_comment_section(item.itemId, item.RequestId)}>

                                                                                    {item.Comments != null ? item.Comments : "-"}

                                                                                </p>

                                                                                <div className="view_open_wrap" style={{ display: "none" }}

                                                                                    id={`show-comment-section-${item.itemId + "-" + item.RequestId}`}>

                                                                                    <p>{item.Comments != null ? item.Comments : "-"}</p>

                                                                                </div>



                                                                            </td>
                                                                            {/* <td className={`status text-center ${item.Status == "تم التقديم" ? "submitted" : item.Status == "تم قبول الطلب" ? "approved" : item.status == "اعادة التقديم" ? "resubmitted" :
                                                                        item.Status == "تم رد الطلب" ? "returned" : item.Status == "مرفوض" ? "rejected" : "completed"} `}><span>{item.Status}</span></td> */}

                                                                            <td className={`status text-center ${status == "تم التقديم" ? "submitted" : status == "Submitted" ? "submitted" : status == "تم قبول الطلب" ? "approved"
                                                                                : status == "Approved" ? "approved" : status == "اعادة التقديم" ? "resubmitted" : status == "Re-Submitted" ? "resubmitted" :
                                                                                    status == "تم رد الطلب" ? "sendback" : status == "Returned" ? "sendback" : status == "مرفوض" ? "rejected" : status == "Rejected" ? "rejected" : status} `}><span>{status}</span></td>

                                                                        </tr>];
                                                                    }
                                                                })}
                                                                {(WFH_Status == "تم رد الطلب"
                                                                    && Main_Status == "قيد الانتظار") &&
                                                                    <tr>
                                                                        <td>{this.state.WFHistoryDetails.length + 1}</td>
                                                                        <td> Initiator</td>
                                                                        <td>{Pending_With_Name}</td>
                                                                        <td>-</td>
                                                                        <td>-</td>
                                                                        <td>-</td>
                                                                        <td>-</td>
                                                                        <td>-</td>
                                                                        <td className="status text-center pending"><span>Pending</span></td>


                                                                    </tr>
                                                                }


                                                                {(WFH_Status != "تم رد الطلب"
                                                                    && Main_Status == "قيد الانتظار") &&
                                                                    <tr>
                                                                        <td>{this.state.WFHistoryDetails.length + 1}</td>
                                                                        <td> Approver</td>
                                                                        <td>{Pending_With_Name}</td>
                                                                        <td>-</td>
                                                                        <td>-</td>
                                                                        <td>-</td>
                                                                        <td>-</td>
                                                                        <td>-</td>
                                                                        <td className="status text-center pending"><span>Pending</span></td>


                                                                    </tr>
                                                                }
                                                            </tbody>
                                                        </table>
                                                    </div>
                                                </div>
                                                <div className='your_commentsblock edit_commentblock '>

                                                    <h4 className="comment_text">Your Comments</h4>
                                                    <div className="comment_msg relative">
                                                        {/* <div className="sale_manager">  </div> */}
                                                        <textarea className='comment_field' placeholder="Your Comments" id='comments' ></textarea>
                                                        <p id="error-comments" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                    </div>


                                                </div>
                                            </div>

                                            <div className="create_btn">
                                                {this.state.OutreachPartner == false &&


                                                    <button type="button" onClick={() => this.Add_dynamic_permission()} className="submit_btn"> Submit </button>
                                                }
                                                {this.state.OutreachPartner == true &&
                                                    <button type="button createyuyuyu_btn" onClick={() => this.saveOutreachdata()} className="submit_btn"> Submit </button>
                                                }
                                            </div>


                                        </div>
                                    </div>
                                </div>
                            </section>


                        </div>

                        <div className='loader_inprogress'>
                            <img src='https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/Spin-1.gif'></img>
                        </div>

                    </>

                }



                {this.state.IsLegalEtccwfthreeEnglishLoaded && this.state.IsLegalEtccwfthreeEnglishLoaded == true &&
                    <Etccwfthree newsessionID={""} itemId={0} siteurl='' context={this.props.context} description='ddd' graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient}></Etccwfthree>
                    // <Etccwfthree newsessionID={""} itemId={undefined}  context={undefined} siteurl={undefined} description='ddd'  graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient}></Etccwfthree>
                }
                {this.state.IsEditpageLoaded == true && this.state.IsLegalEditpageEnglishLoaded == false &&
                    <Editpage newsessionID={""} itemId={this.state.LegalEditpageEnglishId} context={this.props.context} siteurl={this.props.context.pageContext.web.absoluteUrl} description='ddd' graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient} ></Editpage>
                }
            </div>
            // </body>
        );
    }
}   
