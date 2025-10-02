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
// import { ComboBox, IComboBoxOption } from '@fluentui/react/lib/ComboBox';
import Select from 'react-select';

import { autobind } from 'office-ui-fabric-react';

import { Log } from '@microsoft/sp-core-library';


import * as html2canvas from 'html2canvas';
import SignaturePad from 'signature_pad';
import * as strings from 'EtccwfthreeWebPartStrings';
import { flatten } from 'office-ui-fabric-react';
import LegalEtccwfthreeEnglish from './LegalEtccwfthreeEnglish';
import EtccNewForm from './EtccNewForm';



export interface ILegalEtccNewFormEnglishstate {
    Servicedata: any[];
    Age: any[];
    JobAttachmentspic: any[];
    NumberofCells: any[];
    Attachmentspic: any[];
    Outreach_L3_complaint: boolean;
    Outreach_L3_Report: boolean;
    AttachmentsOthers: any[];
    AttachmentsEmirates: any[];
    AttachmentsCV: any[];
    OutreachPartner: boolean;
    department: IDropdownOption[];
    UserDept: number;
    EntityMaster: IDropdownOption[];
    Currentposition: string
    CurrentUserName: string;
    SiteLogo: string;
    IsLegalEtccwfthreeEnglishLoaded: boolean;
    IsLegalEtccNewFormEnglishLoaded: boolean;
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
    selecteddepartmentDropdownOption: string;
    selecteddepartmentDropdownOptionValve: number;
    IsEtccNewFormLoaded: boolean;
    ApproverIds: any[];
    Name: string;
    UserId: number;
    EmailId: string;
    L1_UserIds: any[];
    requestid: string;
    Department: string;

    InitatorComments: string;
    Approverlist: any[];
    Exp: any[];
    Emirates: any[];
    nafis: any[];
    category: any[];
    reqstatus: any[];
    QualificationData: any[];
    Typesofreq: any[];
    Jobseekerstatus: any[];

    OutreachApprover: any[];
    RequestorReferral: IDropdownOption[];
    selectedRequestorReferralDropdownOption: string;
    RequestorReferralOthers: boolean;
    Sgoapprover: any[];
    Sgodept: boolean;
    selectedReceiptDropdownOption: string;
    selectedOrientationDropdownOption: string;
    selectedStatusDropdownOption: string;
    selecteddeliverymethodDropdownOption: string;

    Sgospeech: boolean;
    Sgoemail: boolean;
    Sgoofspeech: boolean;
    Sgoofemail: boolean;
    Receiptmethod: IDropdownOption[];
    Orientation: IDropdownOption[];
    sgoemailstatus: IDropdownOption[];
    deliverymethod: IDropdownOption[];
    RequestID: any[];
    EmailAddress: string;
    AllItems: any[];
    Alloption: any[];
    Itdept: boolean;
    selectedImpactDropdownOption: string;
    Impact: IDropdownOption[];
    selectedPriorityDropdownOption: string;
    Priority: IDropdownOption[];
    Statusitdept: IDropdownOption[];
    selectedStatusitdeptDropdownOption: string;
    statusitdept: string;

}
interface IDropdownOption1 {
    key: string;
    text: string;
}

var Service_dropdown = [], emirates_dropdown = [], comment_text_area_ID: any;
var Item_to_add_WF_History: any = [];

var File_Name_With_Content: any = [], all_outreach_Data: any = [];
var itemsToAdd_OutreachData = []
var id_no_index = 1;
var AllItemss = [];
var SgoApproverId = [];
var Dept_folder_value = "", Level_One_folder_value = "";
var Level_two_folder_value = "", Level_three_folder_value = "", YearFolder_value = "";
var Monthfolder_values = "", GlobalDept, fileArr = [];
var OthersfileArr = [], CVfileArr = [], EmiratefileArr = [], Picturefile = [], JobPicturefile = []
var signaturePad, signatureData_url = "", CurrentUserID, userLogin = "", Category, CurrentuserEmail;
// const newweb = Web("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE");

const newweb = Web("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE");

// var img = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img";
var img = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img";

export default class LegalEtccNewFormEnglish extends React.Component<IEtccwfthreeProps, ILegalEtccNewFormEnglishstate, {}> {

    private canvasRef: React.RefObject<HTMLCanvasElement>;
    constructor(props: IEtccwfthreeProps, state: ILegalEtccNewFormEnglishstate) {
        super(props);
        this.canvasRef = React.createRef();
        this.state = {
            Servicedata: [],
            Age: [],
            JobAttachmentspic: [],
            NumberofCells: [],
            Attachmentspic: [],
            Outreach_L3_complaint: false,
            Outreach_L3_Report: false,
            OutreachPartner: false,
            Attachments: [],
            AttachmentsOthers: [],
            AttachmentsEmirates: [],
            AttachmentsCV: [],
            EntityMaster: [],
            UserDept: 0,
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
            selectedLevelOneDropdownOption: "",
            selectedLevelTwoDropdownOption: "",
            selectedLevelThreeDropdownOption: "",
            selectedEntityTypeDropdownOption: "",
            selectedLevelOneDropdownvalue: "",
            selectedLevelTwoDropdownvalue: "",
            selectedLevelThreeDropdownvalue: "",
            selecteddepartmentDropdownOption: "",
            department: [],
            selecteddepartmentDropdownOptionValve: 0,
            requestid: "",
            IsLegalEtccwfthreeEnglishLoaded: false,
            IsLegalEtccNewFormEnglishLoaded: true,
            InitatorComments: "",
            Department: "",
            IsEtccNewFormLoaded: false,
            Name: '',
            UserId: 0,
            EmailId: '',
            L1_UserIds: [],
            ApproverIds: [],
            Approverlist: [],
            Exp: [],
            Emirates: [],
            nafis: [],
            category: [],
            reqstatus: [],
            QualificationData: [],
            Typesofreq: [],
            Jobseekerstatus: [],
            OutreachApprover: [],
            RequestorReferral: [],
            selectedRequestorReferralDropdownOption: "",
            RequestorReferralOthers: false,
            Sgoapprover: [],
            Sgodept: false,
            selectedReceiptDropdownOption: "",
            selectedOrientationDropdownOption: "",

            selectedStatusDropdownOption: "",
            selecteddeliverymethodDropdownOption: "",

            Sgospeech: false,
            Sgoemail: false,
            Sgoofspeech: false,
            Sgoofemail: false,
            Receiptmethod: [],
            Orientation: [],
            deliverymethod: [],
            sgoemailstatus: [],
            RequestID: [],
            EmailAddress: "",
            AllItems: [],
            Alloption: [],
            Itdept: false,
            selectedImpactDropdownOption: "",
            Impact: [],
            selectedPriorityDropdownOption: "",
            Priority: [],
            Statusitdept: [],
            selectedStatusitdeptDropdownOption: "",
            statusitdept: "",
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
        $(".date-new-eng-content").hide()

        this.getAllEmailsfromList()
        setTimeout(() => {
            $(".loader_inprogress").hide();
            $(".date-new-eng-content").show()
        }, 2500);
        $("#english1").removeClass("arabic");
        this.setState({ IsLegalEtccNewFormEnglishLoaded: true });

        this.setState({ IsEtccNewFormLoaded: false });
        this._getListAllitems();
        this.GetStaticlogo();
        this.GetAllsupportinglistData()
        this.GetAllsupportinglistData1()
        this.GetAllsupportinglistData3()
        this.GetAllsupportinglistData4()
        this.GetAllsupportinglistData5()
        this.GetAllsupportinglistData6()
        this.GetAllsupportinglistDatait()
        this.GetAllsupportinglistDataitPriority()
        this.GetAllsupportinglistDataStatusitdept()


        this.GetAllDropDowsData();
        this.GetCurrentUserDetails();
        this.GetAllsupportinglistDataReferral();
        let userDetails = await this._getCurrentLoggedInUser();
        this.setState({ UserId: userDetails.Id });

        await this.GetWFApprovers1(userDetails.Id);


        var DuplicateArr: any = [];
        newweb.lists.getByTitle("Legal Department Type Master").items.select("*").getAll()
            .then((results: any[]) => {



                const options: IDropdownOption[] = results.map((item) => ({
                    key: item.ID,
                    text: item.Title,
                }));
                this.setState({ department: options });
            });
        var today = new Date().toISOString().slice(0, 16);
        $('.date-of-Received').attr('min', today);
        var today = new Date().toISOString().slice(0, 16);
        $('.DeliveryDate').attr('min', today);
        var today = new Date().toISOString().slice(0, 16);
        $('.Expected-Date').attr('min', today);
        var today = new Date().toISOString().slice(0, 16);
        $('.of-DispatchDate').attr('min', today);

        this.Support_Function();
    }
    public async GetWFApprovers1(userId: number) {
        let lstApproverIds = [];
        let IntiatorIds = [];

        return await newweb.lists.getByTitle("Legal Department Approver Master").
            items.select("ID", "ApproverName/Title", "ApproverName/ID", "DepartmentId", "Department/Title").expand("ApproverName", "Department").get()
            .then((results) => {

                if (results.length != 0) {
                    this.setState({ Approverlist: results })

                    results.forEach(item => {


                        item.ApproverName.forEach(element => {

                            if (element.ID == userId) {
                                //(item)
                                //this.setState({ UserDept: item.DepartmentId, selecteddepartmentDropdownOptionValve: item.DepartmentId, selecteddepartmentDropdownOption: item.Department.Title })

                                //this.fetchLeveloneDropdownValues(item.DepartmentId);
                                // this.fetchLevelTwoDropdownValues(item.Level1En, item.DepartmentId);
                                // this.fetchLevelThreeDropdownValues(item.Level2En, item.DepartmentId)

                            }


                        })
                    });


                }
            })

    };
    private async _getCurrentLoggedInUser() {

        return await newweb.currentUser.get()
    }

    public async GetGroup() {

        return await newweb.lists.getByTitle("Legal Department Group").
            items.select("Emails/Id", "Emails/Title", "Group", "Viewingnumber"
            ).expand("Emails").getAll();

    };
    // createfolderfun




    //get user details
    public GetCurrentUserDetails() {
        var reacthandler = this;
        let urlUsernameProfile = `${this.props.siteurl}/_layouts/15/userphoto.aspx?size=l&username=`;
        $.ajax({
            url: `${reacthandler.props.siteurl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`,
            type: "GET",
            headers: { 'Accept': 'application/json; odata=verbose;' },
            success: function (resultData) {
                //(resultData)
                //.log(resultData);
                userLogin = resultData.d.AccountName;
                let CurrentuserEmail = resultData.d.Email;
                var Name = resultData.d.DisplayName;
                var Designation = resultData.d.Title;
                var properties = resultData.d.UserProfileProperties.results;
                for (var i = 0; i < properties.length; i++) {
                    if (properties[i].Key == "Department") {
                        GlobalDept = properties[i].Value;
                        console.log(GlobalDept);

                        // $("#nameofentity").val(GlobalDept)
                    }
                }
                if (Designation == undefined || Designation == null) {
                    Designation = "NA"
                }

                reacthandler.setState({
                    Name: Name,
                    Currentposition: Designation,
                    // UserId: resultData.d.Id,
                    EmailId: CurrentuserEmail,
                    CurrentUserProfilePic: `${urlUsernameProfile}${CurrentuserEmail}`,
                    Department: GlobalDept,


                })


            },
            error: function (jqXHR, textStatus, errorThrown) {
            }
        }).then(() => {
        })
    }

    //generate request format
    public async GenerateRequestId() {
        await newweb.lists
            // .getByTitle("Requestor Information Transaction")
            .getByTitle("Legal Department Requestor Information Transaction")

            .items.select("ID", "RequestID").orderBy("Created", false).top(1).get().then((results) => {
                if (results.length != 0) {
                    //(results);

                    var reqid = results[0].RequestID;
                    const reqNumber = parseInt(reqid.slice(3));
                    const nextReqNumber: any = reqNumber + 1;
                    `REQ${nextReqNumber.toString().padStart(4, '0')}`;
                    // this.setState({ requestid: `REQ${nextReqNumber.toString().padStart(4, '0')}` })



                } else {

                    // this.setState({ requestid: "REQ0001" })
                    // this.setState({ requestid: "REQ0001" })


                }
            })
    }
    // @autobind
    // private async CancelRequest(e) {

    //     if (!this.state.IsLegalEtccwfthreeEnglishLoaded) {
    //         this.setState({ IsLegalEtccNewFormEnglishLoaded: false });
    //         this.setState({ IsLegalEtccwfthreeEnglishLoaded: true });
    //     }

    //     return;
    // }

    public GetAllsupportinglistData1() {



        newweb.lists.getByTitle("Legal Department Type Master").

            items.select("ID", "Title").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.Title,
                        text: item.Title
                    }));


                    this.setState({
                        department: options
                    })
                }
            })


    }

    // get data dropdown fun 
    public GetAllsupportinglistData() {


        // newweb.lists.getByTitle("Entity Type Master").
        newweb.lists.getByTitle("Legal Department Entity Type Master").

            items.select("ID", "Title", "TitleEnglish").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.TitleEnglish,
                        text: item.TitleEnglish
                    }));


                    this.setState({
                        EntityMaster: options
                    })
                }
            })



    }

    public GetAllsupportinglistDataReferral() {



        newweb.lists.getByTitle("Requestor Referral Type Master").

            items.select("ID", "Title", "TitleArabic").get().then((results) => {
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
    // validation


    public Formvalidation() {
        var Status = true;


        if ($("#nameofentity").val() == "") {
            $("#error-entity-of-name").show()
            Status = false;
        } else {
            $("#error-entity-of-name").hide()
        }
        // if (!this.state.selecteddepartmentDropdownOption) {

        if (!this.state.selecteddepartmentDropdownOption) {
            $("#error-department").show()
            Status = false;
        } else {
            $("#error-department").hide()
        }

        if (!this.state.selectedEntityTypeDropdownOption) {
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


        // if ($(".employee-email").val() != "") {

        //     var mailformat = /^\w+([\.-]?\w+)*@\w+([\.-]?\w+)*(\.\w{2,3})+$/;
        //     if (($(".employee-email") as any).val().match(mailformat)) {
        //         $("#error-format-employee-email").hide();

        //     }
        //     else {
        //         $("#error-format-employee-email").show();
        //         Status = false;
        //     }


        // }


        // <p id="error-format-email-address" className='error-validation' style={{ color: "red", display: "none" }}>Please add correct email Id</p>

        if (this.state.Attachments && this.state.Attachments.length <= 0) {
            $("#att-doc").show()
            Status = false;
        } else {
            $("#att-doc").hide()
        }
        // if ($("#").val() == "") {
        //     $("#error-employee-email").show()
        //     Status = false;
        // } else {
        //     $("#error-employee-email").hide()
        // }

        // if (!this.state.selectedLevelOneDropdownOption) {
        //     $("#error-level1").show()
        //     Status = false;
        // } else {
        //     $("#error-level1").hide()
        // }
        // if (!this.state.selectedLevelTwoDropdownOption) {
        //     $("#error-level2").show()
        //     Status = false;
        // } else {
        //     $("#error-level2").hide()
        // }
        // if (!this.state.selectedLevelThreeDropdownOption) {
        //     $("#error-level3").show()
        //     Status = false;
        // } else {
        //     $("#error-level3").hide()


        // }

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

        return Status;
    }


    // adding user permission
    public async GetWFApprovers() {
        let lstApproverIds = [];
        let IntiatorIds = [];

        // return await newweb.lists.getByTitle("Legal Department Approver Master").

        //     // return await newweb.lists.getByTitle("Approver Master").
        //     items.select("ID", "ApproverName/Title", "ApproverName/ID",
        //      "Department").expand("ApproverName").
        //      get().then((results) => {

        if (this.state.Approverlist.length != 0) {

            this.state.Approverlist.forEach(item => {

                if (item.DepartmentId == this.state.selecteddepartmentDropdownOptionValve) {

                    item.ApproverName.forEach(element => {
                        IntiatorIds.push(element.ID)
                    });

                    this.setState({ L1_UserIds: IntiatorIds })
                }

                if (item.DepartmentId != this.state.selecteddepartmentDropdownOptionValve) {
                    item.ApproverName.forEach(element => {
                        lstApproverIds.push(element.ID)
                    });
                    this.setState({ ApproverIds: lstApproverIds })

                }

            });

        }


        //});

    };

    // document attachments fun
    public showFileName(event) {
        $(".delete_icon").addClass("active");

        var input: any = document.getElementById("fileupload");
        var fileCount = input.files.length;
        let myfile = (document.querySelector("#fileupload") as HTMLInputElement).files.length;
        for (var j = 0; j < myfile; j++) {
            let fileVal = (document.querySelector("#fileupload") as HTMLInputElement).files[j];
            // var Tag="Office Request Letter".files[j];
            fileArr.push(fileVal);
            // FileArrMatser.push(fileVal);
        }
        this.setState({
            Attachments: fileArr,
        });

        (document.querySelector("#fileupload") as HTMLInputElement).value = '';
        //$("#fileupload_ReqLetter")[0].value ='';
    }

    //showFileNamepicture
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
    //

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

            $(".em_hide").hide();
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
            $(".cv_hide").hide();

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


    public clearselectedfile(key, Mod) {
        var Hander = this
        //(this.state.Attachments);

        swal({
            title: "Are you sure?",
            text: "You want to delete this file!",
            icon: "warning",
            buttons: ["No", "Yes"],
            dangerMode: true,
        } as any).then((willadd) => {
            if (willadd) {

                if (Mod == "PHOTO") {
                    Picturefile.splice(key, 1);
                    Picturefile = [];
                    $(".image-upload-photos").show();
                    $("#filenametobedeleted-photo").remove()
                    Hander.setState({
                        Attachmentspic: Picturefile
                    })
                } else {

                    if (Mod == "JOBPHOTO") {
                        JobPicturefile.splice(key, 1);
                        JobPicturefile = [];
                        $(".jobseeker-upload-photos").show()
                        $("#jobfilenametobedeleted-photo").remove()
                        Hander.setState({
                            JobAttachmentspic: JobPicturefile
                        })
                    } else {
                        fileArr.splice(key, 1);
                        Hander.setState({
                            Attachments: fileArr
                        })
                    }

                }

                //(this.state.Attachments);

            }
        })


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
                    $(".em_hide").show();
                } else if (mod == "CV") {
                    CVfileArr.splice(key, 1);
                    Hander.setState({
                        AttachmentsCV: CVfileArr
                    })
                    $(".cv_hide").show();
                } else if (mod == "Others") {
                    OthersfileArr.splice(key, 1);
                    Hander.setState({
                        AttachmentsOthers: OthersfileArr
                    })
                }



            }
        })


    }

    private async CreatedFolder_start_from_Dept() {
        var Document_Lib_Name = "Legal Department ETCC Attachment";
        Dept_folder_value = this.state.selecteddepartmentDropdownOption.trim();
        Level_One_folder_value = this.state.selectedLevelOneDropdownOption.trim();
        Level_two_folder_value = this.state.selectedLevelTwoDropdownOption.trim();
        Level_three_folder_value = this.state.selectedLevelThreeDropdownOption.trim();
        YearFolder_value = moment().format("YYYY");
        Monthfolder_values = moment().format("MMM");

        //dept folder
        const deptfolder = await newweb.getFolderByServerRelativePath(`${Document_Lib_Name}/${Dept_folder_value}`).select("Exists").get();
        if (!(await deptfolder).Exists) {
            newweb.folders.add(`${Document_Lib_Name}/${Dept_folder_value}`).then(function (data) {
            })
        }
        ///level1folder
        const Levelonefolder = await newweb.getFolderByServerRelativePath(`/${Dept_folder_value}/${Level_One_folder_value}`).select("Exists").get();
        if (!(await Levelonefolder).Exists) {
            newweb.folders.add(`${Document_Lib_Name}/${Dept_folder_value}/${Level_One_folder_value}`).then(function (data) {
            })
        }

        ///level2folder
        const Leveltwofolder = await newweb.getFolderByServerRelativePath(`/${Dept_folder_value}/${Level_One_folder_value}/${Level_two_folder_value}`).select("Exists").get();
        if (!(await Leveltwofolder).Exists) {
            newweb.folders.add(`${Document_Lib_Name}/${Dept_folder_value}/${Level_One_folder_value}/${Level_two_folder_value}`).then(function (data) {
            })
        }

        if (Level_three_folder_value != "NA") {
            const Levelthreefolder = await newweb.getFolderByServerRelativePath(`/${Dept_folder_value}/${Level_One_folder_value}/${Level_two_folder_value}`).select("Exists").get();
            if (!(await Levelthreefolder).Exists) {
                newweb.folders.add(`${Document_Lib_Name}/${Dept_folder_value}/${Level_One_folder_value}/${Level_two_folder_value}`).then(function (data) {
                })
            }
        }
    }


    public async Upload() {
        try {

            const result = await this.createYearMonthFolders();
            /// await this.CreatedFolder_start_from_Dept()
            const currentDate = new Date();
            const currentYear = moment().format('YYYY');
            const currentMonth = moment().format('MMM');
            const level1 = this.state.selectedLevelOneDropdownOption.trim();
            const level2 = this.state.selectedLevelTwoDropdownOption.trim();
            const level3 = this.state.selectedLevelThreeDropdownOption.trim();



            for (const file of fileArr) {
                const ext = file.name.split(/\.(?=[^\.]+$)/);
                if (!["mp4", "mov", "wmv", "flv", "avi", "avchd", "webm", "mkv"].includes(ext[1])) {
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
                        FilePath: result.requestFolderUrl,
                        FileName: filename,
                        Level1: level1,
                        Level2: level2,
                        Level3: level3,
                        CurrentMonth: currentMonth,
                        CurrentYear: currentYear
                    });
                }
            }


        } catch (error) {
            //(error);
            this.ErrorLog(error, "upload");

        }

    }
    public async UploadSgo() {
        try {

            const result = await this.createYearMonthFolderssgo();
            /// await this.CreatedFolder_start_from_Dept()
            const currentDate = new Date();
            const currentYear = moment().format('YYYY');
            const currentMonth = moment().format('MMM');
            const level1 = this.state.selectedLevelOneDropdownOption.trim();
            const level2 = this.state.selectedLevelTwoDropdownOption.trim();
            // const level3 = this.state.selectedLevelThreeDropdownOption.trim();



            for (const file of fileArr) {
                const ext = file.name.split(/\.(?=[^\.]+$)/);
                if (!["mp4", "mov", "wmv", "flv", "avi", "avchd", "webm", "mkv"].includes(ext[1])) {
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
                        FilePath: result.requestFolderUrl,
                        FileName: filename,
                        Level1: level1,
                        Level2: level2,
                        // Level3: level3,
                        CurrentMonth: currentMonth,
                        CurrentYear: currentYear
                    });
                }
            }


        } catch (error) {
            //(error);
            this.ErrorLog(error, "uploadSgo");

        }

    }
    private createYearMonthFolderssgo = async (): Promise<any> => {
        const currentDate = new Date();
        let filepath: string = "";
        const currentYear = moment().format('YYYY');
        const currentMonth = moment().format('MMM');
        Dept_folder_value = this.state.selecteddepartmentDropdownOption
        let level1 = this.state.selectedLevelOneDropdownvalue.trim();
        let level2 = this.state.selectedLevelTwoDropdownvalue.trim();
        // let level3 = this.state.selectedLevelThreeDropdownvalue.trim();

        level2 = level2.replace("/", "_");
        // const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/ETCC%20Attachment/${level1}`;
        const level1FolderUrl = `${this.props.context.pageContext.web.serverRelativeUrl}/Legal Department ETCC Attachment/${Dept_folder_value}/${level1}`;

        const level2FolderUrl = `${level1FolderUrl}/${level2}`;
        // const level3FolderUrl = `${level2FolderUrl}/${level3}`;
        let yearFolderUrl = `${level2FolderUrl}/${currentYear}`;

        // if (level3 != "NA") {

        //     yearFolderUrl = `${level3FolderUrl}/${currentYear}`


        // }
        const monthFolderUrl = `${yearFolderUrl}/${currentMonth}`;
        const requestFolderUrl = `${monthFolderUrl}/${this.state.requestid}`;



        try {

            // Create level1 folder if it doesn't exist
            let level1folder = await newweb.getFolderByServerRelativePath(level1FolderUrl).select('Exists').get();
            if (!level1folder.Exists) {
                await newweb.folders.add(level1FolderUrl);
                //  await newweb.folders.add("/Legal%20Department%20ETCC%20Attachment%2FSGO%2FContained");

                // /Legal%20Department%20ETCC%20Attachment%2FSGO%2FContained
            }
            // Create level2 folder if it doesn't exist
            const level2folder = await newweb.getFolderByServerRelativePath(level2FolderUrl).select('Exists').get();
            if (!level2folder.Exists) {
                await newweb.folders.add(level2FolderUrl);
            }
            // if (level3 != "NA") {
            //     // Create level3 folder if it doesn't exist
            //     const level3folder = await newweb.getFolderByServerRelativePath(level3FolderUrl).select('Exists').get();
            //     if (!level3folder.Exists) {
            //         await newweb.folders.add(level3FolderUrl);

            //     }
            // }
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
            this.ErrorLog(error, "createfolder");

        }

        return { requestFolderUrl, monthFolderUrl };
    };
    private createYearMonthFolders = async (): Promise<any> => {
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
            this.ErrorLog(error, "createfolder");

        }

        return { requestFolderUrl, monthFolderUrl };
    };



    private updateFile = async (fileUrl: string, file: File, filename: string): Promise<void> => {
        const fileItem = await newweb.getFileByServerRelativeUrl(fileUrl).getItem();
        await fileItem.update({
            FileLeafRef: filename,
            Title: filename // Optional: Update any additional metadata fields
        });
        await newweb.getFileByServerRelativeUrl(fileUrl).setContent(file);
    };

    private async CancelRequest(e) {


        location.reload();
    }




    // adding user permission
    public async Add_dynamic_permission() {


        const siteUrl = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/";

        const groupName = "Dynamic Etcc Member Group";
        const userEmail = CurrentuserEmail;

        sp.setup({
            sp: {
                baseUrl: siteUrl
            }
        });


        await newweb.siteGroups.getByName(groupName).users.add(userLogin);



    }


    public async RemovePermission() {
        const groupName2 = "Dynamic Etcc Member Group";
        const userEmail = CurrentuserEmail;

        const group = newweb.siteGroups.getByName(groupName2)

        await group.users.removeById(this.state.UserId).then((res) => {
            //(res, "removed");
        })


    }


    public Outreachformvalidation() {

        var Status = true;


        if ($("#nameofentity").val() == "") {
            $("#error-entity-of-name").show();
            $("#nameofentity").focus();
            Status = false;
        } else {
            $("#error-entity-of-name").hide()
        }


        if (!this.state.selecteddepartmentDropdownOption) {
            $("#error-department").show();
            $("#nameofentity").focus();
            Status = false;
        } else {
            $("#error-department").hide()
        }

        if (!this.state.selectedEntityTypeDropdownOption) {
            $("#error-entity-type").show();
            $("#nameofentity").focus();
            Status = false;
        } else {
            $("#error-entity-type").hide()
        }


        if ($("#emaployeename").val() == "") {
            $("#error-employee-name").show();
            $("#emaployeename").focus();
            Status = false;
        } else {
            $("#error-employee-name").hide()
        }

        if ($("#emaployeeEmail").val() == "") {
            $("#error-employee-email").show();
            $("#emaployeeEmail").focus();
            Status = false;
        } else {
            $("#error-employee-email").hide()
        }




        if (this.state.selectedLevelOneDropdownOption == "" || this.state.selectedLevelOneDropdownOption == "Select") {
            $("#error-level1").show();
            $("#emaployeeEmail").focus();
            Status = false;
        } else {
            $("#error-level1").hide()
        }
        if (this.state.selectedLevelTwoDropdownOption == "" ||

            this.state.selectedLevelTwoDropdownOption == "Select"
        ) {
            $("#error-level2").show();
            $("#emaployeeEmail").focus();
            Status = false;
        } else {
            $("#error-level2").hide()
        }
        if (this.state.selectedLevelThreeDropdownOption == "" ||

            this.state.selectedLevelThreeDropdownOption == "Select"
        ) {
            $("#error-level3").show();
            $("#emaployeeEmail").focus();

            Status = false;
        } else {
            $("#error-level3").hide()


        }


        if ($(".job_seeker_name").val() == "") {
            $("#error-job_seeker_name").show();
            $(".job_seeker_name").focus();
            Status = false;
        } else {
            $("#error-job_seeker_name").hide()
        }
        if ($(".category").val() == "Select") {
            $("#error-category").show()
            $(".category").focus();
            Status = false;
        } else {
            $("#error-category").hide()
        }
        if ($(".date-of-request").val() == "") {
            $("#error-date-of-request").show();
            $(".date-of-request").focus();
            Status = false;
        } else {
            $("#error-date-of-request").hide()
        }
        // if ($(".referral-requestor").val() == "") {
        //     $("#error-referral-requestor").show();
        //     $(".referral-requestor").focus();
        //     Status = false;
        // } else {
        //     $("#error-referral-requestor").hide()
        // }
        if (!this.state.selectedRequestorReferralDropdownOption) {
            $("#error-RequestorReferral").show()
            Status = false;
        } else {
            $("#error-RequestorReferral").hide()
        }
        {
            this.state.RequestorReferralOthers == true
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
            $(".request_status").focus();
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
                $(".job_seeker_email").focus();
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
                    $("#error-job_seeker_contact").show();
                    $(".job_seeker_contact").focus();
                    Status = false
                }
            } else if (number.startsWith("0") == true) {
                if (number.length == "10" || number.length == 10 || number.length == "9" || number.length == 9) {
                    $("#error-job_seeker_contact").hide()
                } else {
                    $("#error-job_seeker_contact").show()
                    $(".job_seeker_contact").focus();
                    Status = false
                }
            } else {
                if (number.length == "9" || number.length == 9) {
                    $("#error-job_seeker_contact").hide()
                } else {
                    $("#error-job_seeker_contact").show()
                    $(".job_seeker_contact").focus();
                    Status = false
                }
            }

        }


        /// EmiratesID:$(".job_seeker_emirates_id_no").val(),
        //          Age:$(".job_seeker_age").val()

        // if ($(".job_seeker_emirates_id_no").val() != "") {
        //     $("#error-job_seeker_emirates_id_no").hide();

        // } else {
        //     $("#error-job_seeker_emirates_id_no").show();
        //     $(".job_seeker_emirates_id_no").focus();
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
        //     $("#error-job_seeker_age").show();
        //     $(".job_seeker_age").focus();
        //     Status = false;
        // } else {
        //     $("#error-job_seeker_age").hide()
        // }






        return Status;

    }

    public Formvalidation_compaint() {
        var Status = true;
        if ($("#nameofentity").val() == "") {
            $("#error-entity-of-name").show();
            $("#nameofentity").focus()
            Status = false;
        } else {
            $("#error-entity-of-name").hide()
        }


        if (!this.state.selecteddepartmentDropdownOption) {
            $("#error-department").show();
            $("#nameofentity").focus()
            Status = false;
        } else {
            $("#error-department").hide()
        }

        if (!this.state.selectedEntityTypeDropdownOption) {
            $("#error-entity-type").show()
            $("#nameofentity").focus()
            Status = false;
        } else {
            $("#error-entity-type").hide()
        }


        if ($("#emaployeename").val() == "") {
            $("#error-employee-name").show();
            $("#emaployeename").focus()
            Status = false;
        } else {
            $("#error-employee-name").hide()
        }

        if ($("#emaployeeEmail").val() == "") {
            $("#error-employee-email").show();
            $("#emaployeeEmail").focus()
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
                    $(".complaint_contact").focus()
                    Status = false
                }
            } else if (number.startsWith("0") == true) {
                if (number.length == "10" || number.length == 10 || number.length == "9" || number.length == 9) {
                    $("#error-format-complaint_contact").hide()
                } else {
                    $("#error-format-complaint_contact").show()
                    $(".complaint_contact").focus()
                    Status = false
                }
            } else {
                if (number.length == "9" || number.length == 9) {
                    $("#error-format-complaint_contact").hide()
                } else {
                    $("#error-format-complaint_contact").show()
                    $(".complaint_contact").focus()
                    Status = false
                }
            }

        }


        if (this.state.selectedLevelOneDropdownOption == "" || this.state.selectedLevelOneDropdownOption == "Select") {
            $("#error-level1").show()
            $(".complaint_contact").focus()
            Status = false;
        } else {
            $("#error-level1").hide()
        }
        if (this.state.selectedLevelTwoDropdownOption == "" ||

            this.state.selectedLevelTwoDropdownOption == "Select"
        ) {
            $("#error-level2").show();
            $(".complaint_contact").focus()
            Status = false;
        } else {
            $("#error-level2").hide()
        }
        if (this.state.selectedLevelThreeDropdownOption == "" ||

            this.state.selectedLevelThreeDropdownOption == "Select"
        ) {
            $("#error-level3").show()
            $(".complaint_contact").focus()
            Status = false;
        } else {
            $("#error-level3").hide()


        }



        if ($(".complaint_name").val() == "") {
            $("#error-complaint_name").show();
            $(".complaint_name").focus()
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
            $("#error-complaint_contact").show();
            $(".complaint_contact").focus()
            Status = false;
        } else {
            $("#error-complaint_contact").hide()
        }

        if ($(".complaint_requestdate").val() == "") {
            $("#error-complaint_requestdate").show()
            $(".complaint_requestdate").focus()
            Status = false;
        } else {
            $("#error-complaint_requestdate").hide()
        }


        if ($(".numberofcells").val() == "Select") {
            $("#error-numberofcells").show()
            $(".numberofcells").focus()
            Status = false;
        } else {
            $("#error-numberofcells").hide()
        }

        if ($(".complaint_request_status").val() == "") {
            $("#error-complaint_request_status").show()
            $(".complaint_request_status").focus()
            Status = false;
        } else {
            $("#error-request_Status").hide()
        }
        if ($(".Qualification").val() == "") {
            $("#error-Qualification").show()
            $(".Qualification").focus()
            Status = false;
        } else {
            $("#error-Qualification").hide()
        }
        // if ($(".CompanyName").val() == "") {
        //     $("#error-CompanyName").show()
        //     $(".CompanyName").focus()
        //     Status = false;
        // } else {
        //     $("#error-CompanyName").hide()
        // }

        // if ($(".EmploymentDate").val() == "") {
        //     $("#error-EmploymentDate").show()
        //     $(".EmploymentDate").focus()
        //     Status = false;
        // } else {
        //     $("#error-EmploymentDate").hide()
        // }
        // if ($(".Jobtitle").val() == "") {
        //     $("#error-Jobtitle").show()
        //     $(".Jobtitle").focus()
        //     Status = false;
        // } else {
        //     $("#error-Jobtitle").hide()
        // }
        // if ($(".SectionName").val() == "") {
        //     $("#error-SectionName").show()
        //     $(".SectionName").focus()
        //     Status = false;
        // } else {
        //     $("#error-SectionName").hide()
        // }
        // if ($(".Placeofwork").val() == "") {
        //     $("#error-Placeofwork").show()
        //     $(".Placeofwork").focus()
        //     Status = false;
        // } else {
        //     $("#error-Placeofwork").hide()
        // }
        // if ($(".complaint_emirates_id_no").val() != "") {
        //     $("#error-complaint_emirates_id_no").hide();

        // } else {
        //     $("#error-complaint_emirates_id_no").show();
        //     $(".complaint_emirates_id_no").focus()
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
                        $(".complaint_emirates_id_no").focus()
                        $("#error-emirates-id-format").show();

                    }
                } else {
                    Status = false
                    $(".complaint_emirates_id_no").focus()
                    $("#error-emirates-id-format").show();
                }
            } else {

                Status = false
                $(".complaint_emirates_id_no").focus()
                $("#error-emirates-id-format").show();
            }
        }
        // if ($(".complaint_age").val() == "Select") {
        //     $("#error-complaint_age").show()
        //     $(".complaint_age").focus()
        //     Status = false;
        // } else {
        //     $("#error-complaint_age").hide()
        // }
        return Status;
    }
    private async _getListAllitems() {
        let userDetails = await this._getCurrentLoggedInUser();


        let FetchProjectDetails = [];

        await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items.filter(`EmailAddress eq '${this.state.EmailAddress}'`)

            .orderBy("Created", false).select("*", "RequestID", "EmailAddress")

            .getAll().then(async (itemsSort: any[]) => {
                var RequestID = []
                if (itemsSort.length != 0) {
                    itemsSort.map((item: any) => {
                        RequestID.push(item.RequestID)
                    })
                    var PushedItem = `${this.state.EmailAddress} - ${RequestID.join(", ")}`

                    if (AllItemss.indexOf(PushedItem) === -1) {
                        $("#filtered_items").append(` 
                 <li data-requestid="${RequestID.join(",")}">
                 <a href="#">
       <span> ${this.state.EmailAddress} - ${RequestID.join(", ")}</span>
       <img className="delete-item" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/delete_icon.svg" />
           </a>
      </li>`)
                        $("#search_SEO_input").val("")
                        AllItemss.push(PushedItem)
                    } else {
                        swal({
                            title: "Email already added!",
                            icon: "error",
                            buttons: [false],
                            timer: 3000
                        })
                    }

                }


                this.setState({
                    AllItems: itemsSort
                });

            }).then(() => {
                // Attach delete event listener after the DOM has been updated
                this._attachDeleteEvent();
            });

    }
    public getAllEmailsfromList() {
        newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items.getAll().then((items) => {
            if (items.length != 0) {
                var uniqueEmail: string[] = [];
                var Emails: { value: string; label: string }[] = [];

                // Loop through the items and push only valid email addresses
                for (var i = 0; i < items.length; i++) {
                    if (items[i].EmailAddress && uniqueEmail.indexOf(items[i].EmailAddress) === -1) {
                        uniqueEmail.push(items[i].EmailAddress);
                    }
                }

                // Convert unique emails into options for the dropdown
                for (var k = 0; k < uniqueEmail.length; k++) {
                    Emails.push({ value: uniqueEmail[k], label: uniqueEmail[k] });
                }

                // Update the state with the filtered email options
                this.setState({ Alloption: Emails });
            }
        });
    }

    public getEmailNamefromDropdown = (selectedoptionvalue: { value: any; }) => {
        if (selectedoptionvalue != null) {
            var selectedvalue = selectedoptionvalue.value;
            console.log("Selected Email :", selectedvalue);
            this.setState({
                EmailAddress: selectedvalue
            })
            this._getListAllitems()
        }
        else {

        }

    }
    public _attachDeleteEvent() {
        $(document).on('click', '.delete-item', (event) => {
            event.preventDefault();

            // Get the request ID from the data attribute
            const requestId = $(event.currentTarget).closest('li').data('requestid');

            // Remove the item from AllItemss array
            const itemToDelete = `${this.state.EmailAddress} - ${requestId}`;
            const index = AllItemss.indexOf(itemToDelete);
            if (index > -1) {
                AllItemss.splice(index, 1); // Remove the item from the array
            }

            // Remove the item from the DOM
            $(event.currentTarget).closest('li').remove();
        });
    }
    public FormvalidationSgo() {
        var Status = true;
        if ($("#nameofentity").val() == "") {
            $("#error-entity-of-name").show();
            $("#nameofentity").focus()
            Status = false;
        } else {
            $("#error-entity-of-name").hide()
        }


        if (!this.state.selecteddepartmentDropdownOption) {
            $("#error-department").show();
            $("#nameofentity").focus()
            Status = false;
        } else {
            $("#error-department").hide()
        }

        if (!this.state.selectedEntityTypeDropdownOption) {
            $("#error-entity-type").show()
            $("#nameofentity").focus()
            Status = false;
        } else {
            $("#error-entity-type").hide()
        }


        if ($("#emaployeename").val() == "") {
            $("#error-employee-name").show();
            $("#emaployeename").focus()
            Status = false;
        } else {
            $("#error-employee-name").hide()
        }

        if ($("#emaployeeEmail").val() == "") {
            $("#error-employee-email").show();
            $("#emaployeeEmail").focus()
            Status = false;
        } else {
            $("#error-employee-email").hide()
        }
        if (this.state.Sgospeech == true) {

            if (!this.state.selectedReceiptDropdownOption) {
                $("#error-Receiptmethod").show()
                Status = false;
            } else {
                $("#error-Receiptmethod").hide()
            }
        }
        if (this.state.selectedLevelOneDropdownOption == "" || this.state.selectedLevelOneDropdownOption == "Select") {
            $("#error-level1").show();
            $("#emaployeeEmail").focus();
            Status = false;
        } else {
            $("#error-level1").hide()
        }
        if (this.state.selectedLevelTwoDropdownOption == "" ||

            this.state.selectedLevelTwoDropdownOption == "Select"
        ) {
            $("#error-level2").show();
            $("#emaployeeEmail").focus();
            Status = false;
        } else {
            $("#error-level2").hide()
        }
        if ($(".date-of-Received").val() == "") {
            $("#error-date-of-Received").show();
            $(".date-of-Received").focus();
            Status = false;
        } else {
            $("#error-date-of-Received").hide()
        }
        if ($(".LetterNumber").val() == "") {
            $("#error-LetterNumber").show()
            Status = false;
        } else {
            $("#error-LetterNumber").hide()
        }
        if ($("#Subject").val() == "") {
            $("#error-Subject").show()
            Status = false;
        } else {
            $("#error-Subject").hide()
        }
        if ($("#Sender").val() == "") {
            $("#error-Sender").show()
            Status = false;
        } else {
            $("#error-Sender").hide()
        }
        if ($("#Concerned").val() == "") {
            $("#error-Concerned").show()
            Status = false;
        } else {
            $("#error-Concerned").hide()
        }
        if ($("#PointContact").val() == "") {
            $("#error-PointContact").show()
            Status = false;
        } else {
            $("#error-PointContact").hide()
        }
        if ($("#concerneddepartment").val() == "") {
            $("#error-concerneddepartment").show()
            Status = false;
        } else {
            $("#error-concerneddepartment").hide()
        }
        if ($("#Council").val() == "") {
            $("#error-Council").show()
            Status = false;
        } else {
            $("#error-Council").hide()
        }
        if (!this.state.selectedOrientationDropdownOption) {
            $("#error-Orientation").show()
            Status = false;
        } else {
            $("#error-Orientation").hide()
        }
        // if ($(".DeliveryDate").val() == "") {
        //     $("#error-DeliveryDate").show();
        //     $(".DeliveryDate").focus();
        //     Status = false;
        // } else {
        //     $("#error-DeliveryDate").hide()
        // }
        if (!this.state.selectedStatusDropdownOption) {
            $("#error-Sgoemailstatus").show()
            Status = false;
        } else {
            $("#error-Sgoemailstatus").hide()
        }
        if (this.state.Sgoofspeech == true) {
            if (!this.state.selecteddeliverymethodDropdownOption) {
                $("#error-Deliverymethod").show()
                Status = false;
            } else {
                $("#error-Deliverymethod").hide()
            }
        }
        if (this.state.Sgoofspeech == true) {
            if ($(".of-DispatchDate").val() == "") {
                $("#error-of-DispatchDate").show()
                Status = false;
            } else {
                $("#error-of-DispatchDate").hide()
            }
        }
        if (this.state.Sgoofspeech == true) {

            if ($("#Address").val() == "") {
                $("#error-Address").show()
                Status = false;
            } else {
                $("#error-Address").hide()
            }
        }
        // if (this.state.Sgoemail == true || this.state.Sgoofemail == true || this.state.Sgospeech == true || this.state.Sgoofspeech == true) {

        //     if ($("#search_SEO_input").val() != "") {

        //         var mailformat = /^\w+([\.-]?\w+)*@\w+([\.-]?\w+)*(\.\w{2,3})+$/;
        //         if (($(".email-address") as any).val().match(mailformat)) {
        //             $("#error-format-email-search").hide();

        //         }
        //         else {
        //             $("#error-format-email-search").show();
        //             Status = false;
        //         }


        //     }
        // }
        // if ($(".Expected-Date").val() == "") {
        //     $("#error-Expectedresponse").show()
        //     Status = false;
        // } else {
        //     $("#error-Expectedresponse").hide()
        // }
        if ($(".email-of-received").val() == "") {
            $("#error-email-of-received").show();
            $(".email-of-received").focus();
            Status = false;
        } else {
            $("#error-email-of-received").hide()
        }
        if ($("#SubjectEmail").val() == "") {
            $("#error-SubjectEmail").show()
            Status = false;
        } else {
            $("#error-SubjectEmail").hide()
        }
        if ($("#Email").val() == "") {
            $("#error-email").show()
            Status = false;
        } else {
            $("#error-email").hide()
        }
        if (this.state.Sgoemail == true || this.state.Sgoofemail == true) {
            if ($("#EmailContained").val() == "") {
                $("#error-email").show()
                Status = false;
            } else {
                $("#error-email").hide()
            }
        }
        if (this.state.Sgoemail == true || this.state.Sgoofemail == true) {

            if ($(".email-address").val() != "") {

                var mailformat = /^\w+([\.-]?\w+)*@\w+([\.-]?\w+)*(\.\w{2,3})+$/;
                if (($(".email-address") as any).val().match(mailformat)) {
                    $("#error-format-email-address").hide();

                }
                else {
                    $("#error-format-email-address").show();
                    Status = false;
                }


            }
        }
        if ($("#SenderEmail").val() == "") {
            $("#error-SenderEmail").show()
            Status = false;
        } else {
            $("#error-SenderEmail").hide()
        }
        return Status;
    }

    public async saveData1() {
        await this.Add_dynamic_permission().then(async () => {

            let validation = this.FormvalidationSgo();
            if (validation) {
                var date = moment().format("DDMMYYYY")
                var date2 = moment().format("hhmmss")
                var randomnumber = Math.floor(Math.random() * (9999 - 1000 + 1) + 1000)
                var reqid = `REQ_${date}_${date2}_${randomnumber}`;

                this.setState({
                    requestid: reqid
                })
                setTimeout(async () => {

                    await this.SavelistDataSgo()
                }, 500);

            }
        })
    }
    public async SavelistDataSgo() {

        var Email_Array = []
        var Email_Array_internal = []
        var Final_Join_emailid;
        var Final_join_internal_email = ""
        try {


            swal({
                // title: "Are you sure?",
                text: "Please wait and do not refresh the page",
                // icon: "warning",
                button: false,
                closeOnClickOutside: false,
            } as any)
            // .then((result) => {
            /* Read more about isConfirmed, isDenied below */
            // if (result.isConfirmed) {
            // Swal.fire({
            //     title: 'Please wait!',
            //     // text: 'Comparing Received Offers',
            //     imageUrl: 'https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/Reporting%20submission%20form/SiteAssets/IMAGES/img/loader.gif',
            //     showConfirmButton: false,
            //     allowEscapeKey: false,
            //     allowEnterKey: false,
            //     allowOutsideClick: false
            //     //  timer: 0,
            // })
            var letternumber = $(".LetterNumber").val();
            var subject = $("#Subject").val();
            var sender = $("#Sender").val();
            var concernedperson = $("#Concerned").val();
            var pointcontact = $("#PointContact").val();
            var concerneddepartment = $("#concerneddepartment").val();
            var council = $("#Council").val();
            var receiveddateemail = $(".email-of-received").val();
            var subjectemail = $("#SubjectEmail").val();
            // var approverIds;
            // if (SgoApproverId.length == 1) {
            //     approverIds = SgoApproverId[0]
            // } else {
            //     approverIds = { "results": SgoApproverId };
            // }
            var approverIds = { "results": SgoApproverId };

            var Receiveddate = $(".date-of-Received").val();
            var deliverydate = $(".DeliveryDate").val();
            var emailcontained = $("#EmailContained").val();
            var senderemail = $("#SenderEmail").val();
            var comments = $("#comments").val();
            var expectedDate = $(".Expected-Date").val();
            var dispatchDate = $(".of-DispatchDate").val();
            await newweb.lists.getByTitle("Legal Department Requestor Information Transaction")

                // newweb.lists.getByTitle("Requestor Information Transaction")
                .items.add({

                    SubmissionType: "English",
                    EntityType: this.state.selectedEntityTypeDropdownOption,
                    NameOfEntity: $("#nameofentity").val(),
                    EmployeeName: $("#emaployeename").val(),
                    EmployeeEmail: $("#emaployeeEmail").val(),
                    Department: this.state.selecteddepartmentDropdownOption,
                    Level1En: this.state.selectedLevelOneDropdownOption,
                    Level2En: this.state.selectedLevelTwoDropdownOption,
                    Level1: this.state.selectedLevelOneDropdownvalue,
                    Level2: this.state.selectedLevelTwoDropdownvalue,
                    Receiptmethod: this.state.selectedReceiptDropdownOption,
                    Position: this.state.Currentposition,
                    RequestID: this.state.requestid,
                    ProcessorId: approverIds,
                    ApproversId: approverIds,
                    ReceivedDate: moment(Receiveddate).format("MMM/DD/YYYY"),
                    LetterNumber: letternumber,
                    Subject: subject,
                    Sender: sender,
                    ConcernedPerson: concernedperson,
                    PointofContact: pointcontact,
                    Concerneddepartment: concerneddepartment,
                    PointofContactCouncil: council,
                    Orientation: this.state.selectedOrientationDropdownOption,
                    DeliveryDate: moment(deliverydate).format("MMM/DD/YYYY"),

                    SgoStatus: this.state.selectedStatusDropdownOption,
                    EmailAddress: emailcontained,

                    SubmisisonDate: '' + moment().format("MMM/DD/YYYY H:mm") + '',
                    // EmailAssociate: AllItemss.join(";") + (AllItemss.length ? ";" : ""),
                    EmailAssociate: AllItemss.join(";"),

                    WorkFlowStatus: "Completed",
                    // ReceivedEmailDate: receiveddateemail,
                    // SubjectEmail: subjectemail,
                    // SenderContainedEmail: senderemail,
                    Deliverymethod: this.state.selecteddeliverymethodDropdownOption,
                    DispatchDate: moment(dispatchDate).format("MMM/DD/YYYY"),
                    Address: $("#Address").val(),
                    ExpectedResponseDate: moment(expectedDate).format("MMM/DD/YYYY"),
                    // LetterNumberOf:$("#of-LetterNumber").val(),
                    // PartnershipApproveName
                    Status: "منجز",
                    InitatorComments: comments,

                }).then(async () => {

                    await this.AddHistorySgo("منجز");


                    await this.UploadSgo();
                    console.log("done");
                    // this.RenameAttachments();
                }).then(async () => {
                    await this.RemovePermission().then(() => {

                        // Swal.fire({ title: 'Submitted Successfully!', icon: 'success' })
                        swal({
                            title: "Request has been successfully submitted",
                            icon: "success",
                            buttons: [false],
                            timer: 3000
                        })
                            .then(() => {



                                location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"

                            })

                    })
                })
            // } else if (result.isDismissed) {
            //     Swal.fire('Changes are not saved', '', 'info')
            // }
            // })

        }
        catch (e) {
            console.error(e);
            this.ErrorLog(e, "savelistdate4");

        }
    }
    private async AddHistorySgo(status: string) {
        const approverIds = { "results": this.state.Sgoapprover };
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
                ApproverLevel: 'Approver'
            })
    }
    public FormvalidationItdept() {
        var Status = true;
        $("#att-doc").hide()
        if ($("#nameofentity").val() == "") {
            $("#error-entity-of-name").show();
            $("#nameofentity").focus()
            Status = false;
        } else {
            $("#error-entity-of-name").hide()
        }


        if (!this.state.selecteddepartmentDropdownOption) {
            $("#error-department").show();
            $("#nameofentity").focus()
            Status = false;
        } else {
            $("#error-department").hide()
        }

        if (!this.state.selectedEntityTypeDropdownOption) {
            $("#error-entity-type").show()
            $("#nameofentity").focus()
            Status = false;
        } else {
            $("#error-entity-type").hide()
        }


        if ($("#emaployeename").val() == "") {
            $("#error-employee-name").show();
            $("#emaployeename").focus()
            Status = false;
        } else {
            $("#error-employee-name").hide()
        }

        if ($("#emaployeeEmail").val() == "") {
            $("#error-employee-email").show();
            $("#emaployeeEmail").focus()
            Status = false;
        } else {
            $("#error-employee-email").hide()
        }

        if (this.state.selectedLevelOneDropdownOption == "" || this.state.selectedLevelOneDropdownOption == "Select") {
            $("#error-level1").show();
            $("#emaployeeEmail").focus();
            Status = false;
        } else {
            $("#error-level1").hide()
        }
        if (this.state.selectedLevelTwoDropdownOption == "" ||

            this.state.selectedLevelTwoDropdownOption == "Select"
        ) {
            $("#error-level2").show();
            $("#emaployeeEmail").focus();
            Status = false;
        } else {
            $("#error-level2").hide()
        }






        if (!this.state.selectedImpactDropdownOption) {
            $("#error-Impact").show()
            Status = false;
        } else {
            $("#error-Impact").hide()
        }

        if (!this.state.selectedPriorityDropdownOption) {
            $("#error-Priority").show()
            Status = false;
        } else {
            $("#error-Priority").hide()
        }

        if ($("#deskPhone").val() == "") {
            $("#error-DeskPhone").show()
            Status = false;
        } else {
            $("#error-DeskPhone").hide()
        }

        return Status;
    }
    public async saveDataitdept() {
        await this.Add_dynamic_permission().then(async () => {

            let validation = this.FormvalidationItdept();
            if (validation) {
                var date = moment().format("DDMMYYYY")
                var date2 = moment().format("hhmmss")
                var randomnumber = Math.floor(Math.random() * (9999 - 1000 + 1) + 1000)
                var reqid = `REQ_${date}_${date2}_${randomnumber}`;

                this.setState({
                    requestid: reqid
                })
                // setTimeout(async () => {

                await this.SavelistDataItdept()
                // }, 500);

            }
        })
    }
    public async SavelistDataItdept() {

        var Email_Array = []
        var Email_Array_internal = []
        var Final_Join_emailid;
        var Final_join_internal_email = ""
        try {


            swal({

                text: "Please wait and do not refresh the page!",
                button: false,
                closeOnClickOutside: false,
            } as any)

            var letternumber = $(".LetterNumber").val();
            var subject = $("#Subject").val();
            var sender = $("#Sender").val();
            var concernedperson = $("#Concerned").val();
            var pointcontact = $("#PointContact").val();
            var concerneddepartment = $("#concerneddepartment").val();
            var council = $("#Council").val();
            var receiveddateemail = $(".email-of-received").val();
            var subjectemail = $("#SubjectEmail").val();

            var approverIds = { "results": SgoApproverId };

            var Receiveddate = $(".date-of-Received").val();
            var deliverydate = $(".DeliveryDate").val();
            var emailcontained = $("#EmailContained").val();
            var senderemail = $("#SenderEmail").val();
            var comments = $("#comments").val();
            var expectedDate = $(".Expected-Date").val();
            var dispatchDate = $(".of-DispatchDate").val();
            await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items.add({

                SubmissionType: "English",
                EntityType: this.state.selectedEntityTypeDropdownOption,
                NameOfEntity: $("#nameofentity").val(),
                EmployeeName: $("#emaployeename").val(),
                EmployeeEmail: $("#emaployeeEmail").val(),
                Department: this.state.selecteddepartmentDropdownOption,
                Level1En: this.state.selectedLevelOneDropdownOption,
                Level2En: this.state.selectedLevelTwoDropdownOption,
                Level1: this.state.selectedLevelOneDropdownvalue,
                Level2: this.state.selectedLevelTwoDropdownvalue,
                Position: this.state.Currentposition,
                RequestID: this.state.requestid,
                ProcessorId: approverIds,
                ApproversId: approverIds,
                DeskPhone: $("#deskPhone").val(),
                Impact: this.state.selectedImpactDropdownOption,
                Description: $("#Description").val() != "" ? $("#Description").val() : "-",
                Priority: this.state.selectedPriorityDropdownOption,
                StatusITdept: this.state.statusitdept,
                SubmisisonDate: '' + moment().format("MMM/DD/YYYY H:mm") + '',
                WorkFlowStatus: "Pending With IT Approver",
                Status: "قيد الانتظار",
                InitatorComments: comments,
                PendindWithId: approverIds,
            }).then(async () => {

                await this.AddHistoryitdep("Submitted");
                await this.UploadSgo();

            }).then(async () => {
                await this.RemovePermission().then(() => {
                    swal({
                        title: "Request has been successfully submitted",
                        icon: "success",
                        buttons: [false],
                        timer: 3000
                    }).then(() => {
                        location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"
                    })

                })
            })


        }
        catch (e) {
            console.error(e);
            this.ErrorLog(e, "savelistdate4");

        }
    }
    private async AddHistoryitdep(status: string) {
        const approverIds = { "results": this.state.Sgoapprover };
        var comments = $("#comments").val();

        newweb.lists.getByTitle("Legal Department Work Flow History")
            .items.add({
                RequestID: this.state.requestid,
                ActionTakenOn: moment().format("MMM/DD/YYYY H:mm A"),
                ActionTakenById: this.state.UserId,
                AssignedToId: approverIds,
                Status: "تم التقديم",//submitted
                Comments: comments,
                CurrentPosition: this.state.Currentposition,
                Department: this.state.Department,
                ApproverLevel: 'Initiator'
            })
    }


    public async saveOutreachdata(e) {
        let validation = this.state.Outreach_L3_complaint == false ?
            this.Outreachformvalidation() && this.validate_reports_table() : this.Formvalidation_compaint() && this.validate_call_reports_table()
        try {
            if (validation) {
                swal({
                    text: "Please wait and do not refresh the page!",
                    button: false,
                    closeOnClickOutside: false,
                } as any);
                await this.Add_dynamic_permission();

                var date = moment().format("DDMMYYYY");
                var date2 = moment().format("hhmmss");
                var randomnumber = Math.floor(Math.random() * (9999 - 1000 + 1) + 1000)
                var reqid = `REQ_${date}_${date2}_${randomnumber}`;

                this.setState({
                    requestid: reqid
                })
                const approverIds = { "results": this.state.OutreachApprover };


                if (this.state.Outreach_L3_complaint == false) {


                    await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items.add({

                        SubmissionType: "English",
                        EntityType: this.state.selectedEntityTypeDropdownOption,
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
                        RequestID: this.state.requestid,
                        WorkFlowStatus: "Pending With Etcc Partnership",
                        ProcessorId: approverIds,
                        ApproversId: approverIds,
                        Status: "قيد الانتظار",
                        InitatorComments: $("#comments").val(),
                        PendindWithId: approverIds,
                        DeptTypeOutreach: true,
                        RequestStatus: $(".request_status").val(),
                        DateofRequest: $(".date-of-request").val(),
                        // Requestor: $(".referral-requestor").val(),
                        Requestor: this.state.selectedRequestorReferralDropdownOption,
                        RequestorReferralOthers: $(".ReferralOthers").val(),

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


                    await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items.add({

                        SubmissionType: "English",
                        EntityType: this.state.selectedEntityTypeDropdownOption,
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
                        RequestID: this.state.requestid,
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
                        Complaint_RequestStatus: $(".complaint_request_status").val(),
                        ComplaintQualification: $(".Qualification").val(),
                        ComplaintCompanyName: $(".CompanyName").val(),
                        ComplaintEmploymentDate: $(".EmploymentDate").val(),
                        ComplaintJobtitle: $(".Jobtitle").val(),
                        ComplaintSectionName: $(".SectionName").val(),
                        ComplaintPlaceofwork: $(".Placeofwork").val(),
                        ComplaintStatusReport: $(".StatusReport").val(),


                    }).then(async () => {
                        await this.Upload_photos()
                    })

                }


            }
        }
        catch (e) {
            console.error(e);
            this.ErrorLog(e, "saveoutreachdata");
        }
    }

    public async Upload_photos() {
        try {
            const result = await this.createYearMonthFolders();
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
            this.ErrorLog(error, "uploadphoto");

        }
    }

    public async Upload_complaintattachment() {
        try {
            const result = await this.createYearMonthFolders();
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
            this.ErrorLog(error, "Upload_complaintattachment");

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
            ////(moment(dates).format("DD/MM/YYYY hh:mm:ss,A"), text);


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
                    /// for complaint 21/5/2024;
                    this.call_add_Reports(this.state.requestid);
                    //this.SuccessfullySubmitted()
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


    public async SuccessfullySubmitted() {
        await this.RemovePermission()
        swal({
            title: 'Submitted Successfully!',
            icon: "success",
            buttons: [false],
            timer: 1500
        }).then(() => {
            location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"
        })
    }


    public async saveData() {


        await this.Add_dynamic_permission().then(async () => {

            let validation = this.Formvalidation();
            if (validation) {
                //await this.GenerateRequestId();
                var date = moment().format("DDMMYYYY")
                var date2 = moment().format("hhmmss")
                var randomnumber = Math.floor(Math.random() * (9999 - 1000 + 1) + 1000)
                var reqid = `REQ_${date}_${date2}_${randomnumber}`;

                this.setState({
                    requestid: reqid
                })
                setTimeout(async () => {

                    await this.SavelistData()
                }, 500);

            }
        })
    }

    public async ErrorLog(error, functionname) {
        await newweb.lists.getByTitle("Error Log Wf3").items.add({

            // FileName:"ServiceProvider",
            // LineNumber:"26",
            Error: error.message,
            FunctionName: functionname,

        })
    }

    // save fun

    public async SavelistData() {
        // await this.Formvalidation();
        await this.GetWFApprovers().then(() => {
            try {
                swal({
                    text: "Please wait and do not refresh the page!",
                    button: false,
                    closeOnClickOutside: false,
                } as any);
                const approverIds = { "results": this.state.L1_UserIds };
                const ApproverIds = { "results": this.state.ApproverIds };

                var comments = $("#comments").val();

                newweb.lists.getByTitle("Legal Department Requestor Information Transaction")

                    // newweb.lists.getByTitle("Requestor Information Transaction")
                    .items.add({
                        SubmissionType: "English",
                        EntityType: this.state.selectedEntityTypeDropdownOption,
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
                        RequestID: this.state.requestid,
                        WorkFlowStatus: "تم التقديم",
                        ProcessorId: approverIds,
                        ApproversId: ApproverIds,
                        // Status: "Pending",
                        Status: "قيد الانتظار",
                        InitatorComments: comments,
                        PendindWithId: approverIds

                    }).then(async () => {
                        await this.AddHistory("تم التقديم");

                        await this.Upload();

                    }).then(async () => {

                        swal({
                            title: 'Submitted Successfully!',
                            icon: "success",
                            buttons: [false],
                            timer: 1500
                        })
                            .then(() => {

                                if (!this.state.IsLegalEtccwfthreeEnglishLoaded) {
                                    this.setState({ IsLegalEtccNewFormEnglishLoaded: false });
                                    this.setState({ IsLegalEtccwfthreeEnglishLoaded: true });
                                }

                            })


                    })


            }
            catch (e) {
                console.error(e);
                this.ErrorLog(e, "savedata");
            }

        })

    }

    private async AddHistory(status: string) {
        const approverIds = { "results": this.state.L1_UserIds };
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

    public async folderpath() {

        const currentDate = new Date();
        newweb.lists.getByTitle("Legal Department FolderPath")


            // newweb.lists.getByTitle("Requestor Information Transaction")
            .items.add({
                Title: "Initiated",
                Level1: this.state.selectedLevelOneDropdownOption,
                Level2: this.state.selectedLevelTwoDropdownOption,
                Level3: this.state.selectedLevelThreeDropdownOption,
                RequestID: this.state.requestid,
                CurrentYear: moment().format('YYYY'),
                CurrentMonth: moment().format('MMM'),

            })

    }


    // get image fun from list 

    public GetStaticlogo() {
        var reacthandler = this;
        $.ajax({
            url: `https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/_api/web/lists/getbytitle('Legal Department Logo Master')/items?$select=SiteLogo,ID&$top=1&$orderby=Created desc`,

            // url: `https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/_api/web/lists/getbytitle('Logo Master')/items?$select=SiteLogo,ID&$top=1&$orderby=Created desc`,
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
                        };
                    }

                }


            },
            error: function (jqXHR, textStatus, errorThrown) {
            }
        });

    }

    public GotoDashboard(e) {
        location.reload()
    }


    public ShowUserDetailBlock() {
        $(".user-profile-details").show()
    }

    public CloseUserDetailsBlock() {
        $(".user-profile-details").hide()
    }




    // dropdown fun 
    private entitytypeChangeEvent = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedEntityTypeDropdownOption: option.key.toString() })


            if (option.key.toString() == "Internal") {
                $("#emaployeename").val(this.state.Name);
                $("#emaployeeEmail").val(this.state.EmailId);
                $("#emaployeename").prop('disabled', true);
                $("#emaployeeEmail").prop('disabled', true);
                // $("#req-5").val(this.state.UserDept);
                // $("#req-5").prop("", true);
                console.log(GlobalDept);
                
                $("#nameofentity").val(GlobalDept)

            } else {
                $("#nameofentity").val("")

                $("#emaployeename").val("");
                $("#emaployeeEmail").val("");

                $("#emaployeename").prop('disabled', false);
                $("#emaployeeEmail").prop('disabled', false);
                // $("#req-5").val("");
                // $("#req-5").prop("", false);

            }

        }

    };
    private ondepeDropdownChange = async (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): Promise<void> => {
        if (option) {
            this.setState({ UserDept: parseInt(option.key.toString()) })
            setTimeout(() => {
                this.setState({
                    selecteddepartmentDropdownOption: option.text.toString(),
                    selecteddepartmentDropdownOptionValve: parseInt(option.key.toString()),
                    // selectedLevelOneDropdownvalue :"",
                    // selectedLevelTwoDropdownvalue:"",
                    // selectedLevelThreeDropdownvalue:""
                    LevelOneDropdownOptions: [],
                    LevelTwoDropdownOptions: [],
                    LevelThreeDropdownOptions: [],
                });
            }, 1000);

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
            if (option.text == "SGO" || option.text == "إس جي و") {
                setTimeout(async () => {

                    await this.GetSgoApprover()
                }, 1000);
                this.setState({
                    Sgodept: true
                })


            } else {
                this.setState({
                    Sgodept: false
                })
            }
            if (option.text == "IT" || option.text == "تكنولوجيا المعلومات") {
                setTimeout(async () => {

                    await this.GetSgoApprover()
                }, 1000);
                this.setState({
                    Itdept: true
                })


            } else {
                this.setState({
                    Itdept: false
                })
            }
            setTimeout(() => {

                this.fetchLeveloneDropdownValues(option.key);
            }, 1000);
            if (option.text.toString() == "IT") {
                this.setState({ statusitdept: "Open" });

            } else {
                this.setState({ statusitdept: "" });
            }
        }
    };
    public async GetSgoApprover() {

        SgoApproverId = [];

        return await newweb.lists.getByTitle("Legal Department Approver Master").
            items.select("ID", "ApproverName/Title", "ApproverName/ID", "DepartmentId", "Department/Title").expand("ApproverName", "Department").get()
            .then((items: any) => {
                if (items.length != 0) {


                    console.log(this.state.selecteddepartmentDropdownOption);
                    items.map((item: any) => {

                        if (item.DepartmentId == this.state.selecteddepartmentDropdownOptionValve) {

                            item.ApproverName.forEach(element => {
                                SgoApproverId.push(element.ID)
                            });

                        }
                    })

                    this.setState({ Sgoapprover: SgoApproverId })
                    console.log(SgoApproverId);
                }
            })


    }
    public async GetOutreachApprover() {
        var Etccpartnership: any = []
        var OutreachPartnerUserID = []
        const outreachapprover: any = await newweb.lists.getByTitle("OutreachPartnerUser").items.select("UserName/Title", "UserName/Id", "Name/Title", "Name/Id").orderBy('Created', false).top(1).expand("UserName", "Name").getAll();
        if (outreachapprover.length != 0) {

            outreachapprover.forEach(item => {
                item.Name.forEach(element => {
                    OutreachPartnerUserID.push(element.Id);
                    Etccpartnership.push(element.Id);
                });
            })
            console.log(OutreachPartnerUserID);

            // for (var i = 0; OutreachPartnerUserID.length; i++) {
            //     Etccpartnership.push(OutreachPartnerUserID[i])
            // }

            this.setState({
                OutreachApprover: Etccpartnership
            })
        }
    }
    private fetchLeveloneDropdownValues = async (selectedOption: any): Promise<void> => {

        let viewingNumer: string = "";
        let groups = await this.GetGroup();

        for (let j = 0; j < groups.length; j++) {

            groups[j].Emails.forEach(element => {

                if (element.Id == this.state.UserId) {
                    viewingNumer = groups[j].Viewingnumber;
                }

            });

        };


        newweb.lists.getByTitle("Legal Department Request Type Master").items
            .filter(`DepartmentId eq '${selectedOption}'`).select("Level1", "Level1En")
            .getAll().then((items: any[]) => {
                var DuplicateArr: any = [];
                for (var k = 0; k < items.length; k++) {
                    if (DuplicateArr.indexOf(items[k].Level1.trim()) !== -1) {
                        //Value Present
                    } else {
                        // DuplicateArr.push(results[k].Level1.trim());
                        DuplicateArr.push({
                            Arabic: items[k].Level1.trim(),
                            English: items[k].Level1En.trim()
                        });

                    }

                }
                const uniqueValues = [];
                DuplicateArr.forEach(function (employee) {
                    if (uniqueValues.map(emp => emp.English).indexOf(employee.English) === -1) {
                        uniqueValues.push({
                            Arabic: employee.Arabic,
                            English: employee.English
                        });
                    }
                });


                let levels = viewingNumer.split('\n');
                //(levels);

                var levelOneValues: any[] = [];
                uniqueValues.forEach(item => {
                    //(item.English);
                    var ArabicWord = item.Arabic
                    var EnglishWord = item.English

                    levels.forEach(element => {
                        console.log(element+"-"+item.Arabic);
                        
                        if (ArabicWord.trim() == element.trim()) {

                            levelOneValues.push({
                                key: EnglishWord,//english word
                                text: EnglishWord, // arabic
                                title: EnglishWord // arabic

                            });

                        }
                    })
                });
                const options: IDropdownOption[] = levelOneValues;

                const optionsWithSelect = [...options]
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

            });

        // Fetch data for the third dropdown based on the selected option of the first dropdown

    };

    private onLevelOneDropdownChange = (
        event: React.FormEvent<HTMLDivElement>, option?: IDropdownOption): void => {
        if (option) {
            this.setState({
                selectedLevelOneDropdownOption: option.text.toString(),
                selectedLevelOneDropdownvalue: option.key.toString()
            });
            Category = option.key.toString()

            // this.fetchLevelTwoDropdownValues(option.key.toString(), this.state.selecteddepartmentDropdownOptionValve);

            this.fetchLevelTwoDropdownValues(Category, this.state.selecteddepartmentDropdownOptionValve);
        }
    };

    private fetchLevelTwoDropdownValues = (selectedOption: string, departmentvalve: number): void => {
        // Fetch data for the second dropdown based on the selected option of the first dropdown
        // var DuplicateArr: any = [];
        //   .items.filter(`Level1 eq ${selectedOption}`)
        debugger
        var DuplicateArr: any = [];

        newweb.lists
            // .getByTitle("Request Type Master")
            .getByTitle("Legal Department Request Type Master").items.filter(`Level1En eq '${selectedOption}' and DepartmentId eq '${departmentvalve}'`).select("Level2", "Level2En")
            .getAll().then((items: any[]) => {


                for (var k = 0; k < items.length; k++) {
                    if (DuplicateArr.indexOf(items[k].Level2.trim()) !== -1) {
                        //Value Present
                    } else {
                        // DuplicateArr.push(results[k].Level3.trim());
                        // DuplicateArr.push({ Arabic: items[k].Level2.trim(), English: items[k].Level2En.trim() });
                        DuplicateArr.push({ Arabic: items[k].Level2.trim(), English: items[k].Level2En.trim() });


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
            });

        // Fetch data for the third dropdown based on the selected option of the first dropdown

    };
    private onLevelTwoDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({
                selectedLevelTwoDropdownOption: option.text.toString(),
                selectedLevelTwoDropdownvalue: option.key.toString()
            });
            setTimeout(async () => {
                await this.Getsgovalue();

            }, 1000);
            {
                this.state.Sgodept == false &&

                    this.fetchLevelThreeDropdownValues(option.key.toString(),
                        this.state.selecteddepartmentDropdownOptionValve);
            }
        }
    };

    public Getsgovalue() {


        if ((this.state.selectedLevelOneDropdownvalue == "Contained" && this.state.selectedLevelTwoDropdownvalue == "speech")
            || (this.state.selectedLevelOneDropdownvalue == "الوارد" && this.state.selectedLevelTwoDropdownvalue == "خطاب")) {
            this.setState({
                Sgospeech: true
            })
        } else {
            this.setState({
                Sgospeech: false
            })
        }

        if ((this.state.selectedLevelOneDropdownvalue == "Contained" && this.state.selectedLevelTwoDropdownvalue == "Email")
            || (this.state.selectedLevelOneDropdownvalue == "الوارد" && this.state.selectedLevelTwoDropdownvalue == "بريد الكتروني"
            )) {
            this.setState({
                Sgoemail: true
            })
        } else {
            this.setState({
                Sgoemail: false
            })
        }
        if ((this.state.selectedLevelOneDropdownvalue == "Of" && this.state.selectedLevelTwoDropdownvalue == "speech")
            || (this.state.selectedLevelOneDropdownvalue == "الصادر" && this.state.selectedLevelTwoDropdownvalue == "خطاب"
            )) {
            this.setState({
                Sgoofspeech: true
            })
        } else {
            this.setState({
                Sgoofspeech: false
            })
        }
        if ((this.state.selectedLevelOneDropdownvalue == "Of" && this.state.selectedLevelTwoDropdownvalue == "Email")
            || (this.state.selectedLevelOneDropdownvalue == "الصادر" && this.state.selectedLevelTwoDropdownvalue == "بريد الكتروني"
            )) {
            this.setState({
                Sgoofemail: true
            })
        } else {
            this.setState({
                Sgoofemail: false
            })
        }
    }
    private fetchLevelThreeDropdownValues = async (selectedOption: string, departmentvalve: number): Promise<void> => {
        var DuplicateArr: any = [];


        // Fetch data for the second dropdown based on the selected option of the first dropdown
        await newweb.lists.getByTitle("Legal Department Request Type Master").items.filter(`Level2En eq '${selectedOption}' and Level1En eq '${Category}' and DepartmentId eq ${departmentvalve}'`).select("Level3", "Level3En")
            .getAll()
            .then((results: any[]) => {

                if (results.length != 0) {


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
            this.setState({
                selectedLevelThreeDropdownOption: option.text.toString(),
                selectedLevelThreeDropdownvalue: option.key.toString()
            });

            if (option.text == "Complaint" || option.text == "شكوى") {
                this.setState({
                    Outreach_L3_complaint: true,
                    Outreach_L3_Report: false,
                })
            } else {

                if (option.text == "Report" || option.text == "تقرير") {
                    this.setState({
                        Outreach_L3_Report: true,
                        Outreach_L3_complaint: false,
                    })
                } else {
                    this.setState({
                        Outreach_L3_Report: false,

                    })
                }
                this.setState({
                    Outreach_L3_complaint: false
                })
            }



            fileArr = []
            Picturefile = []
            this.setState({
                Attachments: fileArr,
                Attachmentspic: Picturefile
            })
        }
    };
    private onRequestorReferralDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedRequestorReferralDropdownOption: option.key.toString() });
            // this.fetchLevelThreeDropdownValues(option.key.toString());
        }
        if (option.text == "Others" || option.text == "أخرى") {
            this.setState({
                RequestorReferralOthers: true
            })
        } else {
            this.setState({
                RequestorReferralOthers: false
            })
        }
    };
    @autobind
    private async _LoadedArabicRequest(e) {

        if (!this.state.IsEtccNewFormLoaded)
            this.setState({ IsEtccNewFormLoaded: true });
        // this.setState({ IsNafisEtccWf5ArabicFormLoaded: false });
        // this.setState({ IsEtccNewFormLoaded: false });
        this.setState({ IsLegalEtccNewFormEnglishLoaded: false });
        return;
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

    // public add_call_reports() {
    //     var table = document.getElementById("add_call_reports");
    //     var rows: number = table.getElementsByTagName("tr").length

    //     var status = true;
    //     var date = $("#add_call_reports tr:last").find("input").val();
    //     var updates = $("#add_call_reports tr:last").find("textarea").val();
    //     if (rows < 20) {
    //         if (date != "" && updates != "") {
    //             $('#add_call_reports').append(`
    //             <tr> 
    //                 <td> <input type="datetime-local" className="form-control callreports_dates"></td>
    //                 <td> <textarea className="form-control callreports_comments"></textarea></td>
    //                  <td><input style="display:none"  type="number" className="form-control ordernumber"><img className="delete-call-reports-rows" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/close_img.svg"></d>
    //                 </tr>
    //          `);

    //             setTimeout(() => {
    //                 $('#add_call_reports input.ordernumber').each(function (index) {
    //                     $(this).val(index + 1);
    //                 });
    //             }, 300);
    //         } else {
    //             swal({
    //                 title: "Please fill the data in the reports table",
    //                 icon: "warning",
    //                 showConfirmButton: false,
    //                 timer: 2000,
    //             } as any);
    //         }
    //     } else {
    //         swal({
    //             title: "Maximum 20 rows are allowed to add in a request",
    //             icon: "warning",
    //             showConfirmButton: false,
    //             timer: 2000,
    //         } as any);
    //     }






    // }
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
                     <td><input style="display:none"  type="number" class="form-control ordernumber"><img class="delete-call-reports-rows" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/close_img.svg"/></td>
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
                     <td><input style="display:none"  type="number" class="form-control ordernumber"><img class="delete-reports-rows" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/close_img.svg"/></td>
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

    public async GetAllDropDowsData() {
        $(document).on('click', '.delete-reports-rows', function () {
            // Remove the closest <tr> element
            swal({
                title: "Are you sure?",
                text: "You want to delete this row!",
                icon: "warning",
                buttons: ["No", "Yes"],
                dangerMode: true,
            } as any).then((willadd) => {
                if (willadd) {
                    $(this).closest('tr').remove();


                    $('#add_new_reports input.ordernumber').each(function (index) {
                        $(this).val(index + 1);
                    });

                }


            })
        });
        $(document).on('click', '.delete-call-reports-rows', function () {
            // Remove the closest <tr> element
            swal({
                title: "Are you sure?",
                text: "You want to delete this row!",
                icon: "warning",
                buttons: ["No", "Yes"],
                dangerMode: true,
            } as any).then((willadd) => {
                if (willadd) {
                    $(this).closest('tr').remove();


                    $('#add_call_reports input.ordernumber').each(function (index) {
                        $(this).val(index + 1);
                    });

                }


            })
        });



        //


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


            Emirates.map((item, key) => {
                emirates_dropdown.push(`
                    <option value="${item.EmiratesEnglish}">${item.EmiratesEnglish} </option>
                    `)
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



        const Service_data = await newweb.lists.getByTitle("Service Master").items.select("*").getAll();
        if (Service_data.length != 0) {
            this.setState({
                Servicedata: Service_data
            })
            Service_data.map((item, key) => {
                Service_dropdown.push(`
                    <option value="${item.ServiceEnglish}">${item.ServiceEnglish} </option>
                    `)
            })

        }
    }
    private onReceiptDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedReceiptDropdownOption: option.key.toString() });
            // this.fetchLevelThreeDropdownValues(option.key.toString());
        }
    };
    private onOrientationDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedOrientationDropdownOption: option.key.toString() });
            // this.fetchLevelThreeDropdownValues(option.key.toString());
        }
    };
    private onImpactDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedImpactDropdownOption: option.key.toString() });
            // this.fetchLevelThreeDropdownValues(option.key.toString());
        }
    };
    private onPriorityDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedPriorityDropdownOption: option.key.toString() });
            // this.fetchLevelThreeDropdownValues(option.key.toString());
        }
    };
    private onStatusitdeptDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedStatusitdeptDropdownOption: option.key.toString() });
            // this.fetchLevelThreeDropdownValues(option.key.toString());
        }
    };
    private onStatusDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selectedStatusDropdownOption: option.key.toString() });
            // this.fetchLevelThreeDropdownValues(option.key.toString());
        }
    };
    private onDeliverymethodDropdownChange = (
        event: React.FormEvent<HTMLDivElement>,
        option?: IDropdownOption
    ): void => {
        if (option) {
            this.setState({ selecteddeliverymethodDropdownOption: option.key.toString() });
            // this.fetchLevelThreeDropdownValues(option.key.toString());
        }
    };
    public GetAllsupportinglistData3() {



        newweb.lists.getByTitle("Receiptmethod Type Master").

            items.select("ID", "Title", "TitleEnglish").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.TitleEnglish,
                        text: item.TitleEnglish
                    }));


                    this.setState({
                        Receiptmethod: options
                    })
                }
            })


    }
    public GetAllsupportinglistData4() {



        newweb.lists.getByTitle("Orientation Type Master").

            items.select("ID", "Title", "TitleArabic").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.Title,
                        text: item.Title
                    }));


                    this.setState({
                        Orientation: options
                    })
                }
            })


    }
    public GetAllsupportinglistData5() {



        newweb.lists.getByTitle("Status Type Master").

            items.select("ID", "Title", "TitleArabic").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.Title,
                        text: item.Title
                    }));


                    this.setState({
                        sgoemailstatus: options
                    })
                }
            })


    }
    public GetAllsupportinglistData6() {



        newweb.lists.getByTitle("Delivery Method Type Master").

            items.select("ID", "Title", "TitleArabic").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.Title,
                        text: item.Title
                    }));


                    this.setState({
                        deliverymethod: options
                    })
                }
            })


    }
    public GetAllsupportinglistDatait() {



        newweb.lists.getByTitle("Impact Type Master").

            items.select("ID", "Title", "TitleArabic").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.Title,
                        text: item.Title
                    }));


                    this.setState({
                        Impact: options
                    })
                }
            })


    }
    public GetAllsupportinglistDataitPriority() {



        newweb.lists.getByTitle("Priority Type Master").

            items.select("ID", "Title", "TitleArabic").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.Title,
                        text: item.Title
                    }));


                    this.setState({
                        Priority: options
                    })
                }
            })


    }
    public GetAllsupportinglistDataStatusitdept() {



        newweb.lists.getByTitle("Status ITdept Type Master").

            items.select("ID", "Title", "TitleArabic").get().then((results) => {
                if (results.length != 0) {

                    const options: IDropdownOption[] = results.map((item) => ({
                        key: item.Title,
                        text: item.Title
                    }));


                    this.setState({
                        Statusitdept: options
                    })
                }
            })


    }
    // private emailaddasscation = (): void => {



    //     newweb.lists
    //         // .getByTitle("Request Type Master")
    //         .getByTitle("Legal Department Requestor Information Transaction").items.filter(`RequestID eq '${}' `).select("Level2", "Level2En")
    //         .getAll().then((items: any[]) => {







    //         });

    //     // Fetch data for the third dropdown based on the selected option of the first dropdown

    // };


    ///////// Report Section Logic



    public validateInputs() {
        // Get the last row of the table
        debugger;
        const lastRow = $("#outreach_table_tbody tr:last");
        var status = true;

        // Extract values from the last row
        const Request_Id_no_last =lastRow.find("input.requestid_outreach").val();
        const p_name = lastRow.find("input.partnername").val();
        const serviceNo = lastRow.find("select.service_number").val();
        const hr_repName = lastRow.find("input.hr_rep_name").val();
        const hr_repContact = lastRow.find("input.hr_rep_contact").val();
        const hr_email = lastRow.find("input.hr_rep_email").val();
        const proName = lastRow.find("input.pro_name").val();
        const proContact = lastRow.find("input.pro_contact").val();
        const pro_email = lastRow.find("input.pro_email").val();
        const head_name = lastRow.find("input.head_hr_name").val();
        const head_contact = lastRow.find("input.head_hr_contact").val();
        const head_email = lastRow.find("input.head_hr_email").val();
        const ceoName = lastRow.find("input.ceo_name").val();
        const ceoContact = lastRow.find("input.ceo_contact").val();
        const ceoEmail = lastRow.find("input.ceo_email").val();
        const emirateId = lastRow.find("select.emirate_no").val();
        const coordinates = lastRow.find("input.coordinates").val();
        const establishments = lastRow.find("input.establishment_no").val();
        const attachDoc = lastRow.find("select.attach_file").val();
       
        // Log values for debugging
        //console.log({ p_name, serviceNo, hr_repName, hr_repContact, hr_email, proName, proContact, pro_email, head_name, head_contact, head_email, ceoName, ceoContact, ceoEmail, emirateId, coordinates, establishments, attachDoc });

        // Validate required fields
        // if (p_name && serviceNo !== "Select" && hr_repName && hr_repContact && hr_email &&
        //     proName && proContact && pro_email && head_name && head_contact &&
        //     head_email && ceoName && ceoContact && ceoEmail && emirateId !== "Select" &&
        //     coordinates && establishments && attachDoc !== "Select") {
        if (p_name && attachDoc !== "Select") {
            // If attachment is required, check file input
            if (attachDoc === "Yes") {
                debugger
                const filteredFiles = File_Name_With_Content.filter(file => file.REQ_ID === Request_Id_no_last);

                if (filteredFiles.length > 0) {

                } else {
                    status = false;
                    swal({
                        title: "Please attach a document",
                        icon: "warning",
                        showConfirmButton: true,
                        //  timer: 1500,
                    } as any);
                }
            }

        } else {
           
            status = false;
            swal({
                title: "Please add a partner name!",
                icon: "warning",
                showConfirmButton: true,
                //timer: 1500,
            } as any);
        }

        return status;
    }

    public ADD_NEW_Outreach_REPORT(event) {
        event.preventDefault();

        // Initialize id_no with 0
        id_no_index = 1 + id_no_index;
        if (this.validateInputs()) {



            $('#outreach_table_tbody').append(`
                <tr>
                                                                                       <td class="align-center order_index"><input style='display:none' type='text'value='${moment().format("DDMMYYYY") + "_" + moment().format("hhmmss") + "_" + Math.floor(Math.random() * (9999 - 1000 + 1) + 1000)}' id="requestid_${id_no_index}" class="requestid_outreach"></input>
                                                                                       <span class='order_nos'></span></td>
                                                                                       <td>
                                                                                           <div class="HRtableName"><input type="text" class='partnername form-control' placeholder="Name" ></div>
                                                                                        <p id="partner_error_${id_no_index}" class="error-validation" style="display:none; color:red">this field is mandatory.</p>
                                                                                       </td>
                                                                                       <td>
                                                                                           <div class="HRtableName">
                                                                                        
                                                                                           
                                                                                           
                                                                                          
                                                                                                    <select class='service_number form-control'>
           
                                                                                                   <option value="Select">Select</option>
                                                                                                  ${Service_dropdown}
                                                                                               </select> 

                                                                                               <input id="other_service_${id_no_index}" style="display:none" type="text" class='service_number_other form-control' placeholder="Other Service" >
                                                                                               </div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableName"><input type="text" class='hr_rep_name form-control' placeholder="Name" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableContact"><input type="text" class='hr_rep_contact form-control' placeholder="Contact Number" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableEmail"><input type="text" class='hr_rep_email form-control' placeholder="Email" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableName"><input type="text" class='pro_name form-control' placeholder="Name" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableContact"><input type="text" class='pro_contact form-control' placeholder="Contact Number" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableEmail"><input type="text" class='pro_email form-control' placeholder="Email" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableName"><input type="text" class='head_hr_name form-control' placeholder="Name" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableContact"><input type="text" class='head_hr_contact form-control' placeholder="Contact Number" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableEmail"><input type="text" class='head_hr_email form-control' placeholder="Email" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableName"><input type="text" class='ceo_name form-control' placeholder="Name" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableContact"><input type="text" class='ceo_contact form-control' placeholder="Contact Number" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableEmail"><input type="text" class='ceo_email form-control' placeholder="Email" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableEmirate">
                                                                                           
           
                                                                                           
                                                                                           
                                                                                           <select class='emirate_no form-control'>
           
                                                                                                   <option value="Select">Select</option>
                                                                                                   ${emirates_dropdown}
                                                                                               
                                                                                               </select> 
                                                                                           </div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableCoordinates"><input type="text" class='coordinates form-control' placeholder="Coordinates" ></div>
                                                                                       </td>
           
                                                                                       <td>
                                                                                           <div class="HRtableEstablishments"><input type="text" class='establishment_no form-control' placeholder="Establishments" ></div>
                                                                                       </td>
           
                                                                                       <td class="align-center">
                                                                                           <div class="HRSelect">
                                                                                               <select class='attach_file form-control'>
                                                                                                   <option value="No">No</option>
                                                                                                   <option value="Yes">Yes</option>
               
                                                                                               </select>
                                                                                                 <p id="attachfile_error_${id_no_index}" class="error-validation" style="display:none; color:red">this field is mandatory.</p>
                                                                                           </div>
                                                                                       </td>
           
                                                                                       <td class="align-center doc_att">
                                                                                           <div id='fileupload_${id_no_index}' style='display:none' class="image-upload afters">
                                                                                               <label for="file_upload_${id_no_index}" class="img-uploads">
                                                                                                   <span><img src='https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg' class="upload_file" >
                                                                                                   </span>Upload</label>
                                                                                               <input accept=".pdf,.pptx,.xlsx,.docx,.png,.jpeg,.jpg" id="file_upload_${id_no_index}"  multiple class="uploadFile outreach_file" name="file-upload" type="file">
               
                                                                                           </div>
               
                                                                                           <ul id='attach_file_${id_no_index}' class="imgupload_files after outreact-file-name">
               
                                                                                               
               
                                                                                           </ul>
                                                                                       </td>
           
                                                                                       <td class='align-center comments_td'>
               <div class='comment-container'>
                   <a href='#' class='add_comment'> <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/comment-icon.svg" class="comment-icon">Add</a>
                   <textarea id='comment_0_${id_no_index}' class='form-control outreach_comments' style='display:none;' disabled></textarea>
               </div>
           </td>
           
           
           <td class='action_td'>
           <a href='#' class='delete_row'>
           <img class="edit_img" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/deleted.svg" alt="image"></a>
           </td>
           </tr>
               `)


            setTimeout(() => {
                $('#outreach_table_data span.order_nos').each(function (index) {
                    $(this).text(index + 1);
                });
            }, 200);
        }


    }



    public Report_Table_Validation() {

        var isValid = true; // Flag to check if the entire form is valid

        // Loop through each row in the table body
        $("#outreach_table_tbody tr").each(function () {
            // Find all input fields in the current row
            const Request_Id_no_last = $(this).find("input.requestid_outreach").val();
            const p_name = $(this).find("input.partnername").val();
            const serviceNo = $(this).find("select.service_number").val();
            const hr_repName = $(this).find("input.hr_rep_name").val();
            const hr_repContact = $(this).find("input.hr_rep_contact").val();
            const hr_email = $(this).find("input.hr_rep_email").val();
            const proName = $(this).find("input.pro_name").val();
            const proContact = $(this).find("input.pro_contact").val();
            const pro_email = $(this).find("input.pro_email").val();
            const head_name = $(this).find("input.head_hr_name").val();
            const head_contact = $(this).find("input.head_hr_contact").val();
            const head_email = $(this).find("input.head_hr_email").val();
            const ceoName = $(this).find("input.ceo_name").val();
            const ceoContact = $(this).find("input.ceo_contact").val();
            const ceoEmail = $(this).find("input.ceo_email").val();
            const emirateId = $(this).find("select.emirate_no").val();
            const coordinates = $(this).find("input.coordinates").val();
            const establishments = $(this).find("input.establishment_no").val();
            const attachDoc = $(this).find("select.attach_file").val();
           
            // Validate required fields for the current row
            if (!p_name || attachDoc === "Select") {
                isValid = false;
                // Optionally, highlight the invalid fields or rows for better UX
                //$(this).addClass("invalid-row"); // Add a class to indicate error

                if (attachDoc === "Yes") {

                    const filteredFiles = File_Name_With_Content.filter(file => file.REQ_ID === Request_Id_no_last);

                    if (filteredFiles.length > 0) {

                    } else {
                        isValid = false;
                        swal({
                            title: "Please fill in all required fields",
                            icon: "warning",
                            showConfirmButton: false,
                            timer: 1500,
                        } as any);
                    }
                }



            }


        });

        // If form is not valid, show a warning message
        if (!isValid) {
            swal({
                title: "Please fill in all required fields",
                icon: "warning",
                timer: 1500,
                showConfirmButton: false,
            } as any);
        }

        return isValid;


    }

    public getAllRowValues() {
        const rows = document.querySelectorAll('#outreach_table_tbody tr'); // Get all rows from tbody
        const tableData = [];
        const approverIds = { "results": this.state.OutreachApprover };
        var userid = [this.state.UserId];
        var user_dept = this.state.Department;
        var EntityType_ = this.state.selectedEntityTypeDropdownOption;
        var Department_ = this.state.selecteddepartmentDropdownOption;
        var Level1En_ = this.state.selectedLevelOneDropdownOption;
        var Level2En_ = this.state.selectedLevelTwoDropdownOption;
        var Level3En_ = this.state.selectedLevelThreeDropdownOption;
        var Level1_ = this.state.selectedLevelOneDropdownvalue;
        var Level2_ = this.state.selectedLevelTwoDropdownvalue;
        var Level3_ = this.state.selectedLevelThreeDropdownvalue;
        var Position_ = this.state.Currentposition;
        $("#outreach_table_data tbody tr").each(function (index) {
            var checkboxdata: any = []

            var req_id = $(this)
                .closest("tr")
                .find("td:eq(1)")
                .find("input[class*='requestid_outreach']")
                .val();
            var partnername = $(this)
                .closest("tr")
                .find("td:eq(1)")
                .find("input[class*='partnername']")
                .val();

            var service_number = $(this)
                .closest("tr")
                .find("td:eq(2)")
                .find("input[class*='service_number']")
                .val();

            var hr_rep_name = $(this)
                .closest("tr")
                .find("td:eq(3)")
                .find("input[class*='hr_rep_name']")
                .val();



            var hr_rep_contact = $(this)
                .closest("tr")
                .find("td:eq(4)")
                .find("input[class*='hr_rep_contact']")
                .val();

            var hr_rep_email = $(this)
                .closest("tr")
                .find("td:eq(5)")
                .find("input[class*='hr_rep_email']")
                .val();


            var pro_name = $(this)
                .closest("tr")
                .find("td:eq(6)")
                .find("input[class*='pro_name']")
                .val();


            var pro_contact = $(this)
                .closest("tr")
                .find("td:eq(7)")
                .find("input[class*='pro_contact']")
                .val();


            var pro_email = $(this)
                .closest("tr")
                .find("td:eq(8)")
                .find("input[class*='pro_email']")
                .val();

            var head_hr_name = $(this)
                .closest("tr")
                .find("td:eq(9)")
                .find("input[class*='head_hr_name']")
                .val();

            var head_hr_contact = $(this)
                .closest("tr")
                .find("td:eq(10)")
                .find("input[class*='head_hr_contact']")
                .val();

            var head_hr_email = $(this)
                .closest("tr")
                .find("td:eq(11)")
                .find("input[class*='head_hr_email']")
                .val();




            var ceo_name = $(this)
                .closest("tr")
                .find("td:eq(12)")
                .find("input[class*='ceo_name']")
                .val();

            var ceo_contact = $(this)
                .closest("tr")
                .find("td:eq(13)")
                .find("input[class*='ceo_contact']")
                .val();

            var ceo_email = $(this)
                .closest("tr")
                .find("td:eq(14)")
                .find("input[class*='ceo_email']")
                .val();



            var emirate_no = $(this)
                .closest("tr")
                .find("td:eq(15)")
                .find("select[class*='emirate_no']")
                .val();


            var coordinates = $(this)
                .closest("tr")
                .find("td:eq(16)")
                .find("input[class*='coordinates']")
                .val();
            var establishment_no = $(this)
                .closest("tr")
                .find("td:eq(17)")
                .find("input[class*='establishment_no']")
                .val();


            var attach_file = $(this)
                .closest("tr")
                .find("td:eq(18)")
                .find("Select[class*='attach_file']")
                .val();


            const LIST_DATA_Baedon_ListColum_NAME = {

                RequestID: $(this).find("td:eq(0) input.requestid_outreach").val(),
                PartnerName: $(this).find("td:eq(1) input.partnername").val(),
                Service: $(this).find("td:eq(2) select.service_number").val(),
                OtherService: $(this).find("td:eq(2) input.service_number_other").val(),
                HRREPName: $(this).find("td:eq(3) input.hr_rep_name").val(),
                HRRepContact: $(this).find("td:eq(4) input.hr_rep_contact").val(),
                HRRepEmail: $(this).find("td:eq(5) input.hr_rep_email").val(),
                ProName: $(this).find("td:eq(6) input.pro_name").val(),
                ProContact: $(this).find("td:eq(7) input.pro_contact").val(),
                ProEmail: $(this).find("td:eq(8) input.pro_email").val(),
                HeadHRName: $(this).find("td:eq(9) input.head_hr_name").val(),
                HeadHRContact: $(this).find("td:eq(10) input.head_hr_contact").val(),
                HeadHREmail: $(this).find("td:eq(11) input.head_hr_email").val(),
                CEOName: $(this).find("td:eq(12) input.ceo_name").val(),
                CEOContact: $(this).find("td:eq(13) input.ceo_contact").val(),
                CEOEmail: $(this).find("td:eq(14) input.ceo_email").val(),
                Emirate: $(this).find("td:eq(15) select.emirate_no").val(),
                Coordinates: $(this).find("td:eq(16) input.coordinates").val(),
                EstablishmentsNumber: $(this).find("td:eq(17) input.establishment_no").val(),
                UploadDocuments: $(this).find("td:eq(18) select.attach_file").val(),
                SubmissionType: "English",
                EntityType: EntityType_,
                NameOfEntity: $("#nameofentity").val(),
                EmployeeName: $("#emaployeename").val(),
                EmployeeEmail: $("#emaployeeEmail").val(),
                Department: Department_,
                Level1En: Level1En_,
                Level2En: Level2En_,
                Level3En: Level3En_,
                Level1: Level1_,
                Level2: Level2_,
                Level3: Level3_,
                Position: Position_,
                WorkFlowStatus: "Pending With Etcc Partnership",
                ProcessorId: approverIds,
                ApproversId: approverIds,
                Status: "قيد الانتظار",
                InitatorComments: $("#comments").val(),
                PendindWithId: approverIds,
                DeptTypeOutreach: true,


            }

            const rowData = {
                RequestID: $(this).find("td:eq(0) input.requestid_outreach").val(),
                PartnerName: $(this).find("td:eq(1) input.partnername").val(),
                Service: $(this).find("td:eq(2) select.service_number").val(),
                HRREPName: $(this).find("td:eq(3) input.hr_rep_name").val(),
                HRRepContact: $(this).find("td:eq(4) input.hr_rep_contact").val(),
                HRRepEmail: $(this).find("td:eq(5) input.hr_rep_email").val(),
                ProName: $(this).find("td:eq(6) input.pro_name").val(),
                ProContact: $(this).find("td:eq(7) input.pro_contact").val(),
                ProEmail: $(this).find("td:eq(8) input.pro_email").val(),
                HeadHRName: $(this).find("td:eq(9) input.head_hr_name").val(),
                HeadHRContact: $(this).find("td:eq(10) input.head_hr_contact").val(),
                HeadHREmail: $(this).find("td:eq(11) input.head_hr_email").val(),
                CEOName: $(this).find("td:eq(12) input.ceo_name").val(),
                CEOContact: $(this).find("td:eq(13) input.ceo_contact").val(),
                CEOEmail: $(this).find("td:eq(14) input.ceo_email").val(),
                Emirate: $(this).find("td:eq(15) select.emirate_no").val(),
                Coordinates: $(this).find("td:eq(16) input.coordinates").val(),
                EstablishmentsNumber: $(this).find("td:eq(17) input.establishment_no").val(),
                UploadDocuments: $(this).find("td:eq(18) select.attach_file").val(),
                files: []
            };

            if (attach_file == "Yes") {

                // Filter the File_Name_With_Content based on REQ_ID
                const filteredFiles = File_Name_With_Content.filter(file => file.REQ_ID === rowData.RequestID);

                // Push the current file along with filtered files to rowData.files
                rowData.files.push({
                    REQ_ID: rowData.RequestID,
                    FilteredFiles: filteredFiles // Include filtered files directly here
                });

            }




            const list_data_only_requestid = {
                RequestID: $(this).find("td:eq(0) input.requestid_outreach").val(),
                ActionTakenOn: moment().format("MMM/DD/YYYY H:mm A"),
                ActionTakenById: userid[0],
                AssignedToId: {
                    results: userid
                },
                Status: "تم التقديم",
                Comments: $(this).find("td:eq(20) textarea.outreach_comments").val(),
                CurrentPosition: Position_,
                Department: user_dept,
                ApproverLevel: 'Initiator'
            }

            all_outreach_Data.push(rowData);

            itemsToAdd_OutreachData.push(LIST_DATA_Baedon_ListColum_NAME);

            Item_to_add_WF_History.push(list_data_only_requestid)
        });



    }


    public Support_Function() {
        var reacthandler = this;
        $(document).on('change', '.attach_file', function (index) {

            var File_Input_ID: any = $(this)
                .closest("tr")
                .find("td:eq(19)")
                .find("div[class*='image-upload']")
                .attr("id");


            $(this).val() == 'Yes' ? $("#" + File_Input_ID).show() : $("#" + File_Input_ID).hide()
        });

        $(document).on('change', '.outreach_file', function (index) {
            var File_Name_With_Content_dummy: any = [];
            var File_Input_ID: any = $(this)
                .closest("tr")
                .find("td:eq(19)")
                .find("input[class*='outreach_file']")
                .attr("id");
            var File_ul_ID: any = $(this)
                .closest("tr")
                .find("td:eq(19)")
                .find("ul[class*='outreact-file-name']")
                .attr("id");

            var REQ_ID: any = $(this)
                .closest("tr")
                .find("td:eq(0)")
                .find("input[class*='requestid_outreach']")
                .attr("id");


            var input: any = document.getElementById(File_Input_ID);
            var fileCount = input.files.length;
            let myfile = (document.querySelector(`#${File_Input_ID}`) as HTMLInputElement).files.length;
            for (var j = 0; j < myfile; j++) {
                let fileVal = (document.querySelector(`#${File_Input_ID}`) as HTMLInputElement).files[j];

                var guid = Math.random().toString(36).substr(2, 12);


                File_Name_With_Content.push({
                    REQ_ID: $("#" + REQ_ID).val(),
                    Guid: guid,
                    File: fileVal

                });

                File_Name_With_Content_dummy.push({
                    REQ_ID: $("#" + REQ_ID).val(),
                    Guid: guid,
                    File: fileVal

                });

            }


            console.log(File_Name_With_Content_dummy);

            if (File_Name_With_Content_dummy.length != 0) {
                for (var i = 0; i < File_Name_With_Content_dummy.length; i++) {
                    var IDVALUE = moment().format('DDMMYYYY_hhmmss') + "-" + i;
                    $("#" + File_ul_ID).append(
                        `<li data-guid='${File_Name_With_Content_dummy[i].Guid}' class="delete_outreach_file" id='delete_${IDVALUE}'>
                    <div id='filenametobedeleted'> 
                    ${File_Name_With_Content_dummy[i].File.name}
                    <p class='viewDOC_upload_TT'> ${File_Name_With_Content_dummy[i].File.name}</p>
                    
                    </div>  
                    <img class="image_delete_icon" src='https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/close_img.svg'>
                    </li>`
                    )
                }
            }





            (document.querySelector(`#${File_Input_ID}`) as HTMLInputElement).value = '';

        });

        // outreach_comments Use jQuery to listen for a click on the delete icon
        $(document).on('click', '.image_delete_icon', function () {
            // Find the parent li element
            var liElement = $(this).closest('li');
            // Get the data-guid attribute of the clicked li element
            var guid = liElement.data('guid');
            // Log the guid to the console
            console.log('GUID:', guid);

            // Remove the li element from the DOM
            liElement.remove();

            File_Name_With_Content = File_Name_With_Content.filter(item => item.Guid !== guid);

            console.log(File_Name_With_Content);

        });

        $(document).on('click', '.add_comment', function (index) {

            comment_text_area_ID = $(this)
                .closest("tr")
                .find("td:eq(20)")
                .find("textarea[class*='outreach_comments']")
                .attr("id");


            var comments: any = $(`#${comment_text_area_ID}`).val();
          
            $("#comment_sec").show();
            $("#add_cmt").val(comments);

        });
        $(document).on('click', '.delete_row', function (index) {
            $(this).closest('tr').remove();

            setTimeout(() => {
                $('#outreach_table_data span.order_nos').each(function (index) {
                    $(this).text(index + 1);
                });
            }, 200);
        });
        $(document).on('change', '.service_number', function (index) {
          

           const other_service_id:any = $(this)
            .closest("tr")
            .find("td:eq(2)")
            .find("input[class*='service_number_other']")
            .attr("id");


            if($(this).val()=="Others"){
                $("#" + other_service_id).show();
            }else{
                $("#" + other_service_id).hide();
            }
        });

       
      
       
        //


    }
    public Add_Comment_values() {
        var cmt_values: any = $("#add_cmt").val();
        //comment_text_area_ID


        $("#" + comment_text_area_ID).val(cmt_values);
        $("#comment_sec").hide();
    }
    public Validation_first_section() {
        var Status = true;


        if ($("#nameofentity").val() == "") {
            $("#error-entity-of-name").show();
           
            Status = false;
        } else {
            $("#error-entity-of-name").hide()
        }


        if (!this.state.selecteddepartmentDropdownOption) {
            $("#error-department").show();
           
            Status = false;
        } else {
            $("#error-department").hide()
        }

        if (!this.state.selectedEntityTypeDropdownOption) {
            $("#error-entity-type").show();
           
            Status = false;
        } else {
            $("#error-entity-type").hide()
        }


        if ($("#emaployeename").val() == "") {
            $("#error-employee-name").show();
           
            Status = false;
        } else {
            $("#error-employee-name").hide()
        }

        if ($("#emaployeeEmail").val() == "") {
            $("#error-employee-email").show();
           
            Status = false;
        } else {
            $("#error-employee-email").hide()
        }




        if (this.state.selectedLevelOneDropdownOption == "" || this.state.selectedLevelOneDropdownOption == "Select") {
            $("#error-level1").show();
         
            Status = false;
        } else {
            $("#error-level1").hide()
        }
        if (this.state.selectedLevelTwoDropdownOption == "" ||

            this.state.selectedLevelTwoDropdownOption == "Select"
        ) {
            $("#error-level2").show();
          
            Status = false;
        } else {
            $("#error-level2").hide()
        }
        if (this.state.selectedLevelThreeDropdownOption == "" ||

            this.state.selectedLevelThreeDropdownOption == "Select"
        ) {
            $("#error-level3").show();
          

            Status = false;
        } else {
            $("#error-level3").hide()


        }

        return Status;
    }

    public async Save_Outreach_Report_Data(event) {
       
        var listName = "Legal Department Requestor Information Transaction";
        if (this.Validation_first_section() && this.Report_Table_Validation()) {
            swal({

                text: "Please wait and do not refresh the page",
                button: false,
                closeOnClickOutside: false,
            } as any)
            await this.Add_dynamic_permission();

            await this.getAllRowValues();

            setTimeout(async () => {
                const batch = await newweb.createBatch();
                itemsToAdd_OutreachData.forEach(async item => {
                    await newweb.lists.getByTitle(listName).items.inBatch(batch).add(item).catch(error => {
                        console.error("Error adding item:", item, error);
                    });
                });

                // Execute the batch
                await batch.execute().then(() => {
                    console.log("Batch request executed successfully!");
                    this.Add_wf_history_data();
                }).catch(error => {
                    console.error("Error executing batch request: ", error);
                });
            }, 2000);

        }
    }

    public async Add_wf_history_data() {


        const batch = await newweb.createBatch();

        Item_to_add_WF_History.forEach(async item => {
            await newweb.lists.getByTitle("Legal Department Work Flow History").items.inBatch(batch).add(item).catch(error => {
                console.error("Error adding item:", item, error);
            });
        });

        await batch.execute().then(() => {
            console.log("Batch request executed successfully!");
            this.Add_Files_ON_Folder()
        }).catch(error => {
            console.error("Error executing batch request: ", error);
        });
    }


    public async Add_Files_ON_Folder() {
        const result = await this.createYearMonthFolders();
        var TotalFileAdd_: any = [];
        console.log(all_outreach_Data);
        var All_FILES_Bsed_ON_Request_ID = []
        all_outreach_Data.forEach(entry => {
            // Check if UploadDocuments is "Yes" and if there are files
            if (entry.UploadDocuments === "Yes" && entry.files.length > 0) {
                entry.files.forEach(fileObj => {
                    if (fileObj.FilteredFiles && fileObj.FilteredFiles.length > 0) {
                        fileObj.FilteredFiles.forEach(file => {
                            // Access each file information here
                            All_FILES_Bsed_ON_Request_ID.push({
                                REQ_ID: file.REQ_ID,
                                Guid: file.Guid,
                                File: file.File
                            })

                        });
                    }
                });
            }
        });


        setTimeout(async () => {
            console.log(All_FILES_Bsed_ON_Request_ID);
            debugger

            if (All_FILES_Bsed_ON_Request_ID.length != 0) {
                for (const file of All_FILES_Bsed_ON_Request_ID) {


                    const ext = file.File.name.split(/\.(?=[^\.]+$)/);
                    const CurrentTime = moment().format('DMYYYYHMS');
                    const tempfilename = file.File.name.split(/\.(?=[^\.]+$)/);
                    const filename = `${tempfilename[0]}-${CurrentTime}.${tempfilename[1]}`;

                    const data = await newweb.getFolderByServerRelativeUrl(result.requestFolderUrl)
                        .files.add(filename, file.File, true);

                    const item = await data.file.getItem();
                    await item.update({
                        RequestId: file.REQ_ID,
                        Date: `${moment().format("MMM/DD/YYYY H:mm A")}`,
                        UploadedBy: "Initiated",
                        BelongsTo: "Report-Attachment"

                    })
                    TotalFileAdd_.push("1")

                    if (All_FILES_Bsed_ON_Request_ID.length == TotalFileAdd_.length) {
                        await this.RemovePermission().then(() => {


                            swal({
                                title: "Request has been successfully submitted",
                                icon: "success",
                                buttons: [false],
                                timer: 3000
                            })
                                .then(() => {



                                    location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"

                                })

                        })
                    }

                }




            } else {
                await this.RemovePermission().then(() => {


                    swal({
                        title: "Request has been successfully submitted",
                        icon: "success",
                        buttons: [false],
                        timer: 3000
                    })
                        .then(() => {



                            location.href = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SitePages/LegalDepartment-Request-Form.aspx?env=WebView"

                        })

                })
            }

        }, 2000);
    }
    // public async SaveInvestmentStructureDetails(SaveAs): Promise<void> {
    //     var ProjectName = $("#txt-ProjectName").val();
    //     var itemsToCreateOrUpdate = [];

    //     // Initialize a batch
    //     var batch = NewWeb.createBatch();

    //     var InvestmentRecommdations = $("#Investment-Recommdations").val();

    //     const prepopulatedPromises = $('#invest-struct-main-body tr.included-tr').map(async function () {//.each(function () {
    //       var CountryShortName = $(this).find("td").eq(0).find("input[class*='txt-CountryShortName']").val();
    //       var RowID = $(this).find("td").eq(0).find("input[class*='hdn-row-id']").val();
    //       var Source = $(this).find("td").eq(0).find("input[class*='investment-hdn-source-details']").val();

    //       var ITEMID: any = $(this).find("td").eq(0).find("input[class*='hdn-row-INVESTITEMID']").val();
    //       var TempVarItemID = parseInt(ITEMID);

    //       var DividendLocalTax = $(this).find("td").eq(1).find("input[class*='txt-DividendLocalTax']").val();
    //       var DividendTaxTreaty = $(this).find("td").eq(2).find("input[class*='txt-DividendTaxTreaty']").val();
    //       var InterestLocalTax = $(this).find("td").eq(3).find("input[class*='txt-InterestLocalTax']").val();
    //       var InterestTaxTreaty = $(this).find("td").eq(4).find("input[class*='txt-InterestTaxTreaty']").val();
    //       var ServicefeeLocalTax = $(this).find("td").eq(5).find("input[class*='txt-ServicefeeLocalTax']").val();
    //       var ServicefeeTaxTreaty = $(this).find("td").eq(6).find("input[class*='txt-ServicefeeTaxTreaty']").val();
    //       var CGTLocalTax = $(this).find("td").eq(7).find("input[class*='txt-CGTLocalTax']").val();
    //       var CGTTaxTreaty = $(this).find("td").eq(8).find("input[class*='txt-CGTTaxTreaty']").val();

    //       var item = {
    //         Title: ProjectName,
    //         ProjectID: GlobalChecklistSessionID,
    //         CountryShortName: CountryShortName,
    //         DividendLocalTax: DividendLocalTax,
    //         DividendTaxTreaty: DividendTaxTreaty,
    //         InterestLocalTax: InterestLocalTax,
    //         InterestTaxTreaty: InterestTaxTreaty,
    //         ServicefeeLocalTax: ServicefeeLocalTax,
    //         ServicefeeTaxTreaty: ServicefeeTaxTreaty,
    //         CGTLocalTax: CGTLocalTax,
    //         CGTTaxTreaty: CGTTaxTreaty,
    //         OrderNo: RowID,
    //         Recommendations: InvestmentRecommdations,
    //         Source: Source
    //       };

    //       if (ITEMID == "null") {
    //         // Queue item creation
    //         itemsToCreateOrUpdate.push({
    //           action: "create",
    //           item: item
    //         });
    //       }
    //       else {
    //         // Queue item update
    //         itemsToCreateOrUpdate.push({
    //           action: "update",
    //           item: item,
    //           id: TempVarItemID
    //         });
    //       }
    //     }).get();

    //     const allPromises = [...prepopulatedPromises];
    //     await Promise.all(allPromises);

    //     // Execute the batch operations
    //     itemsToCreateOrUpdate.forEach(function (itemToCreateOrUpdate) {
    //       if (itemToCreateOrUpdate.action === "create") {
    //         // Create new item
    //         NewWeb.lists.getByTitle("Investment Structure Transactions").inBatch(batch).items.add(itemToCreateOrUpdate.item);
    //       } else if (itemToCreateOrUpdate.action === "update") {
    //         // Update existing item
    //         NewWeb.lists.getByTitle("Investment Structure Transactions").items.getById(itemToCreateOrUpdate.id).inBatch(batch).update(itemToCreateOrUpdate.item);
    //       }
    //     });

    //     // Execute the batch
    //     batch.execute().then(function () {
    //       console.log("Batch operations completed successfully Investment Structure Transactions");
    //     }).catch(function (error) {
    //       console.log("Error in batch operations Investment Structure Transactions: " + error);
    //     });
    //   }
    public Hide_comment_sec(ids) {
        $("#comment_sec").hide();
        $("#add_cmt").val();
    }


    public render(): React.ReactElement<IEtccwfthreeProps> {
        var reacthandler = this;

        // Picturefile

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
        //
        return (

            <div>
                {
                    this.state.IsLegalEtccNewFormEnglishLoaded == true && this.state.IsEtccNewFormLoaded == false &&
                    <>
                        <div className='date-new-eng-content' id="english1">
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

                            <div id='comment_sec' style={{ display: "none" }} className="email_overlay ">
                                <div className="email_overlay_popup comments_popoup">
                                    <div className="clearfix"><h4>Comment</h4><img onClick={() => this.Hide_comment_sec('comment_sec')} title="close" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/close.svg" className="cancel_email_btn" /></div><textarea placeholder="Your Comments" id='add_cmt' className="comments_textarea form-control"></textarea>
                                    <div className="create_btn"><button className="submit_btn" onClick={() => this.Add_Comment_values()}>Add</button></div>
                                </div>
                            </div>

                            <section>
                                <div className="container">
                                    <div className="dashboard-wrap-create">
                                        <div className="create-heading-block clearfix">
                                            {/* <a onClick={(e) => this.GotoDashboard(e)} href="#"> <img className="return-to-dashboard" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/next.svg" /> */}
                                            <a onClick={(e) => this.GotoDashboard(e)} href="#"> <img className="return-to-dashboard" src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/next.svg" />

                                                <span> Request Form</span> </a>
                                            <div className='language'> <a href="#" onClick={this._LoadedArabicRequest} > Change To Arabic</a></div>

                                        </div>
                                        <div className="create_banner">
                                            <div className="coor_details clearfix">
                                                <h2> Requestor Details </h2>
                                                <ul className="clearfix">
                                                    <li> <span>  Name: </span> {this.state.Name} </li>
                                                    <li> <span> Position: </span>{this.state.Currentposition} </li>
                                                </ul>
                                            </div>
                                            <div className="create_details">
                                                <h2> Details of Employee </h2>
                                                <div className="row">
                                                    <div className="col-md-3">

                                                        <Dropdown
                                                            label="Entity Type"
                                                            required id='entitytype'
                                                            className="entity-type"
                                                            options={this.state.EntityMaster}
                                                            onChange={this.entitytypeChangeEvent} />
                                                        <p id="error-entity-type" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                    </div>
                                                    <div className="col-md-3">
                                                        <label>Name of Entity/Department<i className='required'>*</i></label>
                                                        <input id='nameofentity' type="text" className="form-control name-of-entity" placeholder="Enter Name of Entity/Department" />
                                                        <p id="error-entity-of-name" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                    </div>
                                                    <div className="col-md-3">
                                                        <label>Employee Name<i className='required'>*</i> </label>
                                                        <input id='emaployeename' type="text" className="form-control employee-position" placeholder="Enter Employee Name" />
                                                        <p id="error-employee-name" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                    </div>
                                                    <div className="col-md-3">
                                                        <label>Employee Email<i className='required'>*</i> </label>
                                                        <input id='emaployeeEmail' type="text" className="form-control employee-email" placeholder="Enter Employee Email" />
                                                        <p id="error-employee-email" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                        <p id="error-format-email-address" className='error-validation' style={{ color: "red", display: "none" }}>Please add correct email Id</p>
                                                    </div>

                                                </div>
                                                {this.state.Itdept == true &&
                                                    <div className='row'>
                                                        <div className="col-md-3">
                                                            <label>Desk Phone<i className='required'>*</i> </label>
                                                            <input id='deskPhone' type="text" className="form-control" placeholder="Enter Desk Phone" />
                                                            <p id="error-DeskPhone" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                        </div>
                                                    </div>}

                                            </div>
                                            <div className="create_details">
                                                <h2> Request Details </h2>
                                                <div className="row level dropdown">

                                                    <div className="col-md-3">


                                                        <Dropdown className="depatment" id='req-5'
                                                            label="Department" required
                                                            options={this.state.department}
                                                            selectedKey={this.state.UserDept}
                                                            onChange={this.ondepeDropdownChange}
                                                        // onClickCapture={() => this.removepayslip_errmsg3()}

                                                        />
                                                        <p id="error-department" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>


                                                    </div>
                                                    <div className="col-md-3">


                                                        <Dropdown className="request-type1" id='req-1'
                                                            label=" Level 1" required
                                                            options={this.state.LevelOneDropdownOptions}
                                                            selectedKey={this.state.selectedLevelOneDropdownOption}
                                                            title={this.state.selectedLevelOneDropdownOption}

                                                            onChange={this.onLevelOneDropdownChange}
                                                        // onClickCapture={() => this.removepayslip_errmsg3()}


                                                        />
                                                        <p id="error-level1" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>


                                                    </div>
                                                    <div className="col-md-3">

                                                        <Dropdown className="request-type2" id='req-2'
                                                            label="Level 2" required
                                                            options={this.state.LevelTwoDropdownOptions}
                                                            onChange={this.onLevelTwoDropdownChange}
                                                            selectedKey={this.state.selectedLevelTwoDropdownOption}
                                                            title={this.state.selectedLevelTwoDropdownOption}

                                                        //  onClickCapture={() => this.removepayslip_errmsg4()}
                                                        />
                                                        <p id="error-level2" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>


                                                    </div>
                                                    {this.state.Sgodept == false && this.state.Itdept == false &&

                                                        <div className="col-md-3">

                                                            <Dropdown className="request-type3" id='req-3'

                                                                label="Level 3" required
                                                                options={this.state.LevelThreeDropdownOptions}
                                                                onChange={this.onLevelThreeDropdownChange}
                                                                selectedKey={this.state.selectedLevelThreeDropdownOption}
                                                                title={this.state.selectedLevelThreeDropdownOption}
                                                            // onClickCapture={() => this.removepayslip_errmsg5()}
                                                            />

                                                            <p id="error-level3" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                        </div>

                                                    }


                                                    {/* </tbody> */}
                                                </div>
                                                <>
                                                    {this.state.Sgodept == true && this.state.Sgospeech == true &&
                                                        <>
                                                            <div className='row'>
                                                                <div className="col-md-3">

                                                                    <Dropdown label="Receipt Method" required id='Receiptmethod' className="entity-type" options={this.state.Receiptmethod} onChange={this.onReceiptDropdownChange}
                                                                    />
                                                                    <p id="error-Receiptmethod" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Received  <i className='required'>*</i></label>
                                                                    <input type='date' className='form-control date-of-Received'></input>
                                                                    <p id="error-date-of-Received" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Letter Number  <i className='required'>*</i> </label>
                                                                    <input type='number' placeholder='Enter Letter Number' className='form-control LetterNumber' />
                                                                    <p id="error-LetterNumber" className='error-validation' style={{ color: "red", display: "none" }}>Please add corect Letter number</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Subject  <i className='required'>*</i> </label>
                                                                    <input id='Subject' type="text" className="form-control employee-position" placeholder="Enter Subject" />
                                                                    <p id="error-Subject" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>

                                                            </div>


                                                            <div className='row'>
                                                                <div className="col-md-3">
                                                                    <label>  Sender   <i className='required'>*</i> </label>
                                                                    <input id='Sender' type="text" className="form-control employee-position" placeholder="Enter Sender" />
                                                                    <p id="error-Sender" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Concerned Person   <i className='required'>*</i> </label>
                                                                    <input id='Concerned' type="text" className="form-control employee-position" placeholder=" Enter Concerned Person" />
                                                                    <p id="error-Concerned" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Point of Contact from the Side   <i className='required'>*</i> </label>
                                                                    <input id='PointContact' type="text" className="form-control employee-position" placeholder=" Enter Point of Contact" />
                                                                    <p id="error-PointContact" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label> The Concerned Department of the Council  <i className='required'>*</i> </label>
                                                                    <input id='concerneddepartment' type="text" className="form-control employee-position" placeholder="Enter concerned department" />
                                                                    <p id="error-concerneddepartment" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>

                                                            </div>


                                                            <div className='row'>
                                                                <div className="col-md-3">
                                                                    <label> Point of contact from the Council   <i className='required'>*</i> </label>
                                                                    <input id='Council' type="text" className="form-control employee-position" placeholder="Enter Point of contact" />
                                                                    <p id="error-Council" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">

                                                                    <Dropdown label="Orientation" required id='Orientation' className="entity-type" options={this.state.Orientation} onChange={this.onOrientationDropdownChange} />
                                                                    <p id="error-Orientation" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Delivery Date <i className='required'></i></label>
                                                                    <input type='date' className='form-control DeliveryDate '></input>
                                                                    <p id="error-DeliveryDate" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <Dropdown label="Status" required id='Sgoemailstatus' className="entity-type" options={this.state.sgoemailstatus} onChange={this.onStatusDropdownChange} />

                                                                    <p id="error-Sgoemailstatus" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>


                                                            </div>
                                                            <div className="row"><div className="col-md-3 Search_seo_block"><label>Search</label><div className="input_btn_block">
                                                                {/* <input id="search_SEO_input" onChange={(e) => this.setState({ EmailAddress: e.target.value })} type="text" className="form-control search_seo_input" placeholder="Search here" /> */}
                                                                <div className="search_dropdownimg">
                                                                    <a href="#">
                                                                        <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/search_dropdown.svg" />
                                                                    </a>

                                                                </div>
                                                                <Select
                                                                    theme={(theme) => ({
                                                                        ...theme,
                                                                        borderRadius: 2,
                                                                        colors: {
                                                                            ...theme.colors,
                                                                            // primary: "#F3F2F1!important",

                                                                            primary: "#F3F2F1!important",
                                                                            primary25: "#F3F2F1",
                                                                            primary50: "#F3F2F1"
                                                                        }
                                                                    })}
                                                                    className="basic-single"
                                                                    classNamePrefix="select"
                                                                    isClearable={true}
                                                                    isSearchable={true}
                                                                    options={this.state.Alloption}
                                                                    onChange={this.getEmailNamefromDropdown}


                                                                />
                                                                {/* <button className="searchadd_btn" onClick={() => this._getListAllitems()}> Add
                                                                </button> */}
                                                            </div>
                                                                {/* <div className="search_dropdownselect open">
                                                                    <ul>

                                                                        <li> <a href="#">  Jothipriya.r@tmax.in  </a> </li><li>
                                                                            <a href="#"> kumkum.d@tmax.in </a>
                                                                        </li>
                                                                        <li>
                                                                            <a href="#"> shashidharan.s@tmaxsys.in  </a>
                                                                        </li>
                                                                        <li> <a href="#"> siva@tmax.in </a> </li>
                                                                    </ul>
                                                                </div> */}

                                                            </div>

                                                                <div className="col-md-9 ">
                                                                    <ul className="Search_seo_ul" id="filtered_items">
                                                                        {/* {this.state.AllItems.filter((val) =>  this.state.EmailAddress == val.EmailAddress).map((items: any) => {
                                                                           return(
                                                                           <li>
                                                                                <a href="#">
                                                                                    <span> {items.EmailAddress} - {items.RequestID}</span>
                                                                                    <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/delete1.png" />
                                                                                </a>
                                                                            </li>
                                                                           )
                                                                        })} */}
                                                                        {/* <li>
                                                                            <a href="#">
                                                                                <span> jothipriya.r@tmax.in - REQ_25072024_101616_7753, REQ_22082024_054838_2765 </span>
                                                                                <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/delete1.png" />
                                                                            </a>
                                                                        </li> */}
                                                                    </ul>
                                                                </div>
                                                                {/* <p id="att-doc" className="error_message" style={{ color: "red", display: "none" }}>This field is mandatory</p> */}
                                                            </div>




                                                        </>

                                                    }
                                                </>
                                                <>

                                                    {this.state.Sgodept == true && this.state.Sgoemail == true &&
                                                        <>
                                                            <div className='row'>
                                                                <div className='col-md-3'>
                                                                    <label>Received  <i className='required'>*</i></label>
                                                                    <input type='date' className='form-control date-of-Received'></input>
                                                                    <p id="error-date-of-Received" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Email Address<i className='required'>*</i> </label>
                                                                    <input id='EmailContained' type="text" className="form-control email-address" placeholder="Enter Employee Email" />
                                                                    <p id="error-email" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                    <p id="error-format-email-address" className='error-validation' style={{ color: "red", display: "none" }}>Please enter the valid Email ID</p>

                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Subject  <i className='required'>*</i> </label>
                                                                    <input id='Subject' type="text" className="form-control employee-position" placeholder="Enter Subject" />
                                                                    <p id="error-Subject" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Sender   <i className='required'>*</i> </label>
                                                                    <input id='Sender' type="text" className="form-control employee-position" placeholder="Enter Sender" />
                                                                    <p id="error-Sender" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>
                                                            <div className='row'>
                                                                <div className="col-md-3">
                                                                    <label>  Concerned Person   <i className='required'>*</i> </label>
                                                                    <input id='Concerned' type="text" className="form-control employee-position" placeholder=" Enter Concerned Person" />
                                                                    <p id="error-Concerned" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Point of Contact from the Side   <i className='required'>*</i> </label>
                                                                    <input id='PointContact' type="text" className="form-control employee-position" placeholder=" Enter Point of Contact" />
                                                                    <p id="error-PointContact" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label> The Concerned Department of the Council  <i className='required'>*</i> </label>
                                                                    <input id='concerneddepartment' type="text" className="form-control employee-position" placeholder="Enter concerned department" />
                                                                    <p id="error-concerneddepartment" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label> Point of contact from the Council   <i className='required'>*</i> </label>
                                                                    <input id='Council' type="text" className="form-control employee-position" placeholder="Enter Point of contact" />
                                                                    <p id="error-Council" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>
                                                            <div className='row'>
                                                                <div className="col-md-3">

                                                                    <Dropdown label="Orientation" required id='Orientation' className="entity-type" options={this.state.Orientation} onChange={this.onOrientationDropdownChange} />
                                                                    <p id="error-Orientation" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Delivery Date <i className='required'></i></label>
                                                                    <input type='date' className='form-control DeliveryDate '></input>
                                                                    <p id="error-DeliveryDate" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <Dropdown label="Status" required id='Sgoemailstatus' className="entity-type" options={this.state.sgoemailstatus} onChange={this.onStatusDropdownChange} />

                                                                    <p id="error-Sgoemailstatus" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>


                                                            </div>
                                                            <div className="row"><div className="col-md-3 Search_seo_block"><label>Search</label><div className="input_btn_block">
                                                                {/* <input id="search_SEO_input" onChange={(e) => this.setState({ EmailAddress: e.target.value })} type="text" className="form-control search_seo_input" placeholder="Search here" /> */}
                                                                <div className="search_dropdownimg">
                                                                    <a href="#">
                                                                        <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/search_dropdown.svg" />
                                                                    </a>

                                                                </div>
                                                                <Select
                                                                    theme={(theme) => ({
                                                                        ...theme,
                                                                        borderRadius: 2,
                                                                        colors: {
                                                                            ...theme.colors,
                                                                            primary: "#F3F2F1!important",
                                                                            primary25: "#F3F2F1",
                                                                            primary50: "#F3F2F1"
                                                                        }
                                                                    })}
                                                                    className="basic-single"
                                                                    classNamePrefix="select"
                                                                    isClearable={true}
                                                                    isSearchable={true}
                                                                    options={this.state.Alloption}
                                                                    onChange={this.getEmailNamefromDropdown}


                                                                />
                                                                {/* <button className="searchadd_btn" onClick={() => this._getListAllitems()}> Add
                                                                </button> */}
                                                            </div>
                                                                {/* <div className="search_dropdownselect open">
                                                                    <ul>

                                                                        <li> <a href="#">  Jothipriya.r@tmax.in  </a> </li><li>
                                                                            <a href="#"> kumkum.d@tmax.in </a>
                                                                        </li>
                                                                        <li>
                                                                            <a href="#"> shashidharan.s@tmaxsys.in  </a>
                                                                        </li>
                                                                        <li> <a href="#"> siva@tmax.in </a> </li>
                                                                    </ul>
                                                                </div> */}

                                                            </div>

                                                                <div className="col-md-9 ">
                                                                    <ul className="Search_seo_ul" id="filtered_items">
                                                                        {/* {this.state.AllItems.filter((val) =>  this.state.EmailAddress == val.EmailAddress).map((items: any) => {
                                                                           return(
                                                                           <li>
                                                                                <a href="#">
                                                                                    <span> {items.EmailAddress} - {items.RequestID}</span>
                                                                                    <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/delete1.png" />
                                                                                </a>
                                                                            </li>
                                                                           )
                                                                        })} */}
                                                                        {/* <li>
                                                                            <a href="#">
                                                                                <span> jothipriya.r@tmax.in - REQ_25072024_101616_7753, REQ_22082024_054838_2765 </span>
                                                                                <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/delete1.png" />
                                                                            </a>
                                                                        </li> */}
                                                                    </ul>
                                                                </div>
                                                                {/* <p id="att-doc" className="error_message" style={{ color: "red", display: "none" }}>This field is mandatory</p> */}
                                                            </div>

                                                        </>

                                                    }
                                                </>
                                                <>
                                                    {this.state.Sgodept == true && this.state.Sgoofspeech == true &&
                                                        <>
                                                            <div className='row'>

                                                                <div className="col-md-3">

                                                                    <Dropdown label="Delivery Method" required id='Deliverymethod' className="entity-type" options={this.state.deliverymethod} onChange={this.onDeliverymethodDropdownChange} />
                                                                    <p id="error-Deliverymethod" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Dispatch Date <i className='required'>*</i></label>
                                                                    <input type='date' className='form-control of-DispatchDate'></input>
                                                                    <p id="error-of-DispatchDate" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Letter Number  <i className='required'>*</i> </label>
                                                                    <input type='number' placeholder='Enter Letter Number' className='form-control LetterNumber' />
                                                                    <p id="error-LetterNumber" className='error-validation' style={{ color: "red", display: "none" }}>Please add corect Letter number</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Subject  <i className='required'>*</i> </label>
                                                                    <input id='Subject' type="text" className="form-control employee-position" placeholder="Enter Subject" />
                                                                    <p id="error-Subject" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>
                                                            <div className='row'>
                                                                <div className="col-md-3">
                                                                    <label>  Address <i className='required'>*</i> </label>
                                                                    <input id='Address' type="text" className="form-control employee-position" placeholder="Enter Subject" />
                                                                    <p id="error-Address" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>


                                                                <div className="col-md-3">
                                                                    <label>  Concerned Person   <i className='required'>*</i> </label>
                                                                    <input id='Concerned' type="text" className="form-control employee-position" placeholder=" Enter Concerned Person" />
                                                                    <p id="error-Concerned" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Point of Contact from the Side   <i className='required'>*</i> </label>
                                                                    <input id='PointContact' type="text" className="form-control employee-position" placeholder=" Enter Point of Contact" />
                                                                    <p id="error-PointContact" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label> The Concerned Department of the Council  <i className='required'>*</i> </label>
                                                                    <input id='concerneddepartment' type="text" className="form-control employee-position" placeholder="Enter concerned department" />
                                                                    <p id="error-concerneddepartment" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>

                                                            <div className='row'>
                                                                <div className="col-md-3">
                                                                    <label> Point of contact from the Council   <i className='required'>*</i> </label>
                                                                    <input id='Council' type="text" className="form-control employee-position" placeholder="Enter Point of contact" />
                                                                    <p id="error-Council" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">

                                                                    <Dropdown label="Orientation" required id='Orientation' className="entity-type" options={this.state.Orientation} onChange={this.onOrientationDropdownChange} />
                                                                    <p id="error-Orientation" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Expected Response Date <i className='required'></i></label>
                                                                    <input type='date' className='form-control Expected-Date'></input>
                                                                    <p id="error-Expectedresponse" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <Dropdown label="Status" required id='Sgoemailstatus' className="entity-type" options={this.state.sgoemailstatus} onChange={this.onStatusDropdownChange} />

                                                                    <p id="error-Sgoemailstatus" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>
                                                            <div className="row"><div className="col-md-3 Search_seo_block"><label>Search</label><div className="input_btn_block">
                                                                {/* <input id="search_SEO_input" onChange={(e) => this.setState({ EmailAddress: e.target.value })} type="text" className="form-control search_seo_input" placeholder="Search here" /> */}
                                                                <div className="search_dropdownimg">
                                                                    <a href="#">
                                                                        <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/search_dropdown.svg" />
                                                                    </a>

                                                                </div>
                                                                <Select
                                                                    theme={(theme) => ({
                                                                        ...theme,
                                                                        borderRadius: 2,
                                                                        colors: {
                                                                            ...theme.colors,
                                                                            primary: "#F3F2F1!important",
                                                                            primary25: "#F3F2F1",
                                                                            primary50: "#F3F2F1"
                                                                        }
                                                                    })}
                                                                    className="basic-single"
                                                                    classNamePrefix="select"
                                                                    isClearable={true}
                                                                    isSearchable={true}
                                                                    options={this.state.Alloption}
                                                                    onChange={this.getEmailNamefromDropdown}


                                                                />
                                                                {/* <button className="searchadd_btn" onClick={() => this._getListAllitems()}> Add
                                                                </button> */}
                                                            </div>
                                                                {/* <div className="search_dropdownselect open">
                                                                    <ul>

                                                                        <li> <a href="#">  Jothipriya.r@tmax.in  </a> </li><li>
                                                                            <a href="#"> kumkum.d@tmax.in </a>
                                                                        </li>
                                                                        <li>
                                                                            <a href="#"> shashidharan.s@tmaxsys.in  </a>
                                                                        </li>
                                                                        <li> <a href="#"> siva@tmax.in </a> </li>
                                                                    </ul>
                                                                </div> */}

                                                            </div>

                                                                <div className="col-md-9 ">
                                                                    <ul className="Search_seo_ul" id="filtered_items">
                                                                        {/* {this.state.AllItems.filter((val) =>  this.state.EmailAddress == val.EmailAddress).map((items: any) => {
                                                                           return(
                                                                           <li>
                                                                                <a href="#">
                                                                                    <span> {items.EmailAddress} - {items.RequestID}</span>
                                                                                    <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/delete1.png" />
                                                                                </a>
                                                                            </li>
                                                                           )
                                                                        })} */}
                                                                        {/* <li>
                                                                            <a href="#">
                                                                                <span> jothipriya.r@tmax.in - REQ_25072024_101616_7753, REQ_22082024_054838_2765 </span>
                                                                                <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/delete1.png" />
                                                                            </a>
                                                                        </li> */}
                                                                    </ul>
                                                                </div>
                                                                {/* <p id="att-doc" className="error_message" style={{ color: "red", display: "none" }}>This field is mandatory</p> */}
                                                            </div>
                                                        </>
                                                    }
                                                </>
                                                <>
                                                    {this.state.Sgodept == true && this.state.Sgoofemail == true &&
                                                        <>
                                                            <div className='row'>

                                                                <div className="col-md-3">
                                                                    <label>  Email Address<i className='required'>*</i> </label>
                                                                    <input id='EmailContained' type="text" className="form-control email-address" placeholder="Enter Employee Email" />
                                                                    <p id="error-email" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                    <p id="error-format-email-address" className='error-validation' style={{ color: "red", display: "none" }}>Please enter the valid Email ID</p>

                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Dispatch Date <i className='required'>*</i></label>
                                                                    <input type='date' className='form-control of-DispatchDate'></input>
                                                                    <p id="error-of-DispatchDate" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Subject  <i className='required'>*</i> </label>
                                                                    <input id='Subject' type="text" className="form-control employee-position" placeholder="Enter Subject" />
                                                                    <p id="error-Subject" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Address <i className='required'>*</i> </label>
                                                                    <input id='Address' type="text" className="form-control employee-position" placeholder="Enter Subject" />
                                                                    <p id="error-Address" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>

                                                            </div>
                                                            <div className='row'>

                                                                <div className="col-md-3">
                                                                    <label>  Concerned Person   <i className='required'>*</i> </label>
                                                                    <input id='Concerned' type="text" className="form-control employee-position" placeholder=" Enter Concerned Person" />
                                                                    <p id="error-Concerned" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label>  Point of Contact from the Side   <i className='required'>*</i> </label>
                                                                    <input id='PointContact' type="text" className="form-control employee-position" placeholder=" Enter Point of Contact" />
                                                                    <p id="error-PointContact" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label> The Concerned Department of the Council  <i className='required'>*</i> </label>
                                                                    <input id='concerneddepartment' type="text" className="form-control employee-position" placeholder="Enter concerned department" />
                                                                    <p id="error-concerneddepartment" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className="col-md-3">
                                                                    <label> Point of contact from the Council   <i className='required'>*</i> </label>
                                                                    <input id='Council' type="text" className="form-control employee-position" placeholder="Enter Point of contact" />
                                                                    <p id="error-Council" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>

                                                            <div className='row'>
                                                                <div className="col-md-3">

                                                                    <Dropdown label="Orientation" required id='Orientation' className="entity-type" options={this.state.Orientation} onChange={this.onOrientationDropdownChange} />
                                                                    <p id="error-Orientation" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Expected Response Date <i className='required'>*</i></label>
                                                                    <input type='date' className='form-control Expected-Date'></input>
                                                                    <p id="error-Expectedresponse" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <Dropdown label="Status" required id='Sgoemailstatus' className="entity-type" options={this.state.sgoemailstatus} onChange={this.onStatusDropdownChange} />

                                                                    <p id="error-Sgoemailstatus" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>
                                                            <div className="row"><div className="col-md-3 Search_seo_block"><label>Search</label><div className="input_btn_block">
                                                                {/* <input id="search_SEO_input" onChange={(e) => this.setState({ EmailAddress: e.target.value })} type="text" className="form-control search_seo_input" placeholder="Search here" /> */}
                                                                <div className="search_dropdownimg">
                                                                    <a href="#">
                                                                        <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/search_dropdown.svg" />
                                                                    </a>

                                                                </div>
                                                                <Select
                                                                    theme={(theme) => ({
                                                                        ...theme,
                                                                        borderRadius: 2,
                                                                        colors: {
                                                                            ...theme.colors,
                                                                            primary: "#F3F2F1!important",
                                                                            primary25: "#F3F2F1",
                                                                            primary50: "#F3F2F1"
                                                                        }
                                                                    })}
                                                                    className="basic-single"
                                                                    classNamePrefix="select"
                                                                    isClearable={true}
                                                                    isSearchable={true}
                                                                    options={this.state.Alloption}
                                                                    onChange={this.getEmailNamefromDropdown}


                                                                />
                                                                {/* <button className="searchadd_btn" onClick={() => this._getListAllitems()}> Add
                                                                </button> */}
                                                            </div>
                                                                {/* <div className="search_dropdownselect open">
                                                                    <ul>

                                                                        <li> <a href="#">  Jothipriya.r@tmax.in  </a> </li><li>
                                                                            <a href="#"> kumkum.d@tmax.in </a>
                                                                        </li>
                                                                        <li>
                                                                            <a href="#"> shashidharan.s@tmaxsys.in  </a>
                                                                        </li>
                                                                        <li> <a href="#"> siva@tmax.in </a> </li>
                                                                    </ul>
                                                                </div> */}

                                                            </div>

                                                                <div className="col-md-9 ">
                                                                    <ul className="Search_seo_ul" id="filtered_items">
                                                                        {/* {this.state.AllItems.filter((val) =>  this.state.EmailAddress == val.EmailAddress).map((items: any) => {
                                                                           return(
                                                                           <li>
                                                                                <a href="#">
                                                                                    <span> {items.EmailAddress} - {items.RequestID}</span>
                                                                                    <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/delete1.png" />
                                                                                </a>
                                                                            </li>
                                                                           )
                                                                        })} */}
                                                                        {/* <li>
                                                                            <a href="#">
                                                                                <span> jothipriya.r@tmax.in - REQ_25072024_101616_7753, REQ_22082024_054838_2765 </span>
                                                                                <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/delete1.png" />
                                                                            </a>
                                                                        </li> */}
                                                                    </ul>
                                                                </div>
                                                                {/* <p id="att-doc" className="error_message" style={{ color: "red", display: "none" }}>This field is mandatory</p> */}
                                                            </div>
                                                        </>
                                                    }
                                                </>
                                                <>
                                                    {this.state.Itdept == true &&
                                                        <>


                                                            <div className='row'>
                                                                <div className="col-md-3">

                                                                    <Dropdown label="Impact" required id='Impact' className="entity-type" options={this.state.Impact} onChange={this.onImpactDropdownChange} />
                                                                    <p id="error-Impact" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>

                                                                <div className='col-md-3'>
                                                                    <Dropdown label="Priority" required id='Priority' className="entity-type" options={this.state.Priority} onChange={this.onPriorityDropdownChange} />

                                                                    <p id="error-Priority" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <Dropdown label="Status" required id='statusitdept' className="entity-type" options={this.state.Statusitdept} selectedKey={this.state.statusitdept} onChange={this.onStatusitdeptDropdownChange} disabled />

                                                                    <p id="error-statusitdept" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>
                                                            <div className='row'>
                                                                <div className="col-md-12">
                                                                    <label> Description <i className='required'></i></label>
                                                                    <textarea id="Description" className='form-control'> </textarea>

                                                                    {/* <input id='Feedback' type="text" className="form-control employee-email" placeholder="Enter Title" /> */}
                                                                    <p id="error-Description" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>

                                                        </>
                                                    }
                                                </>

                                                {this.state.OutreachPartner == false &&


                                                    <div className="row document attachment_block">
                                                        <div className="col-md-12">
                                                            <label> Attachments
                                                                {this.state.Itdept == false &&

                                                                    <i className='required'>*</i>
                                                                }
                                                            </label>
                                                            <div className="image-upload">
                                                                <label htmlFor="fileupload" className="img-uploads">
                                                                    <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                                    Upload
                                                                </label>
                                                                <input accept=".pdf,.pptx,.xlsx,.docx,.png,.jpeg,.jpg" id="fileupload" onChange={(event) => this.showFileName(event)} multiple className="uploadFile" name="file-upload" type="file" />

                                                            </div>
                                                            <ul className='imgupload_files'>
                                                                {showfileitems}
                                                            </ul>
                                                        </div>
                                                        <p id="att-doc" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                    </div>
                                                }


                                                <>
                                                    {(this.state.OutreachPartner == true && this.state.Outreach_L3_complaint == false && this.state.Outreach_L3_Report == false) &&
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

                                                                    <Dropdown label="Requestor/Referral" required id='RequestorReferral' className="entity-type" options={this.state.RequestorReferral} onChange={this.onRequestorReferralDropdownChange} />
                                                                    <p id="error-RequestorReferral" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                {this.state.RequestorReferralOthers == true &&
                                                                    <div className='col-md-3'>
                                                                        <label> Requestor/ Referral Others <i className='required'>*</i></label>
                                                                        <input placeholder='Enter Requestor/ Referral Others' type='text' className='form-control ReferralOthers' />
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

                                                    {(this.state.OutreachPartner == true && this.state.Outreach_L3_complaint == true && this.state.Outreach_L3_Report == false) &&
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
                                                                    <label>Qualification  <i className='required'>*</i></label>
                                                                    <input type='text' placeholder='Enter Qualification' className='form-control Qualification'>
                                                                    </input>
                                                                    <p id="error-Qualification" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Company Name  </label>
                                                                    <input type='text' placeholder='Enter Company Name' className='form-control CompanyName'>
                                                                    </input>
                                                                    <p id="error-CompanyName" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                {/* <div className='col-md-3'>
                                                                    <label>Employment Date  <i className='required'>*</i></label>
                                                                    <input type='text' placeholder='Enter Employment Date ' className='form-control EmploymentDate'>
                                                                    </input>
                                                                    <p id="error-EmploymentDate" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div> */}
                                                                <div className='col-md-3'>
                                                                    <label>Employment Date </label>
                                                                    <input type='date' className='form-control EmploymentDate'></input>
                                                                    <p id="error-EmploymentDate" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Job Title  </label>
                                                                    <input type='text' placeholder='Enter Job title' className='form-control Jobtitle'>
                                                                    </input>
                                                                    <p id="error-Jobtitle" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                            </div>
                                                            <div className='row'>
                                                                <div className='col-md-3'>
                                                                    <label>Department/Section Name  </label>
                                                                    <input type='text' placeholder='Enter Department/Section Name ' className='form-control SectionName'>
                                                                    </input>
                                                                    <p id="error-SectionName" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
                                                                </div>
                                                                <div className='col-md-3'>
                                                                    <label>Place of work</label>
                                                                    <input type='text' placeholder='Enter Place of work' className='form-control Placeofwork'>
                                                                    </input>
                                                                    <p id="error-Placeofwork" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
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
                                                                    <label> Status Report </label>
                                                                    <textarea placeholder='Enter Status Report' className='form-control StatusReport'>



                                                                    </textarea>
                                                                    <p id="error-StatusReport" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>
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

                                                                <div className="col-md-3">
                                                                    <label> Attachments</label>
                                                                    <div className="image-upload">
                                                                        <label htmlFor="fileupload" className="img-uploads">
                                                                            <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" /> </span>
                                                                            Upload
                                                                        </label>
                                                                        <input accept=".pdf" id="fileupload" onChange={(event) => this.showFileName(event)} multiple className="uploadFile" name="file-upload" type="file" />

                                                                    </div>



                                                                    <ul className='imgupload_files'>
                                                                        {showfileitems}
                                                                    </ul>
                                                                </div>
                                                                <p id="att-doc" className='error_message' style={{ color: "red", display: "none" }}>This field is mandatory</p>

                                                            </div>

                                                        </>

                                                    }

                                                    {(this.state.OutreachPartner == true && this.state.Outreach_L3_complaint == false && this.state.Outreach_L3_Report == true) &&
                                                        <>
                                                            <div className="table-responsive HR-Representative">
                                                                <table id='outreach_table_data'>
                                                                    <thead>
                                                                        <tr className="HRtableF-row">
                                                                            <th rowSpan={2} className="align-center">S.No</th>
                                                                            <th rowSpan={2} className="align-center">Partner Name <i className='required'>*</i></th>
                                                                            <th rowSpan={2} className="align-center">Service</th>
                                                                            <th colSpan={3} className="align-center">HR Representative</th>
                                                                            <th colSpan={3} className="align-center">PRO</th>
                                                                            <th colSpan={3} className="align-center">Head Of HR</th>
                                                                            <th colSpan={3} className="align-center">CEO</th>
                                                                            <th colSpan={2} className="align-center">Location</th>
                                                                            <th colSpan={2} className="align-center">Documents (Trade License, Decree ..)</th>
                                                                            <th rowSpan={2} className="align-center">View the documents</th>
                                                                            <th rowSpan={2} className="align-center comments_th">Comment</th>
                                                                            <th rowSpan={2} className="align-center action_th">Action</th>
                                                                        </tr>
                                                                        <tr className="HRtableS-row">
                                                                            <th>Name</th>
                                                                            <th>Contact Number</th>
                                                                            <th>Email</th>
                                                                            <th>Name</th>
                                                                            <th>Contact Number</th>
                                                                            <th>Email</th>
                                                                            <th>Name</th>
                                                                            <th>Contact Number</th>
                                                                            <th>Email</th>
                                                                            <th>Name</th>
                                                                            <th>Contact Number</th>
                                                                            <th>Email</th>
                                                                            <th>Emirate</th>
                                                                            <th>Coordinates (link/X,Y Coordinates)</th>
                                                                            <th>Establishments Number</th>
                                                                            <th>Upload Documents (Yes/No) <i className='required'>*</i></th>
                                                                        </tr>
                                                                    </thead>
                                                                    <tbody id='outreach_table_tbody'>
                                                                        <tr>
                                                                            <td className="align-center order_index"><input type='text' style={{ display: "none" }} value={moment().format("DDMMYYYY") + "_" + moment().format("hhmmss") + "_" + Math.floor(Math.random() * (9999 - 1000 + 1) + 1000)} id='requestid_000' className='requestid_outreach'></input><span className='order_nos'>1</span></td>
                                                                            <td>


                                                                                <div className="HRtableName"><input type="text" className='partnername form-control' placeholder="Name" /></div>

                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableName">
                                                                                    <select className='service_number form-control'>

                                                                                        <option value="Select">Select</option>
                                                                                        {this.state.Servicedata && this.state.Servicedata.map((item, key) => {
                                                                                            return (
                                                                                                <option value={item.ServiceEnglish}>{item.ServiceEnglish}</option>
                                                                                            )
                                                                                        })}
                                                                                    </select>
                                                                                    <input id="other_service_000"style={{display:"none"}} type="text" className='service_number_other form-control' placeholder="Other Service" />
                                                                                </div>

                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableName"><input type="text" className='hr_rep_name form-control' placeholder="Name" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableContact"><input type="text" className='hr_rep_contact form-control' placeholder="Contact Number" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableEmail"><input type="text" className='hr_rep_email form-control' placeholder="Email" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableName"><input type="text" className='pro_name form-control' placeholder="Name" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableContact"><input type="text" className='pro_contact form-control' placeholder="Contact Number" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableEmail"><input type="text" className='pro_email form-control' placeholder="Email" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableName"><input type="text" className='head_hr_name form-control' placeholder="Name" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableContact"><input type="text" className='head_hr_contact form-control' placeholder="Contact Number" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableEmail"><input type="text" className='head_hr_email form-control' placeholder="Email" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableName"><input type="text" className='ceo_name form-control' placeholder="Name" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableContact"><input type="text" className='ceo_contact form-control' placeholder="Contact Number" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableEmail"><input type="text" className='ceo_email form-control' placeholder="Email" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableEmirate">
                                                                                    <select className='emirate_no form-control'>
                                                                                        <option value="Select">Select</option>
                                                                                        {this.state.Emirates && this.state.Emirates.map((item, key) => {
                                                                                            return (
                                                                                                <option value={item.EmiratesEnglish}>{item.EmiratesEnglish}</option>
                                                                                            )
                                                                                        })}
                                                                                    </select>

                                                                                </div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableCoordinates"><input type="text" className='coordinates form-control' placeholder="Coordinates" /></div>
                                                                            </td>
                                                                            <td>
                                                                                <div className="HRtableEstablishments"><input type="text" className='establishment_no form-control' placeholder="Establishments" /></div>
                                                                            </td>
                                                                            <td className="align-center">
                                                                                <div className="HRSelect">
                                                                                    <select className='attach_file form-control'>
                                                                                        <option value="No">No</option>
                                                                                        <option value="Yes">Yes</option>

                                                                                    </select>
                                                                                </div>
                                                                            </td>
                                                                            <td className="align-center doc_att">
                                                                                <div id='file_uplload_0' style={{ display: 'none' }} className="image-upload afters">
                                                                                    <label htmlFor="fileupload_00" className="img-uploads">
                                                                                        <span><img src={`${this.props.siteurl}/SiteAssets/IMAGES/img/attach-icon-b%20(1).svg`} className="upload_file" />
                                                                                        </span>Upload</label>
                                                                                    <input accept=".pdf,.pptx,.xlsx,.docx,.png,.jpeg,.jpg" id="fileupload_00" multiple className="uploadFile outreach_file form-control" name="file-upload" type="file" />

                                                                                </div>


                                                                                <ul id='attach_file_000' className="imgupload_files after outreact-file-name">



                                                                                </ul>
                                                                            </td>
                                                                            <td className='align-center comments_td'>

                                                                                <textarea style={{ display: "none" }} id='comment_00' className='form-control outreach_comments' disabled></textarea>
                                                                                <div><a href='#' className='add_comment'> <img src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/comment-icon.svg" className="comment-icon"></img>Add</a></div>

                                                                            </td>
                                                                            <td><a href='#'></a></td>

                                                                        </tr>

                                                                    </tbody>
                                                                </table>
                                                            </div>
                                                            <div className="add_btn add_new_report">
                                                                <button onClick={(e) => this.ADD_NEW_Outreach_REPORT(e)}>Add New </button>
                                                            </div>
                                                        </>

                                                    }
                                                </>


                                                <div style={{display:this.state.Outreach_L3_Report==true? "none":"block"}} className='your_commentsblock Req_commentblock'>

                                                    <h4 className="comment_text"> Your Comments </h4>
                                                    <div className="comment_msg relative">
                                                        {/* <div className="sale_manager">  </div> */}
                                                        <textarea className='comment_field' placeholder="Your Comments" id='comments'  ></textarea>
                                                        <p id="error-comments" className='error-validation' style={{ color: "red", display: "none" }}>This field is mandatory</p>


                                                    </div>
                                                </div>

                                            </div>

                                            <div className="create_btn">
                                                {this.state.OutreachPartner == false && this.state.Sgodept == false && this.state.Itdept == false &&
                                                    <button type="button" onClick={() => this.saveData()} className="submit_btn"> Submit </button>
                                                }
                                                {(this.state.OutreachPartner == true && this.state.Outreach_L3_Report == false) &&
                                                    <button type="button" onClick={(e) => this.saveOutreachdata(e)} className="submit_btn outreach"> Submit </button>
                                                }
                                                {(this.state.OutreachPartner == true && this.state.Outreach_L3_Report == true) &&
                                                    <button type="button" onClick={(e) => this.Save_Outreach_Report_Data(e)} className="submit_btn outreach"> Submit </button>
                                                }

                                                {this.state.Sgodept == true &&
                                                    <button type="button" onClick={() => this.saveData1()} className="submit_btn"> Submit </button>
                                                }
                                                {this.state.Itdept == true &&
                                                    <button type="button" onClick={() => this.saveDataitdept()} className="submit_btn"> Submit</button>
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
                    // :
                    // <EtccNewForm newsessionID={""} context={this.props.context} siteurl={this.props.context.pageContext.web.absoluteUrl} description='ddd' itemId={0} graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient}></EtccNewForm>

                }
                {this.state.IsEtccNewFormLoaded == true &&
                    <EtccNewForm newsessionID={""} context={this.props.context} siteurl={this.props.context.pageContext.web.absoluteUrl} description='ddd' itemId={0} graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient}></EtccNewForm>
                }

                {this.state.IsLegalEtccwfthreeEnglishLoaded == true && this.state.IsLegalEtccNewFormEnglishLoaded == false &&
                    <LegalEtccwfthreeEnglish newsessionID={""} itemId={0} siteurl='' context={this.props.context} description='ddd' graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient}></LegalEtccwfthreeEnglish>
                }

            </div>
        );

    }
}   
