import * as React from 'react';
import styles from './Etccwfthree.module.scss';
import { IEtccwfthreeProps } from './IEtccwfthreeProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { SPComponentLoader } from "@microsoft/sp-loader"
import * as $ from "jquery";
import swal from "sweetalert";
import "@pnp/sp/webs";
import { Web } from "@pnp/sp/presets/all";
import * as moment from "moment";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import "@pnp/sp/site-users";
import "@pnp/sp/site-groups";
// import pdfMake from "pdfmake/build/pdfmake";
import "@pnp/sp/site-users/web";
import "datatables.net";
import "datatables.net-buttons";
import "datatables.net-buttons/js/buttons.html5.js";
import "datatables.net-buttons/js/buttons.print.js";
import "datatables.net-dt/css/jquery.dataTables.css";
import "datatables.net-buttons-dt/css/buttons.dataTables.css";
import EtccNewForm from './EtccNewForm';
import EtccViewForm from './EtccViewForm';
import { sp } from "@pnp/sp";
import Swal from 'sweetalert2';
import { autobind } from 'office-ui-fabric-react';
import Editpage from './Editpage';
import * as XLSX from 'xlsx';
import LegalEtccNewFormEnglish from './LegalEtccNewFormEnglish';
import LegalEtccViewFormEnglish from './LegalEtccViewFormEnglish';
import LegalEditpageEnglish from './LegalEditpageEnglish';
import Etccwfthree from './Etccwfthree';
import ArabicDashboard from './ArabicDashboard';
import ReportDashboard from './Report_Dashboard';
var sSearchtext = 'Search :';
var sInfotext = 'Showing _START_ to _END_ of _TOTAL_ entries';
// var sZeroRecordsText = 'No data available in table';
// var sinfoFilteredText = "(filtered from _MAX_ total records)";
// var placeholderkeyword = "Keyword";
var lengthMenutxt = "Show _MENU_ entries";
// var firstpage = "First";
// var Lastpage = "Last";
var Nextpage = "Next";
var Previouspage = "Previous";
// var img = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img";
var img = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img";
var Name;
var sessionid = "";
var OutreachUserName, userLogin = "";
var Outreach_approver = [];
var Currentuserid;
var reqid_already_submitted_survey = [
    "REQ_27062024_032246_4460",
    "REQ_27062024_042130_1839", "REQ_27062024_043123_7124",
    "REQ_05072024_032122_6482", "REQ_15072024_124326_8087",
    "REQ_15072024_012035_4079", "REQ_29072024_083804_3456",
    "REQ_04082024_120817_1941", "REQ_17072024_083442_9319",
    "REQ_17072024_083125_2398", "REQ_29082024_082236_5085",
    "REQ_09092024_031334_7337", "REQ_09092024_010835_1105"
]
// const newweb = Web(
// "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE");
const newweb = Web("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE");


export interface IEtccwfthreestate {
    IsReportDashboardLoaded: boolean;
    Projectstatus: any[];
    Currentposition: string
    CurrentUserName: string;
    SiteLogo: string;
    CurrentUserDesignation: string,
    CurrentUserProfilePic: string,
    IsLegalEditpageEnglishLoaded: boolean;

    IsLegalEtccNewFormEnglishLoaded: boolean;
    IsLegalEtccwfthreeEnglishLoaded: boolean;
    IsLegalEtccViewFormEnglishLoaded: boolean;
    EtccwfthreeId: number;
    DashboardItems: any[];

    data: IDataItem[];

    IsProcessor: boolean,

    Name: string;
    UserId: number;
    EmailId: string;
    IsEtccwfthreeLoaded: Boolean;
    IsEtccNewFormLoaded: boolean;
    OutreachPartnerUser: boolean;
    requeststatus: string;
    EmailAccess: boolean,
    IsComplaintRequestStatus: boolean,
}
interface IDataItem {
    id: number;
    entityname: string;
    nameofentity: string;
    requestid: string;
    employeename: string;
    employeeemail: string;
    ApproverNames: string;
    Created: string;
    RequestCompletionDate: string;
    Status: string;

}





export default class LegalEtccwfthreeEnglish extends React.Component<IEtccwfthreeProps, IEtccwfthreestate, {}> {
    constructor(props: IEtccwfthreeProps, state: IEtccwfthreestate) {
        super(props);

        this.state = {
            IsReportDashboardLoaded: false,
            data: [],
            Projectstatus: [],
            DashboardItems: [],
            IsProcessor: false,

            Name: '',
            UserId: 0,
            EmailId: '',
            Currentposition: "",
            CurrentUserName: "",
            SiteLogo: "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/content.png",
            IsLegalEtccNewFormEnglishLoaded: false,
            IsLegalEtccwfthreeEnglishLoaded: true,
            IsLegalEtccViewFormEnglishLoaded: false,
            EtccwfthreeId: 0,
            IsLegalEditpageEnglishLoaded: false,
            CurrentUserDesignation: "",
            CurrentUserProfilePic: "",
            IsEtccwfthreeLoaded: false,
            IsEtccNewFormLoaded: false,
            OutreachPartnerUser: false,
            requeststatus: "",
            EmailAccess: false,
            IsComplaintRequestStatus: false,

        };
        SPComponentLoader.loadCss("https://maxcdn.bootstrapcdn.com/bootstrap/3.4.1/css/bootstrap.min.css")
        SPComponentLoader.loadCss("https://fonts.gstatic.com")
        SPComponentLoader.loadCss("https://fonts.googleapis.com/css2?family=Kanit:wght@300;400;500;600;700&display=swap")
        SPComponentLoader.loadCss("https://fonts.googleapis.com/css2?family=Kanit:wght@300;400;500;600;700&display=swap")
        SPComponentLoader.loadScript("https://ajax.googleapis.com/ajax/libs/jquery/3.5.1/jquery.min.js")
        SPComponentLoader.loadScript("https://maxcdn.bootstrapcdn.com/bootstrap/3.4.1/js/bootstrap.min.js")

        SPComponentLoader.loadCss('https://maxcdn.bootstrapcdn.com/bootstrap/3.3.7/css/bootstrap.min.css')
        SPComponentLoader.loadCss('https://maxcdn.bootstrapcdn.com/bootstrap/3.3.7/css/bootstrap.min.css')
        SPComponentLoader.loadCss("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/ETCClegal/CSS/style.css?v=503.8")
        SPComponentLoader.loadCss("https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/ETCClegal/CSS/Printstyle.css?v=19.0")


    }
    async componentDidMount(): Promise<void> {
        // this.spLoggedInUserDetails();
        $(".loader_inprogress").show();
        $(".date-dept-eng-content").hide()




        setTimeout(() => {
            $(".loader_inprogress").hide();
            $(".date-dept-eng-content").show()
        }, 4000);
        this.setState({ IsLegalEtccwfthreeEnglishLoaded: true });

        this.setState({ IsEtccwfthreeLoaded: false });
        this.GetCurrentUserDetails();
        // this.GetCurrentUserid()
        this.GetEmailUserAccess();

        this.GetStaticlogo();

        const url: any = new URL(window.location.href);
        const ViewIDValue = url.searchParams.get("ViewID");
        ;


    };

    public async GetCurrentUserid() {
        var Reacthandler = this;
        let curruser = await newweb.currentUser.get().then(async function (res) {
            Currentuserid = res.Id
            await newweb.lists.getByTitle("OutreachPartnerUser").items.select("UserName/Title", "UserName/Id", "Name/Title", "Name/Id", "Name/Title", "Name/Id").filter(`Name/Id eq '${res.Id}'`).orderBy('Created', false).expand("UserName", "Name").get().then(async (result) => {
                if (result.length != 0) {
                    //(result);


                    var OutreachPartnerUser = []
                    result.forEach(item => {
                        item.Name.forEach(element => {
                            OutreachPartnerUser.push({
                                ID: element.Id,
                                Title: element.Title

                            })
                        });
                    })

                    const titles = OutreachPartnerUser.map(user => user.Title);
                    // Join all titles into a single string separated by a delimiter (e.g., comma)
                    OutreachUserName = titles.join('/');

                    //(OutreachUserName);

                    Reacthandler.setState({
                        OutreachPartnerUser: true
                    })
                    await Reacthandler._getListManual(res.Id, "UserisOutreachApprover");

                } else {
                    Reacthandler.setState({
                        OutreachPartnerUser: false
                    })
                    await newweb.lists.getByTitle("OutreachPartnerUser").items.select("UserName/Title", "UserName/Id", "Name/Title", "Name/Id", "Name/Title", "Name/Id").orderBy('Created', false).expand("UserName", "Name").get().then(async (result) => {
                        if (result.length != 0) {
                            // OutreachUserName = result[0].UserName.Title;
                            console.log(result);
                            

                            var OutreachPartnerUser = []
                            result.forEach(item => {
                                item.Name.forEach(element => {
                                    OutreachPartnerUser.push({
                                        ID: element.Id,
                                        Title: element.Title

                                    })
                                });
                            })

                            const titles = OutreachPartnerUser.map(user => user.Title);
                            // Join all titles into a single string separated by a delimiter (e.g., comma)
                            OutreachUserName = titles.join('/');

                           

                        }
                    })
                    await Reacthandler._getListManual(res.Id, "");
                }
            })


        });


        const outreachapprover: any = await newweb.lists.getByTitle("OutreachPartnerUser").items.select("UserName/Title", "UserName/Id", "Name/Title", "Name/Id").orderBy('Created', false).expand("UserName", "Name").getAll();
        if (outreachapprover.length != 0) {

            outreachapprover.forEach(item => {
                item.Name.forEach(element => {
                    Outreach_approver.push(element.Id)
                });
            })

        }
    }

    private async _getManualNoteUserList(id: number) {

        return await newweb.getUserById(id)();
    }
    private async _getCurrentLoggedInUser() {

        return await newweb.currentUser.get()
    }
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
                Name = resultData.d.DisplayName;
                var Designation = resultData.d.Title;
                reacthandler.setState({
                    Name: Name,
                    Currentposition: Designation,
                    UserId: resultData.d.Id,
                    EmailId: CurrentuserEmail,
                    CurrentUserProfilePic: `${urlUsernameProfile}${CurrentuserEmail}`,

                })
                //(resultData)

            },
            error: function (jqXHR, textStatus, errorThrown) {
            }
        }).then(() => {
        })
    }

    public async GetManualCreditNoteDocuments() {

        return await newweb.lists.getByTitle("Document").
            items.select("*", "FileRef", "FileLeafRef").expand("File").getAll();
    };
    public async GetGroup() {

        return await newweb.lists.getByTitle("Legal Department Group").
            items.select("Emails/Id", "Emails/Title", "Group", "Viewingnumber"
            ).expand("Emails").getAll();

    };


    public exportToExcel = () => {



        if (this.state.OutreachPartnerUser == false) {


            const { data } = this.state;
            const wb = XLSX.utils.book_new();

            const wsData = [
                [
                    'Request ID',
                    'Entity Type',
                    'Department',
                    'Name of entity',
                    'Employee Name',
                    'Email Address',
                    'Pending with',
                    'Date of request',
                    'Completion Date',
                    'Status'], // Excel header row
                ...this.state.Projectstatus.map(item =>
                    [
                        item.requestid,
                        item.entityname,
                        item.Department,
                        item.nameofentity,
                        item.employeename,
                        item.employeeemail,
                        (item.ApproverNames == null || item.Status == "مرفوض" || item.Status == "منجز" || item.ApproverNames == undefined) ? "-" : item.ApproverNames,
                        item.Created != null ? moment(item.Created).format("DD/MM/YYYY hh:mm A") : "-",
                        item.RequestCompletionDate != null ?
                            item.RequestCompletionDate : "-",
                        item.Status == "قيد الانتظار" ? "Pending" :
                            item.Status == "مرفوض" ? "Rejected" :
                                item.Status == "منجز" ? "Completed" : item.Status
                    ]),
            ];
            const ws = XLSX.utils.aoa_to_sheet(wsData);
            XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
            XLSX.writeFile(wb, 'exported_data.xlsx');


        } else {
            const { Projectstatus } = this.state;
            const wb = XLSX.utils.book_new();

            const wsData = [
                [
                    'Request ID',
                    'Employee Name',
                    'Job Seeker Name',
                    'Job Seeker Email',
                    'Job Seeker Status',
                    'Jobe Seeker Company/Entity Name',
                    'Level 3',
                    'Requestor/Referral',
                    'Priority',
                    'Education',
                    'Specialization',
                    'Experience',
                    'Emirate',

                    'Date of request',
                    'Complaint Name',
                    'Complaint Contact Number',
                    'Complaint Email Id',
                    'Complaint Status',
                   
                    'Status'], // Excel header row
                ...this.state.Projectstatus.map(items =>
                    [items.requestid,
                    items.employeename,
                    items.Name != null ? items.Name : "-",
                    items.Email != null ? items.Email : "-",
                    items.JobSeekersstatus!=null?items.JobSeekersstatus:"-",
                    items.CompanyEntityName != null ? items.CompanyEntityName : "-",
                  
                    items.LevelThree,
                    items.requestorreferral!=null?items.requestorreferral:"-",
                    items.Category,
                    items.Qualification != "Select" ? items.Qualification : "-",
                    items.Specialization != null ? items.Specialization : "-",
                    items.Experience != "Select" ? items.Experience : "-",
                    items.Emirate != "Select" ? items.Emirate : "-",
                    // (items.ApproverNames == null || items.Status == "مرفوض" || items.Status == "منجز" || items.ApproverNames == undefined) ? "-" : items.ApproverNames,
                    items.Created != null ? moment(items.Created).format("DD/MM/YYYY hh:mm A") : "-",
                    items.ComplaintName!=null?items.ComplaintName:"-",
                    items.ComplaintContact!=null?items.ComplaintContact:'-',
                    items.ComplaintEmail!=null?items.ComplaintEmail:"-",
                    items.ComplaintRequestStatus!=null?items.ComplaintRequestStatus:"-",
                    items.Status == "قيد الانتظار" ? "Pending" :
                        items.Status == "مرفوض" ? "Rejected" :
                            items.Status == "منجز" ? "Completed" : items.Status
                    ]),
            ];

            const ws = XLSX.utils.aoa_to_sheet(wsData);
            XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
            XLSX.writeFile(wb, 'exported_data.xlsx');

            // });
        }
    };

    public loadDataTable() {
        $.fn.dataTable.ext.errMode = "none";
        $(".dt-buttons").hide()
        if (this.state.OutreachPartnerUser == false) {


            // $("#table-exp").DataTable({
            //     ordering: false,
            //     pageLength: 5,
            //     lengthMenu: [
            //         [5, 10, 20, 50, 100, -1],
            //         [5, 10, 20, 50, 100, "All"],
            //     ],
            //     dom: "Blfrtip",
            //     buttons: [
            //         {

            //             header: true,
            //             init: function (dt, node, config) {

            //                 $(node)


            //             },
            //             exportOptions: {
            //                 columns: [0, 1, 2, 3, 4, 5, 6, 7],
            //             },
            //         },
            //     ],
            //     "info": true,
            //     // "pagingType": 'full_numbers',
            //     "language": {
            //         "infoEmpty": sInfotext,
            //         "info": sInfotext,
            //         // "zeroRecords": sZeroRecordsText,
            //         // "infoFiltered": sinfoFilteredText,
            //         "lengthMenu": lengthMenutxt,
            //         "search": sSearchtext,
            //         "paginate": {
            //             // "first": firstpage,
            //             // "last": Lastpage,
            //             "next": Nextpage,
            //             "previous": Previouspage
            //         }
            //     }
            // });

            $("#table-exp").DataTable({
                ordering: false,
                pageLength: 5,
                lengthMenu: [
                    [5, 10, 20, 50, 100, -1],
                    [5, 10, 20, 50, 100, "All"],
                ],
                dom: "Blfrtip",

                initComplete: function () {
                    this.api()
                        .columns()
                        .every(function () {
                            var column = this;
                            var select = $('<select><option value="">All</option></select>')
                                .appendTo($(column.header()).empty())
                                .on("change", function () {
                                    var val = $.fn.dataTable.util.escapeRegex(
                                        ($(this) as any).val()
                                    );

                                    column.search(val ? "^" + val + "$" : "", true, false).draw();
                                });

                            column
                                .data()
                                .unique()
                                .sort()
                                .each(function (d, j) {
                                    select.append('<option value="' + d + '">' + d + "</option>");
                                });
                        });
                },
            } as any);


            $(".dt-buttons").hide()
        } else {
            //  $.fn.dataTable.ext.errMode = "none";

            $("#table-exp").DataTable({
                ordering: false,
                pageLength: 5,
                lengthMenu: [
                    [5, 10, 20, 50, 100, -1],
                    [5, 10, 20, 50, 100, "All"],
                ],
                dom: "Blfrtip",

                initComplete: function () {
                    this.api()
                        .columns()
                        .every(function () {
                            var column = this;
                            var select = $('<select><option value="">All</option></select>')
                                .appendTo($(column.header()).empty())
                                .on("change", function () {
                                    var val = $.fn.dataTable.util.escapeRegex(
                                        ($(this) as any).val()
                                    );

                                    column.search(val ? "^" + val + "$" : "", true, false).draw();
                                });

                            column
                                .data()
                                .unique()
                                .sort()
                                .each(function (d, j) {
                                    select.append('<option value="' + d + '">' + d + "</option>");
                                });
                        });
                },
            } as any);


            $(".dt-buttons").hide()
        }
    }
    public async GetEmailUserAccess() {
        let lstApproverIds = [];
        let userDetails = await this._getCurrentLoggedInUser();


        try {
            let groups = await newweb.currentUser.groups();
            for (var i = 0; i < groups.length; i++) {

                if (groups[i].Title == "Access On Admin Users") {
                    this.setState({ EmailAccess: true });
                }

            }
           
            if (this.state.EmailAccess == true) {
                this._getListAllitems();
            } else {
                this.GetCurrentUserid();
            }

        } catch (error) {
            console.error("Error fetching group users: ", error);
            return null;
        }
        // let lstApproverIds = [];
        // return await newweb.lists.getByTitle("Access On Admin Users").

        //   // return await newweb.lists.getByTitle("Approver Master").
        //   items.select("*", "EmailAcessUser/EMail", "EmailAcessUser/Title").expand("EmailAcessUser").get().then(async (results) => {
        //     console.log(results)
        //     let userDetails = await this._getCurrentLoggedInUser();
        //     // var EmailAcessUser = results[0].EmailAcessUser.split(",")
        //     if (results.length != 0) {

        //       // results[0].EmailAcessUser.forEach(element => {
        //       //     lstApproverIds.push(element.EmailAcessUser)
        //       // for (var k = 0; k < EmailAcessUser.length; k++) {

        //       //   if (EmailAcessUser && EmailAcessUser[k] == userDetails.Email) {
        //       //     // IsRequiredManualList = true;



        //       //     this.setState({ EmailAccess: true })
        //       //   }
        //       // }
        //       for (var k = 0; k < results.length; k++) {
        //         if (results[k].EmailAcessUser && results[k].EmailAcessUser.EMail == userDetails.Email) {
        //           this.setState({ EmailAccess: true })
        //           break;
        //         }

        //       }
        //       if (this.state.EmailAccess == true) {
        //         this._getListAllitems();
        //       } else {
        //     this.GetCurrentUserid();
        //       }

        //     };

        //   });
    }
    public async _getListAllitems() {
        let userDetails = await this._getCurrentLoggedInUser();
        let viewingNumer: string = "";
        await newweb.lists.getByTitle("OutreachPartnerUser").items.select("UserName/Title", "UserName/Id", "Name/Title", "Name/Id", "Name/Title", "Name/Id").orderBy('Created', false).expand("UserName", "Name").get().then(async (result) => {
            if (result.length != 0) {
                var OutreachPartnerUser = []
                result.forEach(item => {
                    item.Name.forEach(element => {
                        OutreachPartnerUser.push({
                            ID: element.Id,
                            Title: element.Title

                        })
                    });
                })

                const titles = OutreachPartnerUser.map(user => user.Title);
                // Join all titles into a single string separated by a delimiter (e.g., comma)
                OutreachUserName = titles.join('/');

               

            }
        })

        let FetchProjectDetails = [];
        var IsRequiredManualList = false;
        await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items
            .orderBy("Created", false).select("*", "Complaint_RequestStatus", "RequestID", "RequestStatus", "RequestCompletionDate", "Id", "WorkFlowStatus", "Status", "Level1", "EntityType", "Created", "NameOfEntity", "EmployeeName", "Approveby", "Approvers/Title", "Approvers/Id",
                "EmployeeEmail", "Author/Id", "PendindWith/Id", "PendindWith/Title", "Author/Title", "Processor/Title", "Processor/Id").expand("Author", "Processor", "Approvers", "PendindWith")
            .getAll().then(async (itemsSort: any[]) => {

                var items = itemsSort.sort((b: any, a: any) =>
                    Date.parse(a.Created) < Date.parse(b.Created) ? -1 : 1);



                if (items.length > 0) {
                    IsRequiredManualList = true;
                    var exportArray = [];
                    for (let i = 0; i < items.length; i++) {
                        var AssignedToArr = [];
                        var AssignedTitle = "";

                      
                       
                
                        if (items[i].Status == "قيد الانتظار") {
                            if (items[i].Processor) {
                                for (var j = 0; j < items[i].Processor.length; j++) {

                                    AssignedToArr.push(items[i].Processor[j].Title)
                                }
                            }

                            if (AssignedToArr.length > 1) {

                                AssignedTitle = AssignedToArr.join(",\n")
                            }
                            else {

                                AssignedTitle = AssignedToArr[0]
                            }
                        } else {
                            AssignedTitle = "-"

                        }

                        var Aiisgnname = "-";
                        var AIGNARRAY = []
                        if (items[i].PendindWith) {
                            for (var j = 0; j < items[i].PendindWith.length; j++) {
                                AIGNARRAY.push(items[i].PendindWith[j].Title)

                            }
                        }
                        if (AIGNARRAY.length > 1) {
                            Aiisgnname = AIGNARRAY.join(",\n")
                        }
                        else {
                            Aiisgnname = AIGNARRAY[0]
                        }
                        if (items[i].Department == 'Partnership and Outreach' || items[i].Department == 'الشراكات والتواصل') {
                            Aiisgnname = OutreachUserName;
                            //(Aiisgnname);

                        }
                        

                            FetchProjectDetails.push({
                                SurveySubmitted: items[i].SurveySubmitted,
                                ComplaintRequestStatus: items[i].Complaint_RequestStatus,
                                Department: items[i].Department,
                                Name: items[i].Name,
                                Email: items[i].Email,
                                CompanyEntityName: items[i].CompanyEntityName,
                                LevelThree: items[i].Level3,
                                Category: items[i].Category != null ? items[i].Category : "-",
                                Qualification: items[i].Qualification != null ? items[i].Qualification : "-",
                                Emirate: items[i].Emirate != null ? items[i].Emirate : "-",
                                Experience: items[i].Experinece != null ? items[i].Experinece : "-",
                                Specialization: items[i].Specialization != null ? items[i].Specialization : "-",
                                requestid: items[i].RequestID,
                                requeststatus: items[i].RequestStatus,
                                requestorreferral: items[i].Requestor,

                                id: items[i].Id,
                                entityname: items[i].EntityType,
                                nameofentity: items[i].NameOfEntity,
                                employeename: items[i].EmployeeName,
                                employeeemail: items[i].EmployeeEmail,
                                Created: items[i].Created,
                                Createdby: items[i].Author.Title,
                                AuthorId: items[i].Author.Id,
                                Status: items[i].Status,
                                WFStatus: items[i].WorkFlowStatus,
                                ApproverNames: Aiisgnname,
                                RequestCompletionDate: items[i].RequestCompletionDate,


                            });

                            exportArray.push({

                                requestid: "" + items[i].RequestID + "", entityname: "" + items[i].EntityType + "", nameofentity: "" + items[i].NameOfEntity + "", employeename: "" + items[i].EmployeeName + "",
                                employeeemail: "" + items[i].EmployeeEmail + "", ApproverNames: "" + AssignedTitle + "", Created: "" + moment(items[i].Created).format("MMM/DD/YYYY H:mm"), RequestCompletionDate: "" + items[i].RequestCompletionDate != null ? moment(items[i].RequestCompletionDate).format("MMM/DD/YYYY H:mm") : "-", Status: "" + items[i].Status + ""
                            });

                        


                    }
                    this.setState({ data: exportArray });





                    this.setState({
                        Projectstatus: FetchProjectDetails,
                        Name: userDetails.Title,
                        UserId: userDetails.Id,
                        EmailId: userDetails.Email,
                    });

                    await this.loadDataTable();




                }
                else {
                    await this.loadDataTable();
                }
            })


    }
    public async _getListManual(useid, usertypes) {
        
        let userDetails = await this._getCurrentLoggedInUser();
        let viewingNumer: string = "";
        let groups = await this.GetGroup();
        for (let j = 0; j < groups.length; j++) {

            if (groups[j].Emails) {
                groups[j].Emails.forEach(element => {

                    if (element.Id == useid) {
                        viewingNumer = groups[j].Viewingnumber;
                    }

                });
            }

        }
       
        if (usertypes == "UserisOutreachApprover") {
            let FetchProjectDetails = [];
            var IsRequiredManualList = false;
            await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items
                .orderBy("Created", false).select("*", "Complaint_RequestStatus", "RequestStatus", "RequestID", "RequestCompletionDate", "Id", "WorkFlowStatus", "Status", "Level1", "EntityType", "Created", "NameOfEntity", "EmployeeName", "Approveby", "Approvers/Title", "Approvers/Id",
                    "EmployeeEmail", "Author/Id", "PendindWith/Id", "PendindWith/Title", "Author/Title", "Processor/Title", "Processor/Id").expand("Author", "Processor", "Approvers", "PendindWith")
                .filter(`Author/Id eq '${useid}' or Processor/Id eq '${useid}' or NextLevelApprover/Id eq '${useid}' or Department eq 'Partnership and Outreach' or Department eq 'الشراكات والتواصل'`).getAll().then(async (itemsSort: any[]) => {

                    var items = itemsSort.sort((b: any, a: any) =>
                        Date.parse(a.Created) < Date.parse(b.Created) ? -1 : 1);

                    if (items.length > 0) {
                       
                        
                        IsRequiredManualList = true;
                        var exportArray = [];
                        for (let i = 0; i < items.length; i++) {
                            var AssignedToArr = [];
                            var AssignedTitle = "";

                            if (items[i].Status == "قيد الانتظار") {
                                if (items[i].Processor) {
                                    for (var j = 0; j < items[i].Processor.length; j++) {

                                        AssignedToArr.push(items[i].Processor[j].Title)
                                    }
                                }

                                if (AssignedToArr.length > 1) {

                                    AssignedTitle = AssignedToArr.join(",\n")
                                }
                                else {

                                    AssignedTitle = AssignedToArr[0]
                                }
                            } else {
                                AssignedTitle = "-"

                            }



                            var Aiisgnname = "-";
                            var AIGNARRAY = []
                            if (items[i].PendindWith) {
                                for (var j = 0; j < items[i].PendindWith.length; j++) {
                                    AIGNARRAY.push(items[i].PendindWith[j].Title)

                                }
                            }
                            if (AIGNARRAY.length > 1) {
                                Aiisgnname = AIGNARRAY.join(",\n")
                            }
                            else {
                                Aiisgnname = AIGNARRAY[0]
                            }

                            if (items[i].Department == 'Partnership and Outreach' || items[i].Department == 'الشراكات والتواصل') {
                                Aiisgnname = OutreachUserName;
                                console.log(items[i],+"="+`${i}`);
                            }

                            if (items[0].ComplaintRequestStatus == "Closed"
                            ) {
                                this.setState({
                                    IsComplaintRequestStatus: true
                                })
                            }
                            FetchProjectDetails.push({
                                SurveySubmitted: items[i].SurveySubmitted,
                                Department: items[i].Department,
                                ComplaintRequestStatus: items[i].Complaint_RequestStatus,
                                requeststatus: items[i].RequestStatus,
                                requestorreferral: items[i].Requestor,

                                Name: items[i].Name,
                                Email: items[i].Email,
                                CompanyEntityName: items[i].CompanyEntityName,
                                LevelThree: items[i].Level3,
                                Category: items[i].Category != null ? items[i].Category : "-",
                                Qualification: items[i].Qualification != null ? items[i].Qualification : "-",
                                Emirate: items[i].Emirate != null ? items[i].Emirate : "-",
                                Experience: items[i].Experinece != null ? items[i].Experinece : "-",
                                Specialization: items[i].Specialization != null ? items[i].Specialization : "-",
                                requestid: items[i].RequestID,
                                id: items[i].Id,
                                entityname: items[i].EntityType,
                                nameofentity: items[i].NameOfEntity,
                                employeename: items[i].EmployeeName,
                                employeeemail: items[i].EmployeeEmail,
                                Created: items[i].Created,
                                Createdby: items[i].Author.Title,
                                AuthorId: items[i].Author.Id,
                                Status: items[i].Status,
                                WFStatus: items[i].WorkFlowStatus,
                                ApproverNames: Aiisgnname,
                                RequestCompletionDate: items[i].RequestCompletionDate,
                                ComplaintName: items[i].ComplaintName,
                                ComplaintContact: items[i].ComplaintContact,
                                ComplaintEmail: items[i].ComplaintEmail,
                                RequestStatus: items[i].RequestStatus,
                                JobSeekersstatus: items[i].JobSeekersstatus,

                            });

                            exportArray.push({

                                requestid: "" + items[i].RequestID + "", entityname: "" + items[i].EntityType + "", nameofentity: "" + items[i].NameOfEntity + "", employeename: "" + items[i].EmployeeName + "",
                                employeeemail: "" + items[i].EmployeeEmail + "", ApproverNames: "" + AssignedTitle + "", Created: "" + moment(items[i].Created).format("MMM/DD/YYYY H:mm"), RequestCompletionDate: "" + items[i].RequestCompletionDate != null ? moment(items[i].RequestCompletionDate).format("MMM/DD/YYYY H:mm") : "-", Status: "" + items[i].Status + ""
                            });




                        }
                        this.setState({ data: exportArray });





                        this.setState({
                            Projectstatus: FetchProjectDetails,
                            Name: userDetails.Title,
                            UserId: useid,
                            EmailId: userDetails.Email,
                        });

                        await this.loadDataTable();




                    }
                    else {
                        await this.loadDataTable();
                    }
                })
        } else {



            let FetchProjectDetails = [];
            var IsRequiredManualList = false;
            await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items
                .orderBy("Created", false).select("*", "Complaint_RequestStatus", "RequestID", "RequestStatus", "JobSeekersstatus", "RequestCompletionDate", "Id", "WorkFlowStatus", "Status", "Level1", "EntityType", "Created", "NameOfEntity", "EmployeeName", "Approveby", "Approvers/Title", "Approvers/Id",
                    "EmployeeEmail", "Author/Id", "PendindWith/Id", "PendindWith/Title", "Author/Title", "Processor/Title", "Processor/Id").expand("Author", "Processor", "Approvers", "PendindWith")
                .filter(`Author/Id eq '${useid}' or Processor/Id eq '${useid}' or NextLevelApprover/Id eq '${useid}'`).getAll().then(async (itemsSort: any[]) => {

                    var items = itemsSort.sort((b: any, a: any) =>
                        Date.parse(a.Created) < Date.parse(b.Created) ? -1 : 1);
                    if (items.length > 0) {
                        IsRequiredManualList = true;
                        var exportArray = [];
                        for (let i = 0; i < items.length; i++) {
                            var AssignedToArr = [];
                            var AssignedTitle = "";

                            let levels = viewingNumer.split('\n');
                            levels.forEach(element => {
                                if (items[i].Level1.trim() == element.trim()) {
                                    IsRequiredManualList = true;
                                }
                            })
                            // if (items[i].Author && items[i].Author.Id == userDetails.Id) {
                            //   IsRequiredManualList = true;
                            // }
                            if (items[i].Status == "قيد الانتظار") {
                                if (items[i].Processor) {
                                    for (var j = 0; j < items[i].Processor.length; j++) {

                                        AssignedToArr.push(items[i].Processor[j].Title)
                                    }
                                }

                                if (AssignedToArr.length > 1) {

                                    AssignedTitle = AssignedToArr.join(",\n")
                                }
                                else {

                                    AssignedTitle = AssignedToArr[0]
                                }
                            } else {
                                AssignedTitle = "-"

                            }



                            var Aiisgnname = "-";
                            var AIGNARRAY = []
                            if (items[i].PendindWith) {
                                for (var j = 0; j < items[i].PendindWith.length; j++) {
                                    AIGNARRAY.push(items[i].PendindWith[j].Title)

                                }
                            }
                            if (AIGNARRAY.length > 1) {
                                Aiisgnname = AIGNARRAY.join(",\n")
                            }
                            else {
                                Aiisgnname = AIGNARRAY[0]
                            }
                            if (items[i].Department == 'Partnership and Outreach' || items[i].Department == 'الشراكات والتواصل') {
                                Aiisgnname = OutreachUserName;
                               console.log(Aiisgnname);
                               

                            }
                            if (IsRequiredManualList) {

                                FetchProjectDetails.push({
                                    SurveySubmitted: items[i].SurveySubmitted,
                                    ComplaintRequestStatus: items[i].Complaint_RequestStatus,
                                    Department: items[i].Department,
                                    Name: items[i].Name,
                                    Email: items[i].Email,
                                    CompanyEntityName: items[i].CompanyEntityName,
                                    LevelThree: items[i].Level3,
                                    Category: items[i].Category != null ? items[i].Category : "-",
                                    Qualification: items[i].Qualification != null ? items[i].Qualification : "-",
                                    Emirate: items[i].Emirate != null ? items[i].Emirate : "-",
                                    Experience: items[i].Experinece != null ? items[i].Experinece : "-",
                                    Specialization: items[i].Specialization != null ? items[i].Specialization : "-",
                                    requestid: items[i].RequestID,
                                    requeststatus: items[i].RequestStatus,
                                    requestorreferral: items[i].Requestor,

                                    id: items[i].Id,
                                    entityname: items[i].EntityType,
                                    nameofentity: items[i].NameOfEntity,
                                    employeename: items[i].EmployeeName,
                                    employeeemail: items[i].EmployeeEmail,
                                    Created: items[i].Created,
                                    Createdby: items[i].Author.Title,
                                    AuthorId: items[i].Author.Id,
                                    Status: items[i].Status,
                                    WFStatus: items[i].WorkFlowStatus,
                                    ApproverNames: Aiisgnname,
                                    RequestCompletionDate: items[i].RequestCompletionDate,


                                });

                                exportArray.push({

                                    requestid: "" + items[i].RequestID + "", entityname: "" + items[i].EntityType + "", nameofentity: "" + items[i].NameOfEntity + "", employeename: "" + items[i].EmployeeName + "",
                                    employeeemail: "" + items[i].EmployeeEmail + "", ApproverNames: "" + AssignedTitle + "", Created: "" + moment(items[i].Created).format("MMM/DD/YYYY H:mm"), RequestCompletionDate: "" + items[i].RequestCompletionDate != null ? moment(items[i].RequestCompletionDate).format("MMM/DD/YYYY H:mm") : "-", Status: "" + items[i].Status + ""
                                });

                            }


                        }
                        this.setState({ data: exportArray });





                        this.setState({
                            Projectstatus: FetchProjectDetails,
                            Name: userDetails.Title,
                            UserId: useid,
                            EmailId: userDetails.Email,
                        });

                        await this.loadDataTable();




                    }
                    else {
                        await this.loadDataTable();
                    }
                })
        }

    }
    // @autobind
    public _LoadedArabicRequest() {

        if (!this.state.IsEtccwfthreeLoaded)
            this.setState({ IsEtccwfthreeLoaded: true });
        // this.setState({ IsNafisEtccWf5ArabicFormLoaded: false });
        // this.setState({ IsEtccNewFormLoaded: false });
        this.setState({ IsLegalEtccwfthreeEnglishLoaded: false });
        //return;
    }
    // @autobind
    private async _LoadedManualCreditRequest() {

        if (!this.state.IsLegalEtccNewFormEnglishLoaded)
            this.setState({
                IsLegalEtccNewFormEnglishLoaded: true,
                IsLegalEtccwfthreeEnglishLoaded: false,
                IsEtccwfthreeLoaded: false,
                IsEtccNewFormLoaded: false
            });



        // return;
    }
    private async _LoadSalesForm(e, id) {

        if (!this.state.IsLegalEtccViewFormEnglishLoaded) {
            this.setState({ EtccwfthreeId: id });
            this.setState({ IsLegalEtccViewFormEnglishLoaded: true });
            this.setState({ IsLegalEtccwfthreeEnglishLoaded: false });
        }
        return;
    }
    private async _LoadEditForm(e, id) {

        if (!this.state.IsLegalEtccViewFormEnglishLoaded) {
            this.setState({ EtccwfthreeId: id });
            this.setState({ IsLegalEditpageEnglishLoaded: true });
            this.setState({ IsLegalEtccwfthreeEnglishLoaded: false });
        }
        return;
    }
    public GetStaticlogo() {
        var reacthandler = this;

        $.ajax({
            // url: `https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/_api/web/lists/getbytitle('Logo Master')/items?$select=SiteLogo,ID&$top=1&$orderby=Created desc`,
            url: `https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/_api/web/lists/getbytitle('Legal Department Logo Master')/items?$select=SiteLogo,ID&$top=1&$orderby=Created desc`,

            type: "GET",
            headers: { 'Accept': 'application/json; odata=verbose;' },
            success: function (resultData) {
                ////(resultData);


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

    public ShowUserDetailBlock() {
        $(".user-profile-details").show()
    }

    public CloseUserDetailsBlock() {
        $(".user-profile-details").hide()
    }

    public async Add_dynamic_permission() {
        const siteUrl = "https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/";
        const groupName = "Dynamic Etcc Member Group";
        sp.setup({ sp: { baseUrl: siteUrl } });
        await newweb.siteGroups.getByName(groupName).users.add(userLogin);

    }

    public async Delete_Tr_List_Data(dataitemid, event, reqid) {
        event.preventDefault();
        this.Add_dynamic_permission().then(async () => {
            swal({
                title: "Are you sure?",
                text: "You want to delete this request!",
                icon: "warning",
                buttons: ["No", "Yes"],
                dangerMode: true,
            } as any).then(async (willadd) => {
                if (willadd) {
                    // swal({
                    //     text: "Please wait and do not refresh the page, the file is being prepared",
                    //     button: false,
                    //     closeOnClickOutside: false,
                    // } as any)

                    await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items.getById(dataitemid).delete().then(() => {

                        swal({
                            title: 'Deleted successfully',
                            icon: "success",
                            buttons: [false],
                            timer: 1500
                        }).then(() => {
                            location.reload()
                        })

                    })
                }
            })

        })


    }
    public _updatetranstionlist(event, id, requestid) {
        this.Add_dynamic_permission().then(async () => {
            swal({
                title: "Are you sure?",
                text: "You want to send survey form link to this request ?",
                icon: "warning",
                buttons: ["No", "Yes"],
                dangerMode: true,
            } as any).then(async (willadd) => {
                if (willadd) {
                    swal({
                        text: "Please wait and do not refresh the page, the file is being prepared",
                        button: false,
                        closeOnClickOutside: false,
                    } as any)

                    await newweb.lists.getByTitle("Legal Department Requestor Information Transaction").items.getById(id).update({

                        Complaint_RequestStatus: "Closed",
                        WorkFlowStatus: "Updated by Etcc PartnerShip",
                        Status: "منجز",

                    }).then(() => {
                        this.addworkflowhistrydata(requestid)

                    })
                }
            })

        })

    }



    public addworkflowhistrydata(requestid) {

        var teaxtvalues = "محدث"//Updated
        var userid = [this.state.UserId]
        newweb.lists.getByTitle("Legal Department Work Flow History")
            .items.add({
                RequestID: requestid,
                ActionTakenOn: moment().format("MMM/DD/YYYY H:mm A"),
                ActionTakenById: Currentuserid,
                AssignedToId: {
                    results: Outreach_approver
                },
                Status: "محدث",
                CurrentPosition: this.state.Currentposition,
                Department: "-",
                ApproverLevel: 'Approver'
            }).then(() => {
                swal({
                    title: 'Survey form link sent successfully!',
                    icon: "success",
                    buttons: [false],
                    timer: 1500
                }).then(() => {
                    location.reload()
                })

            })
    }


    private async _LoadedReportRequest() {

        if (!this.state.IsReportDashboardLoaded)
            this.setState({
                IsReportDashboardLoaded: true,
                IsLegalEtccwfthreeEnglishLoaded: false,

            });



        // return;
    }
    public render(): React.ReactElement<IEtccwfthreeProps> {
        return (


            <>
                <div className='date-dept-eng-content'>





                    {this.state.IsLegalEtccNewFormEnglishLoaded == false && this.state.IsLegalEtccwfthreeEnglishLoaded == true &&

                        <div id="englishform" className={this.state.IsLegalEtccwfthreeEnglishLoaded == true ? "" : "arabic"}>
                            <header>




                                <div className="container clearfix">
                                    <div className="logo">

                                        <a href="#"> <img src={this.state.SiteLogo} alt="image" /> </a>
                                    </div>

                                    <div className="notification-part">
                                        <ul onClick={() => this.ShowUserDetailBlock()} onMouseLeave={() => this.CloseUserDetailsBlock()}>
                                            <li> <span> {this.state.Name} </span> </li>
                                            <li > <a href="#"> <img className="user_img" src={this.state.CurrentUserProfilePic} alt="image" /> </a> </li>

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
                                    <div className="dashboard-wrap">
                                        <div className="heading-block clearfix">
                                            <h2>Service catalogue
                                                <div className='language'> <a href="#" onClick={() => this._LoadedArabicRequest()} > Change To Arabic</a></div>

                                            </h2>
                                            <ul className="req_info_btn">
                                                <li> <a href="#" onClick={() => this._LoadedManualCreditRequest()} >  Request Form</a></li>
                                                <li> <a href="#" onClick={() => this._LoadedReportRequest()} >  Report Dashboard</a></li>

                                            </ul>
                                        </div>

                                        <div className="tab-content">
                                            <div id="home" className="tab-pane fade in active">
                                                <div className="three-blocks-wrap">
                                                    <div className="row">
                                                        <div className="col-md-4">
                                                            <div className="three-blocks">
                                                                <div className="three-blocks-img">
                                                                    <img src={img + "/Approved.svg"} alt="image" />
                                                                </div>
                                                                <div className="three-blocks-desc">
                                                                    <h3> {this.state.Projectstatus.filter(x => x.Status == 'منجز').length}</h3>

                                                                    <p>Total Completed</p>
                                                                </div>

                                                            </div>
                                                        </div>
                                                        <div className="col-md-4">
                                                            <div className="three-blocks">
                                                                <div className="three-blocks-img">
                                                                    <img src={img + "/pending.svg"} alt="image" />
                                                                </div>
                                                                <div className="three-blocks-desc">
                                                                    <h3> {this.state.Projectstatus.filter(x => x.Status == 'قيد الانتظار').length}</h3>

                                                                    <p> Total Pending</p>
                                                                </div>

                                                            </div>
                                                        </div>
                                                        <div className="col-md-4">
                                                            <div className="three-blocks">
                                                                <div className="three-blocks-img">
                                                                    <img src={img + "/rejected.svg"} alt="image" />
                                                                </div>
                                                                <div className="three-blocks-desc">
                                                                    <h3> {this.state.Projectstatus.filter(x => x.Status == 'مرفوض').length}</h3>

                                                                    <p> Total Rejected</p>
                                                                </div>
                                                            </div>
                                                        </div>
                                                    </div>
                                                </div>
                                                <div className="table-wrap">

                                                    <div className="excel_block">
                                                        <button onClick={this.exportToExcel}>Export to  </button>
                                                        <img onClick={this.exportToExcel} src="https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/excel.svg" alt="Excel" />

                                                    </div>

                                                    <div className="table-responsive">
                                                        {this.state.OutreachPartnerUser == false &&

                                                            <table id="table-exp" className="table etcc_dash_table filter_table_data">
                                                                <thead>
                                                                    <tr>

                                                                        <th className="req_id">Request ID</th>
                                                                        <th className="entity_name">Entity Type</th>
                                                                        <th className="entity_name">Department</th>
                                                                        <th className="emp_position"> Name Of Entity/Department</th>
                                                                        <th className="date_req"> Employee Name</th>
                                                                        <th className="type_info">  Email Address </th>
                                                                        <th className="type_info">  Pending with </th>
                                                                        <th className="type_info creationdate">Date of Request</th>
                                                                        <th className="type_info conpletiondate">Completion Date</th>

                                                                        <th className="text-center status"> Status </th>
                                                                        <th className="text-center action_th"> Action  </th>
                                                                    </tr>
                                                                </thead>
                                                                <thead>
                                                                    <tr>

                                                                        <th className="req_id">Request ID</th>
                                                                        <th className="entity_name">Entity Type</th>
                                                                        <th className="entity_name">Department</th>
                                                                        <th className="emp_position"> Name Of Entity/Department</th>
                                                                        <th className="date_req"> Employee Name</th>
                                                                        <th className="type_info">  Email Address </th>
                                                                        <th className="type_info">  Pending with </th>
                                                                        <th className="type_info creationdate">Date of Request</th>
                                                                        <th className="type_info conpletiondate">Completion Date</th>

                                                                        <th className="text-center status"> Status </th>
                                                                        <th className="text-center action_th"> Action  </th>
                                                                    </tr>
                                                                </thead>


                                                                <tbody id='SpfxDatatableBody'>
                                                                    {this.state.Projectstatus && this.state.Projectstatus.map((item, i) => {
                                                                        var status = "";


                                                                        if (this.state.IsEtccwfthreeLoaded == false) {//english
                                                                            if (item.Status == "قيد الانتظار") {
                                                                                status = "Pending"
                                                                            }

                                                                            if (item.Status == "مرفوض") {
                                                                                status = "Rejected"
                                                                            }

                                                                            if (item.Status == "منجز") {
                                                                                status = "Completed"
                                                                            }
                                                                        };


                                                                        if (item.WFStatus === "تم رد الطلب") {
                                                                            if (this.state.UserId === item.AuthorId) {
                                                                                return (<tr key={i}>
                                                                                    {/* <td>{item.id}</td> */}
                                                                                    <td>{item.requestid}</td>
                                                                                    {/* <td>{moment(item.date).format("MMM/DD/YYYY")}</td> */}

                                                                                    <td>{item.entityname}</td>
                                                                                    <td>{item.Department}</td>
                                                                                    {/* <td>{item.Createdby}</td> */}
                                                                                    <td>{item.nameofentity}</td>
                                                                                    <td>{item.employeename}</td>
                                                                                    <td>{item.employeeemail}</td>
                                                                                    <td>{item.Createdby}</td>
                                                                                    <td>{moment(item.Created).format("MMM/DD/YYYY H:mm")}</td>

                                                                                    <td>{item.RequestCompletionDate != null ? moment(item.RequestCompletionDate).format("MMM/DD/YYYY H:mm") : "-"}</td>



                                                                                    <td className={`status text-center ${status == "قيد الانتظار" ? "pending" : status == "Pending" ? "pending" :
                                                                                        status == "مرفوض" ? "rejected" : status == "Rejected" ? "rejected" : "completed"} `}>{status}</td>
                                                                                    <td className='text-center'>
                                                                                        <div>
                                                                                            <a href='#' title='Edit Request' onClick={() => this._LoadEditForm(event, item.requestid)}>
                                                                                                <img className="edit_img" src={img + "/view.svg"} alt="image" /> </a></div>
                                                                                    </td>



                                                                                </tr>)
                                                                            }
                                                                            else {
                                                                                return (
                                                                                    <tr key={i}>

                                                                                        <td>{item.requestid}</td>


                                                                                        <td>{item.entityname}</td>
                                                                                        <td>{item.Department}</td>


                                                                                        <td>{item.nameofentity}</td>
                                                                                        <td>{item.employeename}</td>
                                                                                        <td>{item.employeeemail}</td>

                                                                                        <td>{item.Createdby}</td>
                                                                                        <td>{moment(item.Created).format("MMM/DD/YYYY H:mm")}</td>

                                                                                        <td>{item.RequestCompletionDate != null ? moment(item.RequestCompletionDate).format("MMM/DD/YYYY H:mm") : "-"}</td>

                                                                                        <td className={`status text-center ${status == "قيد الانتظار" ? "pending" : status == "Pending" ? "pending" :
                                                                                            status == "مرفوض" ? "rejected" : status == "Rejected" ? "rejected" : "completed"} `}>{status}</td>

                                                                                        <td className='text-center'>
                                                                                            <div><a href='#' title='View Request' onClick={() => this._LoadSalesForm(event, item.requestid)}>
                                                                                                <img className="view_img" src={img + "/view.svg"} alt="image" /> </a></div>
                                                                                        </td>



                                                                                    </tr>
                                                                                )
                                                                            }

                                                                        } else {

                                                                            return [
                                                                                <tr key={i}>

                                                                                    <td>{item.requestid}</td>


                                                                                    <td>{item.entityname}</td>
                                                                                    <td>{item.Department}</td>

                                                                                    <td>{item.nameofentity}</td>
                                                                                    <td>{item.employeename}</td>
                                                                                    <td>{item.employeeemail}</td>
                                                                                    <td>{item.Status == "منجز" ? "-" : item.ApproverNames}</td>
                                                                                    <td>{moment(item.Created).format("MMM/DD/YYYY H:mm")}</td>

                                                                                    <td>{item.RequestCompletionDate != null ? moment(item.RequestCompletionDate).format("MMM/DD/YYYY H:mm") : "-"}</td>

                                                                                    <td className={`status text-center ${status == "قيد الانتظار" ? "pending" : status == "Pending" ? "pending" :
                                                                                        status == "مرفوض" ? "rejected" : status == "Rejected" ? "rejected" : "completed"} `}>{status}</td>


                                                                                    <td className='text-center'>
                                                                                        <div>
                                                                                            <a href='#' title='View Request' onClick={() => this._LoadSalesForm(event, item.requestid)}>
                                                                                                <img className="view_img" src={img + "/view.svg"} alt="image" /> </a></div>
                                                                                    </td>
                                                                                </tr>
                                                                            ];
                                                                        }
                                                                    })}

                                                                </tbody>


                                                            </table>
                                                        }

                                                        {this.state.OutreachPartnerUser == true &&

                                                            <table id="table-exp" className="table etcc_dash_table filter_table_data">

                                                                <thead>
                                                                    <tr>

                                                                        <th className="req_id">Request ID</th>

                                                                        <th className="date_req"> Employee Name</th>
                                                                        <th className="date_req">Job seeker Name</th>
                                                                        <th className="date_req"> Job seeker Email Address</th>
                                                                        <th className="date_req"> Job seeker Company/Entity Name</th>
                                                                        <th className="job-seeker-name">Job Seeker Status</th>

                                                                        <th className="date_req"> Level 3</th>
                                                                        <th className="date_req"> Requestor/Referral</th>

                                                                        <th className="date_req"> Priority</th>

                                                                        <th className="entity_name">Education </th>
                                                                        <th className="emp_position"> Specialization</th>
                                                                        <th className="type_info"> Experience  </th>
                                                                        <th className="type_info conpletiondate">Emirate</th>
                                                                        <th className="type_info">  Pending with </th>
                                                                        <th className="type_info creationdate">Date of Request</th>

                                                                        <th className="type_info creationdate">Complaint Name</th>
                                                                        <th className="type_info complaintnumber">Complaint Contact Number</th>
                                                                        <th className="type_info creationdate">Complaint Email Id</th>
                                                                        <th className="type_info creationdate">Complaint Status </th>
                                                                        <th className="text-center status"> Status </th>
                                                                        <th className="text-center action_th"> Action  </th>
                                                                        {/* <th className="text-center update_th"> Update  </th> */}

                                                                    </tr>
                                                                </thead>

                                                                <thead>
                                                                    <tr>

                                                                        <th className="req_id">Request ID</th>

                                                                        <th className="date_req"> Employee Name</th>
                                                                        <th className="job-seeker-name">Job Seeker Name</th>
                                                                        <th className="job-seeker-email"> Job Seeker Email Address</th>
                                                                        <th className="jobseeker-entityname"> Job Seeker Company/Entity Name</th>
                                                                        <th className="job-seeker-name">Job Seeker Status</th>

                                                                        <th className="date_req"> Level 3</th>
                                                                        <th className="date_req"> Requestor/Referral</th>

                                                                        <th className="date_req"> Priority</th>
                                                                        <th className="entity_name">Education </th>
                                                                        <th className="emp_position"> Specialization</th>
                                                                        <th className="type_info"> Experience  </th>
                                                                        <th className="type_info conpletiondate">Emirate</th>
                                                                        <th className="type_info">  Pending with </th>
                                                                        <th className="type_info creationdate">Date of Request</th>
                                                                        <th className="type_info creationdate">Complaint Name</th>
                                                                        <th className="type_info complaintnumbers">Complaint Contact Number</th>
                                                                        <th className="type_info creationdate">Complaint Email Id</th>
                                                                        <th className="type_info creationdate">Complaint Status </th>
                                                                        <th className="text-center status"> Status </th>
                                                                        <th className="text-center action_th"> Action  </th>
                                                                        {/* <th className="text-center update_th"> Update  </th> */}

                                                                    </tr>
                                                                </thead>

                                                                <tbody id='SpfxDatatableBody'>
                                                                    {this.state.Projectstatus && this.state.Projectstatus.map((item, i) => {
                                                                        var status = "";
                                                                       //d console.log(item.SurveySubmitted + "---" + item.requestid);
                                                                        //console.log(item.LevelThree + "----" + item.requestid);

                                                                        if (this.state.IsEtccwfthreeLoaded == false) {//english
                                                                            if (item.Status == "قيد الانتظار") {
                                                                                status = "Pending"
                                                                            }

                                                                            if (item.Status == "مرفوض") {
                                                                                status = "Rejected"
                                                                            }

                                                                            if (item.Status == "منجز") {
                                                                                status = "Completed"
                                                                            }
                                                                        };


                                                                        if (item.WFStatus === "تم رد الطلب") {
                                                                            if (this.state.UserId === item.AuthorId) {
                                                                                return (<tr key={i}>

                                                                                    <td>{item.requestid}</td>
                                                                                    <td>{item.employeename}</td>

                                                                                    <td>{item.Name != null ? item.Name : "-"}</td>
                                                                                    <td>{item.Email != null ? item.Email : '-'}</td>
                                                                                    <td>{item.CompanyEntityName != null ? item.CompanyEntityName : "-"}</td>

                                                                                    <td>{item.JobSeekersstatus != null ? item.JobSeekersstatus : "-"}</td>

                                                                                    <td>{item.LevelThree!=null?item.LevelThree:"-"}</td>
                                                                                    <td>{item.requestorreferral != null ? item.requestorreferral : "-"}</td>

                                                                                    <td>{item.Category != "Select" ? item.Category : "-"}</td>
                                                                                    <td>{item.Qualification != "Select" ? item.Qualification : "-"}</td>

                                                                                    <td>{item.Specialization != null ? item.Specialization : "-"}</td>

                                                                                    <td>{item.Experience != "Select" ? item.Experience : "-"}</td>
                                                                                    <td>{item.Emirate != "Select" ? item.Emirate : "-"}</td>
                                                                                    <td>{item.Createdby}</td>

                                                                                    <td>{moment(item.Created).format("MMM/DD/YYYY H:mm")}</td>

                                                                                    <td>{item.ComplaintName != null ? item.ComplaintName : "-"}</td>
                                                                                    <td>{item.ComplaintContact != null ? item.ComplaintContact : "-"}</td>
                                                                                    <td>{item.ComplaintEmail != null ? item.ComplaintEmail : "-"}</td>
                                                                                    <td>{item.RequestStatus != null ? item.RequestStatus : "-"}</td>

                                                                                    <td className={`status text-center ${status == "قيد الانتظار" ? "pending" : status == "Pending" ? "pending" :
                                                                                        status == "مرفوض" ? "rejected" : status == "Rejected" ? "rejected" : "completed"} `}>{status}</td>
                                                                                    <td className='text-center'>
                                                                                        <div>
                                                                                            <a href='#' title='Edit Request' onClick={() => this._LoadEditForm(event, item.requestid)}>
                                                                                                <img className="edit_img" src={img + "/view.svg"} alt="image" /> </a>
                                                                                            <a href='#' title='Delete Request' onClick={(event) => this.Delete_Tr_List_Data(item.id, event, item.requestid)}>
                                                                                                <img className="edit_img" src={img + "/delete.svg"} alt="image" /> </a>
                                                                                            {(item.LevelThree == "Complaint" && item.Status == "منجز" && (item.SurveySubmitted == false || item.SurveySubmitted == null) && !reqid_already_submitted_survey.includes(item.requestid)) ?
                                                                                                <a href='#' title='Survey Request' onClick={() => this._updatetranstionlist(event, item.id, item.requestid)}>
                                                                                                    <img className="edit_img" src={img + "/survey_img.svg"} alt="image" /> </a> :
                                                                                                ""}
                                                                                            {/* {item.Status == "منجز" && item.ComplaintRequestStatus == "Closed" ?
                                                                                                <a href='#' title='Survey Request' onClick={() => this._updatetranstionlist(event, item.id, item.requestid)}>
                                                                                                    <img className="edit_img" src={img + "/survey_img.svg"} alt="image" /> </a> :
                                                                                                ""} */}
                                                                                        </div>
                                                                                    </td>
                                                                                    {/* <td className='text-center'>
                                                                                        {item.LevelThree=="Complaint" &&item.Status=="قيد الانتظار"?
                                                                                    <a href='#' title='Complete Request' onClick={() => this._updatetranstionlist(event,item.id, item.requestid)}>
                                                                                            <img className="edit_img" src={img + "/upload.svg"} alt="image" /> </a>:
                                                                                            "-"}
                                                                                    </td> */}

                                                                                </tr>)
                                                                            }
                                                                            else {
                                                                                return (
                                                                                    <tr key={i}>
                                                                                        <td>{item.requestid}</td>
                                                                                        <td>{item.employeename}</td>
                                                                                        <td>{item.Name != null ? item.Name : "-"}</td>
                                                                                        <td>{item.Email != null ? item.Email : '-'}</td>
                                                                                        <td>{item.CompanyEntityName != null ? item.CompanyEntityName : "-"}</td>
                                                                                        <td>{item.JobSeekersstatus != null ? item.JobSeekersstatus : "-"}</td>

                                                                                        <td>{item.LevelThree!=null?item.LevelThree:"-"}</td>
                                                                                        <td>{item.requestorreferral != null ? item.requestorreferral : "-"}</td>

                                                                                        <td>{item.Category != "Select" ? item.Category : "-"}</td>
                                                                                        <td>{item.Qualification != "Select" ? item.Qualification : "-"}</td>

                                                                                        <td>{item.Specialization != null ? item.Specialization : "-"}</td>

                                                                                        <td>{item.Experience != "Select" ? item.Experience : "-"}</td>
                                                                                        <td>{item.Emirate != "Select" ? item.Emirate : "-"}</td>
                                                                                        <td>{item.Createdby}</td>
                                                                                        <td>{moment(item.Created).format("MMM/DD/YYYY H:mm")}</td>

                                                                                        <td>{item.ComplaintName != null ? item.ComplaintName : "-"}</td>
                                                                                        <td>{item.ComplaintContact != null ? item.ComplaintContact : "-"}</td>
                                                                                        <td>{item.ComplaintEmail != null ? item.ComplaintEmail : "-"}</td>
                                                                                        <td>{item.RequestStatus != null ? item.RequestStatus : "-"}</td>

                                                                                        <td className={`status text-center ${status == "قيد الانتظار" ? "pending" : status == "Pending" ? "pending" :
                                                                                            status == "مرفوض" ? "rejected" : status == "Rejected" ? "rejected" : "completed"} `}>{status}</td>
                                                                                        <td className='text-center'>
                                                                                            <div>
                                                                                                <a href='#' title='View Request' onClick={() => this._LoadSalesForm(event, item.requestid)}>
                                                                                                    <img className="view_img" src={img + "/view.svg"} alt="image" /> </a>

                                                                                                <a href='#' title='Delete Request' onClick={(event) => this.Delete_Tr_List_Data(item.id, event, item.requestid)}>
                                                                                                    <img className="edit_img" src={img + "/delete.svg"} alt="image" /> </a>

                                                                                                {(item.LevelThree == "Complaint" && item.Status == "منجز" && (item.SurveySubmitted == false || item.SurveySubmitted == null) && !reqid_already_submitted_survey.includes(item.requestid)) ?
                                                                                                    <a href='#' title='Survey Request' onClick={() => this._updatetranstionlist(event, item.id, item.requestid)}>
                                                                                                        <img className="edit_img" src={img + "/survey_img.svg"} alt="image" /> </a> :
                                                                                                    ""}
                                                                                                {/* {item.Status == "منجز" && item.ComplaintRequestStatus == "Closed" ?
                                                                                                    <a href='#' title='Survey Request' onClick={() => this._updatetranstionlist(event, item.id, item.requestid)}>
                                                                                                        <img className="edit_img" src={img + "/survey_img.svg"} alt="image" /> </a> :
                                                                                                    ""} */}
                                                                                            </div>
                                                                                        </td>
                                                                                        {/* 
                                                                                        <td className='text-center'>
                                                                                        {item.LevelThree=="Complaint"&& item.Status=="قيد الانتظار"?
                                                                                    <a href='#' title='Complete Request' onClick={() => this._updatetranstionlist(event,item.id, item.requestid)}>
                                                                                            <img className="edit_img" src={img + "/upload.svg"} alt="image" /> </a>:
                                                                                            "-"}
                                                                                    </td> */}

                                                                                    </tr>
                                                                                )
                                                                            }

                                                                        } else {

                                                                            return (
                                                                                <tr key={i}>
                                                                                    <td>{item.requestid}</td>
                                                                                    <td>{item.employeename}</td>
                                                                                    <td>{item.Name != null ? item.Name : "-"}</td>
                                                                                    <td>{item.Email != null ? item.Email : '-'}</td>
                                                                                    <td>{item.CompanyEntityName != null ? item.CompanyEntityName : "-"}</td>
                                                                                    <td>{item.JobSeekersstatus != null ? item.JobSeekersstatus : "-"}</td>

                                                                                    <td>{item.LevelThree!=null?item.LevelThree:"-"}</td>
                                                                                    <td>{item.requestorreferral != null ? item.requestorreferral : "-"}</td>

                                                                                    <td>{item.Category != "Select" ? item.Category : "-"}</td>
                                                                                    <td>{item.Qualification != "Select" ? item.Qualification : "-"}</td>

                                                                                    <td>{item.Specialization != null ? item.Specialization : "-"}</td>

                                                                                    <td>{item.Experience != "Select" ? item.Experience : "-"}</td>
                                                                                    <td>{item.Emirate != "Select" ? item.Emirate : "-"}</td>
                                                                                    <td>{item.Status == "منجز" ? "-" : item.ApproverNames}</td>
                                                                                    <td>{moment(item.Created).format("MMM/DD/YYYY H:mm")}</td>

                                                                                    <td>{item.ComplaintName != null ? item.ComplaintName : "-"}</td>
                                                                                    <td>{item.ComplaintContact != null ? item.ComplaintContact : "-"}</td>
                                                                                    <td>{item.ComplaintEmail != null ? item.ComplaintEmail : "-"}</td>
                                                                                    <td>{item.RequestStatus != null ? item.RequestStatus : "-"}</td>

                                                                                    <td className={`status text-center ${status == "قيد الانتظار" ? "pending" : status == "Pending" ? "pending" :
                                                                                        status == "مرفوض" ? "rejected" : status == "Rejected" ? "rejected" : "completed"} `}>{status}</td>

                                                                                    <td className='text-center'>
                                                                                        <div>
                                                                                            <a href='#' title='View Request' onClick={() => this._LoadSalesForm(event, item.requestid)}>
                                                                                                <img className="view_img" src={img + "/view.svg"} alt="image" /> </a>
                                                                                            <a href='#' title='Delete Request' onClick={(event) => this.Delete_Tr_List_Data(item.id, event, item.requestid)}>
                                                                                                <img className="edit_img" src={img + "/delete.svg"} alt="image" /> </a>
                                                                                            {(item.LevelThree == "Complaint" && item.Status == "منجز" && (item.SurveySubmitted == false || item.SurveySubmitted == null) && !reqid_already_submitted_survey.includes(item.requestid)) ?
                                                                                                <a href='#' title='Survey Request' onClick={() => this._updatetranstionlist(event, item.id, item.requestid)}>
                                                                                                    <img className="edit_img" src={img + "/survey_img.svg"} alt="image" /> </a> :
                                                                                                ""}
                                                                                            {/* {item.Status == "منجز" && item.ComplaintRequestStatus == "Closed" ?
                                                                                                <a href='#' title='Survey Request' onClick={() => this._updatetranstionlist(event, item.id, item.requestid)}>
                                                                                                    <img className="edit_img" src={img + "/survey_img.svg"} alt="image" /> </a> :""} */}
                                                                                        </div>
                                                                                    </td>
                                                                                    {/* <td className='text-center'>
                                                                                    {(item.LevelThree=="Compliant" &&(item.ComplaintRequestStatus!="Closed"||item.ComplaintRequestStatus!="مغلق")) ?

                                                                                    {item.LevelThree=="Complaint" && item.Status=="قيد الانتظار" ?
                                                                                    <a href='#' title='Complete Request' onClick={() => this._updatetranstionlist(event,item.id, item.requestid)}>
                                                                                            <img className="edit_img" src={img + "/upload.svg"} alt="image" /> </a>:
                                                                                            "-"}
                                                                                    </td> */}
                                                                                </tr>
                                                                            );
                                                                        }
                                                                    })}

                                                                </tbody>


                                                            </table>
                                                        }
                                                    </div>
                                                </div>
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </section>
                        </div>
                    }

                    {this.state.IsLegalEtccNewFormEnglishLoaded == true &&
                        <LegalEtccNewFormEnglish newsessionID={""} context={this.props.context} siteurl={this.props.context.pageContext.web.absoluteUrl} description='ddd' itemId={0} graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient}></LegalEtccNewFormEnglish>
                    }
                    {this.state.IsLegalEtccViewFormEnglishLoaded == true &&
                        <LegalEtccViewFormEnglish newsessionID={""} itemId={this.state.EtccwfthreeId} context={this.props.context} siteurl={this.props.context.pageContext.web.absoluteUrl} description='ddd' graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient} ></LegalEtccViewFormEnglish>
                    }
                    {this.state.IsLegalEditpageEnglishLoaded == true &&
                        <LegalEditpageEnglish newsessionID={""} itemId={this.state.EtccwfthreeId} context={this.props.context} siteurl={this.props.context.pageContext.web.absoluteUrl} description='ddd' graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient} ></LegalEditpageEnglish>
                    }
                    {this.state.IsEtccwfthreeLoaded == true && this.state.IsLegalEtccwfthreeEnglishLoaded == false &&
                        <ArabicDashboard newsessionID={""} itemId={0} siteurl='' context={this.props.context} description='ddd' graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient}></ArabicDashboard>
                    }

                    {this.state.IsReportDashboardLoaded == true && this.state.IsLegalEtccwfthreeEnglishLoaded == false &&
                        <ReportDashboard newsessionID={""} itemId={0} siteurl='' context={this.props.context} description='ddd' graphClient={this.props.graphClient} spHttpClient={this.props.spHttpClient}></ReportDashboard>
                    }
                </div>

                <div className='loader_inprogress'>
                    <img src='https://remodigital.sharepoint.com/sites/Remo/RemoSolutions/ETCC/ETCCWFTHREE/SiteAssets/IMAGES/img/Spin-1.gif'></img>
                </div>
            </>
        );
    }



}