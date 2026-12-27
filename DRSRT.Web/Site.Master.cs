using System;
using System.Web.UI;

namespace DRSRT.Web
{
    public partial class SiteMaster : MasterPage
    {
        protected void Page_Load(object sender, EventArgs e)
        {
            if (Session["DRSRT_USER"] == null)
            {
                Response.Redirect("Login.aspx", true);
            }
        }
    }
}
