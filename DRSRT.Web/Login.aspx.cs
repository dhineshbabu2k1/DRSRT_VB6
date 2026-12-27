using System;
using System.Web.UI;

namespace DRSRT.Web
{
    public partial class Login : Page
    {
        protected void Page_Load(object sender, EventArgs e)
        {
            if (Session["DRSRT_USER"] != null)
            {
                Response.Redirect("Default.aspx", true);
            }
        }
    }
}
