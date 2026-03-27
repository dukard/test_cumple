using System;
using System.Collections.Generic;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Text;
using System.Text.RegularExpressions;
using System.Data;
using System.Data.SqlClient;
using System.Net;
using System.Net.Mail;
using System.Data.Odbc;
using System.Data.OleDb;
using Oracle.ManagedDataAccess.Client;

namespace test_cumple
{
    public partial class index : System.Web.UI.Page
    {
        //string[,] agencias = new string[100, 2];
        //string ips = "38,41,46,75,78,79,82,84,88,98,133,159,160,164,173,251";
        string ips = "41";
        public String error, cad_JSON, cns = "", error_sender,IP;
        string[] pedazos1, pedazos2, pedazos3;
        OracleConnection cnx;
        DataTable dt, auxiliar, auxiliar1, auxiliar2, auxiliar3;

        protected void Page_Load(object sender, EventArgs e)
        {
            int i;

            /*string[,] agencias = {
                                   { "NISSAN", "SAN JERONIMO" },
                                   { "FORD", "VALLE" },
                                   { "FORD", "VASCONCELOS" },
                                   { "MG", "LINDA VISTA" },
                                   { "MG", "LAS TORRES" },
                                   { "MG", "VALLE" },
                                   { "MG", "JURIQUILLA" },
                                   { "MG", "LOMAS VERDES" },
                                   { "KIA", "GONZALITOS" },
                                   { "KIA", "LINDA VISTA" },
                                   { "KIA", "REYNOSA" },
                                   { "KIA", "LAREDO" },
                                   { "KIA", "SANTA CATARINA" },
                                   { "CHRYSLER", "CUMBRES" },
                                   { "CHRYSLER", "SANTA LUCIA" },
                                   { "CHRYSLER", "P.ABASTOS" },
                                   { "CHRYSLER", "LINARES" },
                                   { "CHRYSLER", "CONTRY" },
                                   { "FIAT", "CUMBRES" },
                                   { "MITSUBISHI", "SANTA LUCIA" },
                                   { "MITSUBISHI", "SALTILLO" },
                                   { "ALFA ROMEO", "CONTRY" },
                                   { "CHEVROLET", "TLALPAN" },
                                   { "CHEVROLET", "LAS BOMBAS" },
                                   { "CHEVROLET", "RUIZ CORTINES" },
                                   { "CHEVROLET", "FIDEL VELAZQUEZ" },
                                   { "CHEVROLET", "NOGALAR" },
                                   { "CHEVROLET", "CONCORDIA" },
                                   { "CHEVROLET", "LAS TORRES" },
                                   { "CHEVROLET", "ALLENDE" },
                                   { "CHEVROLET", "UNIVERSIDAD" },
                                   { "SEAT","" },                                   
                                   { "VOLKSWAGEN","" }
                                  };*/


            pedazos1 = Regex.Split(ips, "\\,");

            for (i = 0; i < pedazos1.Length; i++)
            {
                IP = pedazos1[i];

                if (conectar())
                {
                    try
                    {
                        OracleCommand cmd = new OracleCommand("SELECT CLIE_NOMBRE || ' ' || CLIE_APELLIDOPATERNO || ' ' || CLIE_APELLIDOMATERNO as NombreCliente,CLIE_EMAIL,FAAU_RFCFACTURA,CLIE_TELEFONO1 from VT_VLIBRODEVENTAS", cnx);
                        OracleDataAdapter Da = new OracleDataAdapter(cmd);
                        dt = new DataTable();
                        Da.Fill(dt);
                        cnx.Close();
                        cnx.Dispose();
                        cnx = null;
                        cmd.Dispose();
                        cmd = null;
                        Da.Dispose();
                        Da = null;
                    }
                    catch (Exception ex)
                    {
                        error = "Error: Excepción1 " + ex.ToString();
                        cnx.Close();
                        cnx.Dispose();
                        cnx = null;
                        Response.Write(error + "<br/><br/>");
                    }

                    i++;
                }
                else
                {
                    Response.Write("Error: No Abrió <br/><br/>");
                }

            }

        }




        private bool sender(String from, String to, String cc, String bcc, String subject, String text, String html, String pass)
        {
            try
            {
                int i;
                MailMessage correo1 = new MailMessage();
                SmtpClient smtp1 = new SmtpClient();
                if (from == "") return false;
                else correo1.From = new MailAddress(from);
                if (to == "") return false;
                else
                {
                    string[] para = Regex.Split(to, ",");
                    for (i = 0; i < para.Length; i++)
                    {
                        if (para[i].ToString() != "") correo1.To.Add(para[i]);
                    }
                }
                if (cc != "")
                {
                    string[] copias = Regex.Split(cc, ",");
                    for (i = 0; i < copias.Length; i++)
                    {
                        if (copias[i] != "") correo1.CC.Add(copias[i]);
                    }
                }
                if (bcc != "")
                {
                    string[] hiden_copias = Regex.Split(bcc, ",");
                    for (i = 0; i < hiden_copias.Length; i++)
                    {
                        if (hiden_copias[i] != "") correo1.Bcc.Add(hiden_copias[i]);
                    }
                }
                correo1.Subject = subject;
                AlternateView item = AlternateView.CreateAlternateViewFromString(text, null, "text/plain");
                AlternateView view2 = AlternateView.CreateAlternateViewFromString(html, null, "text/html");
                correo1.Body = "";
                correo1.IsBodyHtml = true;
                correo1.AlternateViews.Add(item);
                correo1.AlternateViews.Add(view2);
                correo1.Priority = MailPriority.Normal;

                smtp1.Host = "192.168.11.97";
                smtp1.Port = 25;

                smtp1.Credentials = new NetworkCredential(from, pass);
                smtp1.Send(correo1);
                correo1 = null;
                smtp1 = null;
                item = null;
                view2 = null;
                return true;
            }
            catch (Exception er)
            {
                error_sender = er.ToString();
                return false;
            }
        }

        private bool conectar()
        {
            try
            {
                cns = "Data Source=192.168.11." + IP + ":1521/SISTEMAS;User Id=CARONE;password=CARONE";
                cnx = new OracleConnection(cns);
                cnx.Open();
                return (cnx.State == ConnectionState.Open);
            }
            catch (Exception ex)
            {
                error = "Error: Excepción2 " + ex.ToString();
                if (cnx.State == ConnectionState.Open) cnx.Close();
                cnx.Dispose();
                cnx = null;
                Response.Write(error + "<br/><br/>");
                return false;
            }
        }




























    }
}