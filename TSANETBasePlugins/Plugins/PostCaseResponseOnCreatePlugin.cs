using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using TSANETBasePlugins.E2ee;

public class PostCaseResponseOnCreatePlugin : IPlugin
{
    public void Execute(IServiceProvider serviceProvider)
    {
        ITracingService tracingService = (ITracingService)serviceProvider.GetService(typeof(ITracingService));
        IPluginExecutionContext context = (IPluginExecutionContext)serviceProvider.GetService(typeof(IPluginExecutionContext));
        IOrganizationServiceFactory serviceFactory = (IOrganizationServiceFactory)serviceProvider.GetService(typeof(IOrganizationServiceFactory));
        IOrganizationService service = serviceFactory.CreateOrganizationService(context.UserId);

        try
        {
            if (context.InputParameters.Contains("Target") && context.InputParameters["Target"] is Entity)
            {
                Entity entity = (Entity)context.InputParameters["Target"];

                // Retrieve related tsanetcase details
                if (entity.Contains("ap_tsanetcaseid") && entity["ap_tsanetcaseid"] is EntityReference)
                {                    
                    EntityReference tsanetcaseRef = (EntityReference)entity["ap_tsanetcaseid"];
                    Entity tsanetcase = service.Retrieve(tsanetcaseRef.LogicalName, tsanetcaseRef.Id, new ColumnSet("ap_submittercasenumber", "ap_name", "ap_tsacasetoken"));

                    // Retrieve case approval details from the related tsanetcase entity
                    string caseNumber = entity.GetAttributeValue<string>("ap_internalcasenumber");
                    string caseToken = tsanetcase["ap_tsacasetoken"].ToString();

                    // Retrieve nextSteps from the current entity
                    string description = entity.GetAttributeValue<string>("ap_description");
                    int type = entity.GetAttributeValue<OptionSetValue>("ap_type").Value;

                    string respId = entity.Contains("ap_tsaresponsecode") ? entity["ap_tsaresponsecode"].ToString() : string.Empty;

                    if (!string.IsNullOrEmpty(respId))
                    {
                        return;
                    }

                    // Retrieve current user details
                    //Entity user = service.Retrieve("systemuser", context.UserId, new ColumnSet("fullname", "address1_telephone1", "internalemailaddress"));
                    string engineerName = entity.GetAttributeValue<string>("ap_engineername");
                    string engineerPhone = entity.GetAttributeValue<string>("ap_engineerphone");
                    string engineerEmail = entity.GetAttributeValue<string>("ap_engineeremail");

                    // Initialize the common integration plugin
                    CommonIntegrationPlugin commonIntegration = new CommonIntegrationPlugin(serviceProvider);

                    // Login and get access token
                    string accessToken = commonIntegration.Login().Result;
                    ApiResponse response = new ApiResponse();
                    // Send case request details to the API
                    // approval
                    if (type == 1)
                    {
                        response = commonIntegration.PostCaseApproval(caseToken, caseNumber, engineerName, engineerPhone, engineerEmail, description, accessToken).Result;
                    }
                    // reject
                    else if (type == 0)
                    {
                        response = commonIntegration.PostCaseReject(caseToken, engineerName, engineerPhone, engineerEmail, description, accessToken).Result;
                    }
                    // request information
                    else if (type == 2)
                    {
                        response = commonIntegration.PostCaseRequestInformation(caseToken, engineerName, engineerPhone, engineerEmail, description, accessToken).Result;
                    }
                    //information response
                    else if (type == 3)
                    {
                        response = commonIntegration.PostCaseInformationResponse(caseToken, engineerName, engineerPhone, engineerEmail, description, accessToken).Result;
                    }
                    //close
                    else if (type == 4)
                    {
                        response = commonIntegration.PostCaseClose(caseToken, accessToken).Result;
                    } 
                    // update approval
                    else if (type == 5)
                    {
                        response = commonIntegration.PatchCaseApproval(caseToken, caseNumber, engineerName, engineerPhone, engineerEmail, accessToken).Result;
                    }
                    //Process response
                    if (response.IsError)
                    {
                        tracingService.Trace($"PostCaseResponseOnCreatePlugin: Error response received - {response.Content}");

                        CommonCasePlugin commonCasePlugin = new CommonCasePlugin();

                        var errorResponse = JsonConvert.DeserializeObject<Dictionary<string, string>>(response.Content);
                        string errorMessage = errorResponse != null && errorResponse.ContainsKey("message")
                            ? errorResponse["message"]
                            : "An unknown error occurred when updating the collaboration request.";

                        commonCasePlugin.LogError(
                            service,
                            tracingService,
                            "PostCaseResponse Error",
                            tsanetcase.Id,
                            $"Case Token: {caseToken}{Environment.NewLine}Error: {errorMessage}{Environment.NewLine}Response: {response.Content}");

                        return;
                    }
                    else
                    {
                        E2eeVerifiedPayload verified = E2eeCaseDecryption.Decrypt(serviceProvider, response.Content, caseToken: caseToken);
                        if (verified == null) return;
                        var commonCasePlugin = new CommonCasePlugin();
                        string verifiedResponse = commonCasePlugin.ProcessCaseResponse(service, tracingService, verified.PayloadJson, tsanetcaseRef.Id, commonIntegration, accessToken, caseToken: caseToken, verified: verified);
                        if (verifiedResponse == null) return;

                        var caseResponse = JsonConvert.DeserializeObject<Case>(verifiedResponse);
                        // Get the response with the highest id
                        var lastCaseResp = caseResponse.CaseResponses.OrderByDescending(caseResp => caseResp.Id).FirstOrDefault();

                        if (lastCaseResp != null && type != 4)
                        {
                            // Update the code field with the last id
                            entity["ap_tsaresponsecode"] = type == 5 ? Guid.NewGuid().ToString() + ":" + lastCaseResp.Id.ToString() : lastCaseResp.Id.ToString();
                            service.Update(entity);

                            // Update the tsanetcase with the submitter case number
                            tsanetcase["ap_submittercasenumber"] = caseNumber;
                            service.Update(tsanetcase);
                        }
                    }
                }
            }
        }
        catch (Exception ex)
        {
            tracingService.Trace($"Exception: {ex.Message}");
            throw;
        }
    }
}
