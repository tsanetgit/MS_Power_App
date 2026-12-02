using Microsoft.Xrm.Sdk;
using System;

public class RefreshCasePlugin : IPlugin
{
    public void Execute(IServiceProvider serviceProvider)
    {
        // Obtain the tracing service
        ITracingService tracingService = (ITracingService)serviceProvider.GetService(typeof(ITracingService));

        // Obtain the execution context from the service provider.
        IPluginExecutionContext context = (IPluginExecutionContext)serviceProvider.GetService(typeof(IPluginExecutionContext));

        // Obtain the organization service reference.
        IOrganizationServiceFactory serviceFactory = (IOrganizationServiceFactory)serviceProvider.GetService(typeof(IOrganizationServiceFactory));
        IOrganizationService service = serviceFactory.CreateOrganizationService(context.UserId);

        try
        {
            EntityReference targetRef = null;

            if (context.InputParameters.Contains("Target") && context.InputParameters["Target"] is EntityReference)
            {
                targetRef = (EntityReference)context.InputParameters["Target"];
                tracingService.Trace($"Executing RefreshCasePlugin for entity: {targetRef.LogicalName} with ID: {targetRef.Id}");
            }
            else
            {
                tracingService.Trace("No Target entity found in context");
            }

            // Extract the internal case number from the input parameters
            if (context.InputParameters.Contains("CaseToken") && context.InputParameters["CaseToken"] is string caseToken)
            {
                // Create an instance of the CommonIntegrationPlugin
                var integrationPlugin = new CommonIntegrationPlugin(serviceProvider);

                // Retrieve the access token
                var accessToken = integrationPlugin.Login().Result;

                // Call the GetCase method
                ApiResponse response = integrationPlugin.GetCase(caseToken, accessToken).Result;
                var caseResponseJson = response.Content;
                // Set the output parameter
                context.OutputParameters["IsError"] = response.IsError;

                if (!response.IsError && targetRef != null)
                {
                    tracingService.Trace("Case data retrieved successfully, processing response");

                    // Use the UpdateCasePlugin to process the response
                    var commonCasePlugin = new CommonCasePlugin();
                    caseResponseJson = commonCasePlugin.ProcessCaseResponse(service, tracingService, caseResponseJson, targetRef.Id, integrationPlugin, accessToken, serviceProvider, caseToken);

                    if (caseResponseJson == null)
                    {
                        context.OutputParameters["IsError"] = true;
                        context.OutputParameters["Success"] = false;
                        context.OutputParameters["Message"] = "The response could not be verified or decrypted. See the TSANET log for details.";
                        caseResponseJson = CommonCasePlugin.VerificationFailureResponse;
                    }
                    else
                    {
                        tracingService.Trace("Case data processed successfully");
                        context.OutputParameters["Success"] = true;
                        context.OutputParameters["Message"] = "Case refreshed successfully";
                    }
                }

                context.OutputParameters["CaseResponse"] = caseResponseJson;
            }
            else
            {
                throw new InvalidPluginExecutionException("Token parameter is missing.");
            }
        }
        catch (Exception ex)
        {
            tracingService.Trace($"Exception: {ex.Message}");
            throw new InvalidPluginExecutionException($"An error occurred in the GetCasePlugin: {ex.Message}", ex);
        }
    }
}
