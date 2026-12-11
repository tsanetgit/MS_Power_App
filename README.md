Microsoft Power App to be used in MS Dynamics and MS Teams
For access to the Beta and Production environments, contact membership@tsanet.org

## GitBook Documentation
https://tsanet.gitbook.io/connect/documentation/dynamics-app/demo

## Install Guide

The install guide provides information on how to install the Power App and details about the application and integration examples:
New guide for the Dynamics on the App Store: 
https://github.com/tsanetgit/MS_Power_App/blob/main/Connect_2.0_Dynamics_Package_Install_Guide_2_4.docx

Previous guide for the Power App manual installation using packages:
https://github.com/tsanetgit/MS_Power_App/blob/main/Connect%202.0%20Power%20App%20Package%20Install%20Guide%20v1_1.docx

## User Guide

The User Guide provides details on how to use the Power App 
https://github.com/tsanetgit/MS_Power_App/blob/master/Microsoft%20Power%20App%20-%20User%20Guide.docx

## Note encryption

Collaboration requests and notes use the same field-level E2EE profile. Outgoing
requests and notes are encrypted only when an `encryptedRecipient` setting has
`ap_value` equal to the recipient company ID. Its `ap_uri` must contain the HTTPS
JWKS URL; a matching setting with missing or invalid configuration fails the
operation rather than falling back to plaintext. Each encrypted note carries its
own signed `manifest` and `encrypted` flag. Case submission converts the form's
integer `ap_companycode` to the required string `RecipientCompanyID` action parameter.
Other callers of `ap_PostCase` must also supply it. Note recipients are determined
from the parent case direction and stored response; missing recipient information fails the post.

Notes are bound to their parent collaboration request's `submitterCaseNumber`
(`ap_submittercasenumber` in Dataverse), not their note ID or case token. The
note action and note-create plugin prepare and encrypt notes using the shared
E2EE helpers, then verify/decrypt successful standalone note responses.
`CommonIntegrationPlugin.PostCaseNote` only posts the prepared JSON and returns
the API response; it does not resolve the parent or perform encryption/decryption.
Every item in a collaboration response's `caseNotes` array is independently
verified and decrypted before being returned or saved. The expected counterpart
comes from the case's submitter and receiver IDs (or the stored parent case for a
standalone note); the manifest sender must be that counterpart or the local company.
Counterpart signing keys are looked up only for the expected counterpart.
Encrypted notes are processed even when the parent is plaintext; mixed arrays
and notes from either participant are supported. Plaintext notes remain unchanged.
A failed verification or decryption stops response processing and creates an
`ap_tsanetlog` record named `Verification failed`; its `ap_log` contains the case
token, error and original response JSON. The log may contain sensitive response data and should
be accessible only to authorized users. Invalid envelopes and configuration errors
still fail the operation. Decrypted payload content is not written to tracing.

Deploy the updated base solution's `ap_log` column (maximum length 1,048,576)
and the `ap_jti` (text, 64, indexed), `ap_manifest` (multiline, 10,000), and
`ap_manifestdigest` (text, 64) columns on both `ap_tsanetcase` and `ap_tsanetnote`
before deploying the plugin. Verified encrypted records store this metadata and
reject reused jtis or changed manifests; refreshes retain protected content while
updating operational fields. Existing records without a jti adopt the metadata
without replacing their protected content. Plaintext retains the legacy behavior;
no `iat` freshness check is applied. These lookups are not an atomic uniqueness
constraint, so concurrent first deliveries must be serialized to prevent duplicates.
Log creation failures are reported rather than silently ignored; logs created inside
a Dataverse transaction are rolled back if that transaction later fails.

Configuration reads use the SYSTEM-context service, which requires an enabled
SYSTEM user with `accessmode` 3. Encryption uses the existing `encryptedRecipient`,
`Iss`, signing-key and unwrap-key configuration.

## Provide Feedback

Log an issue to report a bug or request changes
