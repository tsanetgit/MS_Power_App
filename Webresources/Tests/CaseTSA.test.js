"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");

class Element {
    constructor(tagName) {
        this.tagName = tagName.toUpperCase();
        this.children = [];
        this.dataset = {};
        this.attributes = {};
        this.style = {};
        this.classList = { add() {}, remove() {} };
        this._value = "";
    }

    set value(value) { this._value = String(value); }
    get value() { return this._value; }
    set innerHTML(value) { this.children = []; this._innerHTML = value; }
    appendChild(child) { this.children.push(child); return child; }
    setAttribute(name, value) { this.attributes[name] = String(value); }
    getAttribute(name) { return this.attributes[name] ?? null; }
    addEventListener() {}
    checkValidity() { return true; }

    get elements() {
        return this.descendants().filter(element => ["INPUT", "SELECT", "TEXTAREA", "BUTTON"].includes(element.tagName));
    }

    descendants() {
        return this.children.flatMap(child => [child, ...child.descendants()]);
    }

    querySelectorAll(selector) {
        const selectors = selector.split(", ");
        return this.descendants().filter(element => selectors.some(part => {
            const match = part.match(/^\[name(\^?=)"([^"]+)"\]$/);
            if (match) {
                return match[1] === "=" ? element.name === match[2] : (element.name || "").startsWith(match[2]);
            }
            return part.startsWith(".") && element.className === part.slice(1);
        }));
    }

    querySelector(selector) { return this.querySelectorAll(selector)[0] || null; }
}

const resources = [
    path.join(__dirname, "..", "JavaScripts", "CaseTSA.js"),
    path.join(__dirname, "..", "..", "DataModel", "TSANETBaseSolution", "WebResources", "ap_CaseTSA.js")
];

for (const resource of resources) {
    test(`hidden fields render and serialize defaults: ${path.relative(process.cwd(), resource)}`, async () => {
        const container = new Element("div");
        const document = {
            createElement: tag => new Element(tag),
            getElementById: id => id === "dynamicFormContainer" ? container : null,
            querySelector: selector => container.querySelector(selector),
            querySelectorAll: selector => container.querySelectorAll(selector)
        };
        const errors = [];
        const context = {
            document,
            TSA: { getCurrentUserDetails: async () => ({ name: "User", email: "user@example.com", phone: "123" }), showError: (_, message) => errors.push(message) },
            Xrm: { WebApi: {
                retrieveMultipleRecords: async () => ({ entities: [
                    { ap_sourcejsonpath: "mappedHidden", ap_targetattribute: "field_1" },
                    { ap_sourcejsonpath: "mappedVisible", ap_targetattribute: "field_12" }
                ] }),
                retrieveRecord: async () => ({ mappedHidden: "must not override", mappedVisible: "mapped visible" })
            } },
            showError: (_, message) => errors.push(message)
        };
        vm.createContext(context);
        vm.runInContext(fs.readFileSync(resource, "utf8"), context);

        const formDetails = {
            priority: "LOW", internalCaseNumber: "CASE-1", problemSummary: "Summary", problemDescription: "Description",
            customFields: [
                { fieldId: 12, section: "CONTACT_SECTION", label: "Visible", type: "text", value: "original", displayOrder: 1 },
                { fieldId: 1, section: "CONTACT_SECTION", label: "Hidden", type: "HiDdEn", value: "configured default", required: true, displayOrder: 2 },
                { fieldId: 2, section: "CONTACT_SECTION", label: "Empty", type: "hidden", value: "", displayOrder: 3 },
                { fieldId: 3, section: "CONTACT_SECTION", label: "Zero", type: "hidden", value: 0, displayOrder: 4 },
                { fieldId: 4, section: "CONTACT_SECTION", label: "Null", type: "hidden", value: null, displayOrder: 5 },
                { fieldId: 5, section: "CONTACT_SECTION", label: "Tier", type: "tierselect", value: "Parent > Child", selections: [{ value: "Parent", children: [{ value: "Child" }] }], displayOrder: 6 }
            ]
        };
        const formContext = {
            getControl: () => ({ getObject: () => ({ contentDocument: document }) }),
            getAttribute: name => ({ getValue: () => name === "ap_companyname" ? "Company" : [{ id: "{case-id}" }] })
        };

        await context.displayDynamicForm(formDetails, formContext);
        const form = container.querySelector(".dynamic-form");
        const hidden = form.querySelector('[name="field_1"]');
        assert.equal(hidden.type, "hidden");
        assert.equal(hidden.value, "configured default");
        assert.equal(hidden.required, undefined);
        assert.equal(form.querySelector('[name="field_12"]').value, "mapped visible");
        assert.equal(form.querySelectorAll('[name="field_1"]').length, 1);
        assert.equal(context.validateForm(form, formContext), true);

        const original = JSON.parse(container.dataset.formDetails);
        const result = await context.buildFormObject(original, formContext);
        assert.deepEqual(Array.from(result.customFields, field => [field.fieldId, field.value]), [
            [12, "mapped visible"], [1, "configured default"], [2, ""], [3, "0"], [4, ""], [5, "Parent : Child"]
        ]);
        assert.equal(original.customFields[0].value, "original");
        assert.deepEqual(errors, []);
    });
}
