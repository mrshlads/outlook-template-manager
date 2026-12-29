
# Email Template Manager

A lightweight, open-source Outlook add-in for creating and managing reusable email templates with dynamic variables.

Built with TypeScript, Office.js, HTML and CSS.

## Features

- Reusable email templates with dynamic variables
- Automatically generated input forms
- Live message preview
- HTML-formatted message insertion
- Automatic date and billing period formatting
- Built-in template editor
- JSON import and export
- Template storage using Outlook RoamingSettings

## Installation

1. Open the deployed GitHub Pages application.
2. Download the generated `manifest.xml` file.
3. Open [Outlook Add-ins](https://aka.ms/olksideload).
4. Select **My add-ins → Add a custom add-in → Add from File**.
5. Upload the manifest and confirm the installation.
6. Open a new email and launch **Email Template Manager** from the Apps menu.

## Usage

Create a template using placeholders enclosed in double curly braces.

### Subject

```
Invoice specification - {{date}} - {{invoice}}
```

### Body

```
Hello,

Please find attached the specification for invoice **{{invoice}}**
for the billing period {{period}}.
```

The add-in automatically detects template variables and generates the corresponding input fields.

### Built-in Variables

| Variable | Description |
|---|---|
| `{{date}}` | Date formatted as DD/MM/YYYY |
| `{{period}}` | Billing period derived from the selected date |

Custom variables can be defined directly within any template.

## Architecture

| Component | Purpose |
|---|---|
| TypeScript | Application logic and template processing |
| Office.js | Outlook integration |
| XML manifest | Add-in registration |
| GitHub Pages | Static application hosting |
| RoamingSettings | Template persistence |

The application includes browser-ready JavaScript and requires no backend or build process for deployment.

## Privacy and Data Storage

Templates are stored in Outlook RoamingSettings, associated with the user's mailbox and add-in.

The application has no custom backend or telemetry. Values entered into template fields are not persisted in the template library or transmitted to an application backend.

The template library supports JSON import and export and has an application-defined storage limit of 24 KB.

## Compatibility

Designed for:

- Outlook on the web
- Outlook for Windows
- Outlook for macOS

Currently verified in Outlook on the web using a personal Microsoft 365 Family account.

## Limitations

- Outlook mobile message composition is not supported.
- Recipients and attachments are managed manually.
- Desktop compatibility requires further validation.

## License

This project is licensed under the [MIT License](LICENSE).
