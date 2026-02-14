# SecureMail Outlook Add-in

An Outlook add-in built with JavaScript to detect potential threats in emails. This add-in integrates seamlessly into Outlook, providing users with real-time analysis of email content for security risks.

## Features

- **Email Scanning**: Automatically scans incoming emails for malicious links, attachments, and suspicious content.
- **Threat Alerts**: Displays warnings and recommendations directly within the Outlook interface.
- **User-Friendly Interface**: Simple taskpane and command buttons for easy access.
- **Customizable Rules**: Configure detection rules based on your organization's security policies.

## Prerequisites

- **Node.js**: Version 14 or later.
- **Office 365 Account**: Required for development and testing.
- **Outlook**: Desktop or web version for testing the add-in.

## Installation

1. Clone the repository:
   ```bash
   git clone https://github.com/ameya-deshpande-5056/SecureMail.Outlook-Addin.git
   cd SecureMail.Outlook-Addin
   ```

2. Install dependencies:
   ```bash
   npm install
   ```

3. Build the project:
   ```bash
   npm run build
   ```

4. Start the development server (The add-in will get sideloaded automatically into Outlook):
   ```bash
   npm start
   ```

5. Stop the development server (The add-in will get uninstalled automatically from Outlook):
   ```bash
   npm stop
   ```

## Usage

1. Open Outlook and ensure the add-in is loaded.
2. Open an email to scan.
3. Click the "Scan for Threats" button in the taskpane or ribbon.
4. Review the threat report displayed in the dialog.

## Development

### Scripts

- `npm run build`: Build the project for production.
- `npm run build:dev`: Build the project for development.
- `npm run dev-server`: Start the webpack dev server.
- `npm start`: Start debugging the add-in.
- `npm stop`: Stop debugging.
- `npm run lint`: Check code linting.
- `npm run lint:fix`: Fix linting issues.
- `npm run validate`: Validate the manifest file.

### Project Structure

- `src/taskpane/`: Main taskpane interface (HTML, JS, CSS).
- `src/commands/`: Ribbon commands and dialogs.
- `assets/`: Icons and logos.
- `manifest.xml`: Add-in manifest configuration.
- `webpack.config.js`: Webpack configuration.

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

For more information on Office Add-ins, visit the [Microsoft Office Add-ins documentation](https://docs.microsoft.com/en-us/office/dev/add-ins/).
