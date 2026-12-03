
6. Installation

    Host the HTML, CSS and JavaScript files on an HTTPS server.

    Replace YOUR-HOST in the manifest with your hosting domain.

    In Outlook, go to Get Add-ins → My Add-ins → Add a custom add-in.

    Upload manifest.xml (if your Outlook version and organization permit custom add-ins).

    Open a new email and launch Energen Feedback.

Important: This uses the Office.js setSelectedDataAsync API. It inserts at the current cursor position, so click where you want the widget before pressing Insert. The manifest is a minimal starting point; validate it against Microsoft's current Outlook add-in requirements before deployment.
