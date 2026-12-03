# Outlook Feedback addin
codigo fuente público de Add-in de outlook para insertar una plantilla de feedback con valores  
ingresados dinamicamente.  

## Flow
- El ususario se autentica usando Entra ID
- Utilizando el token de acceso de Entra, se autentica en un endpoint externo que genera un UUID
- El UUID es insertado como query parameter en las redirecciones del feedback junto con las valoraciones
- El endpoint externo ahora aceptará 1 unica solicitud autenticada con ese UUID como token
- Asi el endpoint guardará la valoración asociada al UUID con los datos que se hayan agregado como query parameters e invalidará el token
