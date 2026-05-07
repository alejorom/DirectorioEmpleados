import { MSGraphClientV3 } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IEmployee, IGraphUserResponse } from '../models/IEmployee';

export class GraphService {
    private _context: WebPartContext;

    constructor(context: WebPartContext) {
        this._context = context;
    }

    public async getEmployees(): Promise<IEmployee[]> {
        try {
            // Obtenemos el cliente de Graph desde el contexto de SPFx
            const client: MSGraphClientV3 = await this._context.msGraphClientFactory.getClient("3");

            // Hacemos la consulta a la API de Microsoft Graph
            // Pedimos los campos específicos definidos en la especificación
            const response = await client
                .api('/users')
                .version('v1.0')
                .select('id,displayName,mail,jobTitle,department,officeLocation,userPrincipalName')
                .filter("userType eq 'Member'") // Solo empleados internos
                .top(50) // Limitamos a 50 para el MVP
                .get();

            // Transformamos la respuesta de Graph a nuestro modelo IEmployee
            return response.value.map((user: IGraphUserResponse): IEmployee => {
                return {
                    id: user.id,
                    displayName: user.displayName,
                    mail: user.mail || user.userPrincipalName || 'Sin correo',
                    jobTitle: user.jobTitle || 'Sin cargo',
                    department: user.department || 'Sin departamento',
                    officeLocation: user.officeLocation || 'Sin ubicación'
                };
            });
        } catch (error) {
            console.error("Error en GraphService.getEmployees:", error);
            throw error;
        }
    }
}