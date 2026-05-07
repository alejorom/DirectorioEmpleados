import { MSGraphClientV3 } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IEmployee, IGraphUserResponse } from '../models/IEmployee';

export class GraphService {
    private _context: WebPartContext;

    constructor(context: WebPartContext) {
        this._context = context;
    }

    public async getEmployees(search?: string): Promise<IEmployee[]> {
        const client: MSGraphClientV3 = await this._context.msGraphClientFactory.getClient("3");
        
        // 1. Iniciamos la consulta base
        let query = client.api('/users').version('v1.0');

        // 2. Si hay un término de búsqueda, aplicamos $search
        if (search && search.trim() !== "") {
            // Buscamos coincidencia en nombre mostrado o correo
            query = query.search(`"displayName:${search}" OR "mail:${search}"`);
            // Header obligatorio para que Graph permita búsquedas avanzadas
            query = query.header("ConsistencyLevel", "eventual");
        }

        const response = await query
            .select('id,displayName,mail,jobTitle,department,officeLocation,userPrincipalName')
            .top(20) // Traemos 20 resultados para que la carga sea veloz
            .get();

        return response.value.map((user: IGraphUserResponse): IEmployee => {
            return {
                id: user.id,
                displayName: user.displayName,
                mail: user.mail || user.userPrincipalName || 'Sin correo',
                jobTitle: user.jobTitle || 'Sin cargo',
                department: user.department || 'Sin departamento',
                officeLocation: user.officeLocation || 'N/A'
            };
        });
    }
}