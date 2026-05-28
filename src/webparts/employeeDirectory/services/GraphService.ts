import { MSGraphClientV3 } from "@microsoft/sp-http";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { IEmployee, IGraphUserResponse } from "../models/IEmployee";

export class GraphService {
  private _context: WebPartContext;

  constructor(context: WebPartContext) {
    this._context = context;
  }

  public async getEmployees(
    search?: string,
    department?: string,
    location?: string,
  ): Promise<IEmployee[]> {
    const client: MSGraphClientV3 =
      await this._context.msGraphClientFactory.getClient("3");
    let query = client.api("/users").version("v1.0");

    // 1. Manejo de Búsqueda ($search)
    if (search && search.trim() !== "") {
      query = query.search(`"displayName:${search}" OR "mail:${search}"`);
    }

    // 2. Manejo de Filtros ($filter)
    const filters: string[] = [];
    if (department && department.trim() !== "") {
      filters.push(`startswith(department,'${department}')`);
    }

    if (location && location.trim() !== "") {
      filters.push(`startswith(officeLocation,'${location}')`);
    }

    if (filters.length > 0) {
      query = query.filter(filters.join(" and "));
    }

    // 3. LA SOLUCIÓN DEFINITIVA: Un solo header para todos
    // Si hay búsqueda O hay filtros, activamos el header una sola vez al final
    if (search || filters.length > 0) {
      query = query.header("ConsistencyLevel", "eventual");
    }

    const response = await query
      .select(
        "id,displayName,mail,jobTitle,department,officeLocation,userPrincipalName",
      )
      .top(50)
      .get();

    return response.value.map(
      (user: IGraphUserResponse): IEmployee => ({
        id: user.id,
        displayName: user.displayName,
        mail: user.mail || user.userPrincipalName || "",
        jobTitle: user.jobTitle || "N/A",
        department: user.department || "N/A",
        officeLocation: user.officeLocation || "N/A",
      }),
    );
  }

  public async getUserPhoto(userId: string): Promise<string | null> {
    try {
      const client: MSGraphClientV3 =
        await this._context.msGraphClientFactory.getClient("3");

      // Solicitamos el archivo binario nativo usando la configuración por defecto del cliente
      const response = await client.api(`/users/${userId}/photo/$value`).get();

      // Si la respuesta ya es directamente un objeto binario (Blob)
      if (response) {
        const url = window.URL || window.webkitURL;
        return url.createObjectURL(response);
      }

      return null;
    } catch (error) {
      // Retornamos null si el usuario no tiene imagen configurada en Office 365
      return null;
    }
  }
}
