/**
 * DTO (Data Transfer Object) 
 * Representa la estructura exacta que devuelve Microsoft Graph API.
 * Se usa únicamente en la capa de servicios.
 */
export interface IGraphUserResponse {
  id: string;
  displayName: string;
  mail?: string;
  userPrincipalName?: string;
  jobTitle?: string;
  department?: string;
  officeLocation?: string;
}

/**
 * Modelo de Dominio
 * Representa al empleado dentro de nuestra aplicación.
 * Es la interfaz que consumen los componentes y hooks.
 */
export interface IEmployee {
  id: string;
  displayName: string;
  mail: string;
  jobTitle: string;
  department: string;
  officeLocation: string;
  photoUrl?: string; // Propiedad calculada o cargada posteriormente
}