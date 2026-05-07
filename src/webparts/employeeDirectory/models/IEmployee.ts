export interface IEmployee {
  id: string;
  displayName: string;
  mail: string;
  jobTitle: string;
  department: string;
  officeLocation: string;
  photoUrl?: string; // La foto es opcional porque no todos tienen una en AD
}