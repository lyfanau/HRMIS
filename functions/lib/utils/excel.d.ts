import * as admin from "firebase-admin";
/**
 * Total leave.
 *
 * @param {admin.firestore.QuerySnapshot<admin.firestore.DocumentData>} leaveDocs - All leave result.
 * @param {FirebaseFirestore.DocumentSnapshot<FirebaseFirestore.DocumentData>} staffDocs - Staff info.
 * @param {number} fromDate - Start date select.
 * @param {number} toDate - End date select.
 * @param {string} canadiaBase64Image - canadiaBase64Image
 * @return {string} The total leave.
 */
export declare function excelBase64(leaveDocs: admin.firestore.QuerySnapshot<admin.firestore.DocumentData>, staffDocs: FirebaseFirestore.DocumentSnapshot<FirebaseFirestore.DocumentData>, fromDate: number, toDate: number, canadiaBase64Image: string): Promise<string>;
