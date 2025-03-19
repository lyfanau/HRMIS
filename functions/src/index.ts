/**
 * Import function triggers from their respective submodules:
 *
 * import {onCall} from "firebase-functions/v2/https";
 * import {onDocumentWritten} from "firebase-functions/v2/firestore";
 *
 * See a full list of supported triggers at https://firebase.google.com/docs/functions
 */

import * as functions from "firebase-functions";
import * as admin from "firebase-admin";

// Initialize Firebase Admin SDK
admin.initializeApp();

// Function to send notification
exports.notifyOnLeaveChange = functions.firestore
  .document("teams/{teamId}/members/{memberId}/leaves/{leaveId}")
  .onWrite(async (change, context) => {
    const { teamId, memberId } = context.params;

    // Get the new leave data
    const afterData = change.after.exists ? change.after.data() : null;
    const beforeData = change.before.exists ? change.before.data() : null;

    // Fetch the employee's FCM token (assuming it's stored in Firestore)
    const employeeDoc = await admin
      .firestore()
      .doc(`teams/${teamId}/members/${memberId}`)
      .get();

    const reportingDoc = await admin
      .firestore()
      .doc(`teams/${teamId}/members/${employeeDoc.data()?.reportId}`)
      .get();

    const fcmTopic = employeeDoc.data()?.topic;
    const requestName = employeeDoc.data()?.name;
    const formatDate = (timestamp: any) => {
      const date = new Date(timestamp);
      const options: Intl.DateTimeFormatOptions = { day: '2-digit', month: 'short', year: 'numeric' };
      return date.toLocaleDateString('en-US', options);
    };

    const requestDate = `${formatDate(afterData?.startDate)} - ${formatDate(afterData?.endDate)}`;
    const approveName = reportingDoc.data()?.name;

    if (!fcmTopic) {
      return null;
    }

    // Determine the type of change
    let messageTitle = "Leave Request";
    let messageBody = "";

    if (!beforeData && afterData) {
      messageTitle = `${requestName} has requested a leave`;
      messageBody = `On ${requestDate}`;
    } else if (beforeData && afterData) {
      if (afterData?.status === "APPROVED") {
        messageTitle = `${approveName} has approved a leave`;
        messageBody = `${requestName}'s leave request on ${requestDate} has been approved.`;
      } else if (afterData?.status === "REJECTED") {
        messageTitle = `${approveName} has rejected a leave`;
        messageBody = `${requestName}'s leave request on ${requestDate} has been rejected.`;
      } else if (afterData?.status === "CANCELED") {
        messageTitle = `${requestName} has canceled a leave`;
        messageBody = `${requestName} canceld a leave on ${requestDate}`;
      } else {  
        messageTitle = `Leave updated`;
        messageBody = "Leave has been updated.";
      }
    } else {
      // messageBody = "A leave request has been deleted.";
      return null;
    }

    // Define the topic (you can make it dynamic per department, role, etc.)
    // const topic = "leave-updates"; // Example: All employees get notified

    // FCM Message payload
    const payload = {
      notification: {
        title: messageTitle,
        body: messageBody,
      },
      topic: fcmTopic, // Send to the topic
    };

    // Send message to the topic
    try {
      await admin.messaging().send(payload);
      console.log(`Notification sent to topic: ${fcmTopic}`);
    } catch (error) {
      console.error("Error sending notification:", error);
    }

    return null;
  });
