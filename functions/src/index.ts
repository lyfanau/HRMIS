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
import dayjs from "dayjs";
import utc from "dayjs/plugin/utc";
import timezone from "dayjs/plugin/timezone";

dayjs.extend(utc);
dayjs.extend(timezone);

// Initialize Firebase Admin SDK
admin.initializeApp();

// Function to send notification
exports.notifyOnLeaveChange = functions.firestore
  .document("teams/{teamId}/members/{memberId}/leaves/{leaveId}")
  .onWrite(async (change, context) => {
    const {teamId, memberId} = context.params;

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

    const fcmTopics: string[] = employeeDoc.data()?.topic.split(", ");
    const requestName = employeeDoc.data()?.name;
    const formatStartDate = dayjs.tz(afterData?.startDate.toDate(), "Asia/Phnom_Penh").format("DD-MM-YYYY");
    const formatEndDate = dayjs.tz(afterData?.endDate.toDate(), "Asia/Phnom_Penh").format("DD-MM-YYYY");

    const requestDate = `${formatStartDate} - ${formatEndDate}`;
    const approveName = reportingDoc.data()?.name;

    if (!fcmTopics?.length) {
      return null;
    }


    // topic: flutter-team, ctg-team
    // Determine the type of change
    let messageTitle = "Leave Request";
    let messageBody = "";
    let sendTopic = "";

    if (!beforeData && afterData) {
      messageTitle = `${requestName} has requested a leave`;
      messageBody = `On ${requestDate}`;
      sendTopic = fcmTopics[0];
    } else if (beforeData && afterData) {
      if (afterData?.status === "APPROVED") {
        messageTitle = `${approveName} has approved a leave`;
        messageBody = `${requestName}'s leave request on ${requestDate} has been approved.`;
        sendTopic = fcmTopics[1];
      } else if (afterData?.status === "REJECTED") {
        messageTitle = `${approveName} has rejected a leave`;
        messageBody = `${requestName}'s leave request on ${requestDate} has been rejected.`;
        sendTopic = fcmTopics[0];
      } else if (afterData?.status === "CANCELED") {
        messageTitle = `${requestName} has canceled a leave`;
        messageBody = `${requestName} canceled a leave on ${requestDate}`;
        sendTopic = fcmTopics[0];
      } else {
        messageTitle = "Leave updated";
        messageBody = "Leave has been updated.";
        sendTopic = fcmTopics[0];
      }
    } else {
      // messageBody = "A leave request has been deleted.";
      return null;
    }

    // Define the topic (you can make it dynamic per department, role, etc.)
    // const topic = "leave-updates"; // Example: All employees get notified
    // fcmTopics.map((fcmTopic) => (`'${fcmTopic}' in topics`)).join(" || ") //All topics
    // FCM Message payload

    const payload = {
      notification: {
        title: messageTitle,
        body: messageBody,
      },
      android: {
        notification: {
          imageUrl: employeeDoc.data()?.imageUrl,
        },
      },
      apns: {
        payload: {
          aps: {
            "mutable-content": 1,
          },
        },
        fcm_options: {
          image: employeeDoc.data()?.imageUrl,
        },
      },
      condition: `'${sendTopic}' in topics`,
      data: {
        leave: JSON.stringify(afterData),
      },
    };

    // Send message to the topic
    try {
      await admin.messaging().send(payload);
      console.log(`Notification sent to topic: ${fcmTopics?.join(", ")}`);
    } catch (error) {
      console.error("Error sending notification:", error);
    }

    return null;
  });
