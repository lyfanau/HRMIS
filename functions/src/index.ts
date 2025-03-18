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

const DepartmentTopics: {
  name: string;
  topic: string;
}[] = [
  {name: "Flutter", topic: "flutter-team"},
  {name: "Android", topic: "android-team"},
  {name: "iOS", topic: "ios-team"},
  {name: "QA", topic: "qa-team"},
  {name: "Backend", topic: "backend-team"},
  {name: "Frontend", topic: "frontend-team"},
  {name: "Devop", topic: "devops-team"},
  {name: "Product", topic: "po-team"},
  {name: "UI/UX", topic: "design-team"},
];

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
    const fcmTopic = DepartmentTopics.find((department) => {
      return department.name === employeeDoc.data()?.department;
    })?.topic;

    if (!fcmTopic) {
      return null;
    }

    // Determine the type of change
    const messageTitle = "Leave Request Update";
    let messageBody = "";

    if (!beforeData && afterData) {
      messageBody = "A new leave request has been created.";
    } else if (beforeData && afterData) {
      messageBody = "A leave request has been updated.";
    } else {
      messageBody = "A leave request has been deleted.";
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
