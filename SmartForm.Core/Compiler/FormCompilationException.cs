using System;
using System.Runtime.Serialization;

namespace SmartForm.Core.Compiler
{
    /// <summary>Raised when a design document cannot be turned into a runtime form.</summary>
    [Serializable]
    public class FormCompilationException : Exception
    {
        public string[] Errors { get; private set; }

        public FormCompilationException(string message) : base(message)
        {
            Errors = new[] { message };
        }

        public FormCompilationException(string[] errors)
            : base(string.Join(Environment.NewLine, errors))
        {
            Errors = errors ?? new string[0];
        }

        protected FormCompilationException(SerializationInfo info, StreamingContext context)
            : base(info, context)
        {
            Errors = (string[])info.GetValue("Errors", typeof(string[]));
        }

        public override void GetObjectData(SerializationInfo info, StreamingContext context)
        {
            base.GetObjectData(info, context);
            info.AddValue("Errors", Errors);
        }
    }
}
